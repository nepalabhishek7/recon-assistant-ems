"""Runs a batch of accounts, in parallel worker processes when possible.

Why processes: reading Excel and matching are CPU-bound Python/pandas work, so
threads would not run them side by side. Running each account in its own process
also lets Cancel stop work immediately (a worker can simply be terminated).
If worker processes cannot be started on a machine, the batch silently falls
back to running accounts one at a time in this process.
"""
from __future__ import annotations

import multiprocessing
import os
import queue
import threading
import time
import traceback
from concurrent.futures import ProcessPoolExecutor
from concurrent.futures.process import BrokenProcessPool
from typing import Callable

from .config import account_name
from .reports import Cancelled, run_account

# Worker-process globals (set by _init_worker)
_QUEUE = None
_CANCEL = None


def _init_worker(stage_queue, cancel_event):
    global _QUEUE, _CANCEL
    _QUEUE, _CANCEL = stage_queue, cancel_event


def _run_job(job: dict):
    """Executed inside a worker process. Never raises: returns a plain tuple."""
    name = account_name(job["account"])
    try:
        def progress(text):
            if _QUEUE is not None:
                _QUEUE.put((name, text))
        result = run_account(job["account"], job["root"], job["output_dir"], job.get("inputs"),
                             progress=progress, should_cancel=(_CANCEL.is_set if _CANCEL is not None else None))
        return ("ok", name, result)
    except Cancelled:
        return ("cancelled", name, None)
    except BaseException as exc:  # report every problem as text; exceptions may not pickle
        return ("error", name, (f"{type(exc).__name__}: {exc}", traceback.format_exc()))


def default_workers() -> int:
    cpus = os.cpu_count() or 2
    return max(1, min(3, cpus - 1))   # leave a core for the UI; cap memory use


Event = Callable[[tuple], None]


def run_batch(jobs: list[dict], on_event: Event, cancel: threading.Event, workers: int = 1) -> dict:
    """Run jobs and report progress through on_event.

    Events: ("stage", name, text) · ("result", name, result_dict) · ("error", name, message, trace)
    Returns {"results": [...], "failures": [(name, message, trace)], "cancelled": bool}.
    Each job: {"account": dict, "root": str, "output_dir": str, "inputs": dict | None}
    """
    out = {"results": [], "failures": [], "cancelled": False}
    pending = list(jobs)
    workers = max(1, min(workers, len(jobs)))

    def handle(outcome):
        kind, name, payload = outcome
        if kind == "ok":
            out["results"].append(payload)
            on_event(("result", name, payload))
        elif kind == "error":
            out["failures"].append((name, payload[0], payload[1]))
            on_event(("error", name, payload[0], payload[1]))
        else:
            out["cancelled"] = True

    pool_state = _run_in_pool(pending, on_event, cancel, workers, handle)
    if pool_state is None:           # pool worked (or was cancelled) -> nothing left
        if cancel.is_set():
            out["cancelled"] = True
        return out
    # Pool could not start / broke: finish the remaining jobs in this process.
    for job in pool_state:
        if cancel.is_set():
            out["cancelled"] = True
            break
        name = account_name(job["account"])
        try:
            result = run_account(job["account"], job["root"], job["output_dir"], job.get("inputs"),
                                 progress=lambda text, n=name: on_event(("stage", n, text)),
                                 should_cancel=cancel.is_set)
            handle(("ok", name, result))
        except Cancelled:
            out["cancelled"] = True
            break
        except Exception as exc:
            handle(("error", name, (f"{type(exc).__name__}: {exc}", traceback.format_exc())))
    return out


def _run_in_pool(jobs, on_event, cancel, workers, handle):
    """Returns None when finished/cancelled, or the list of jobs still to run if the pool failed."""
    ctx = multiprocessing.get_context("spawn")
    try:
        stage_q = ctx.Queue()
        cancel_mp = ctx.Event()
        executor = ProcessPoolExecutor(max_workers=workers, mp_context=ctx,
                                       initializer=_init_worker, initargs=(stage_q, cancel_mp))
        futures = {executor.submit(_run_job, job): job for job in jobs}
    except Exception:
        return list(jobs)

    remaining = dict(futures)
    broken = False
    try:
        while remaining:
            _drain(stage_q, on_event)
            if cancel.is_set():
                cancel_mp.set()
                _kill(executor)
                return None
            for future in [f for f in remaining if f.done()]:
                job = remaining.pop(future)
                try:
                    handle(future.result())
                except (BrokenProcessPool, OSError, EOFError):
                    broken = True
                    remaining[future] = job
                    break
                except Exception as exc:
                    name = account_name(job["account"])
                    handle(("error", name, (f"{type(exc).__name__}: {exc}", "")))
            if broken:
                _kill(executor)
                return list(remaining.values())
            time.sleep(0.05)
        _drain(stage_q, on_event)
        executor.shutdown(wait=True)
        return None
    finally:
        try:
            stage_q.close()
            stage_q.cancel_join_thread()
        except Exception:
            pass


def _drain(stage_q, on_event):
    while True:
        try:
            name, text = stage_q.get_nowait()
        except (queue.Empty, OSError, EOFError, ValueError):
            return
        on_event(("stage", name, text))


def _kill(executor):
    """Stop all workers right now (used for Cancel and for a broken pool)."""
    try:
        for proc in list(getattr(executor, "_processes", {}).values()):
            proc.terminate()
    except Exception:
        pass
    try:
        executor.shutdown(wait=False, cancel_futures=True)
    except Exception:
        pass
