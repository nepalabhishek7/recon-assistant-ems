"""Launch the local desktop interface."""
import multiprocessing


if __name__ == "__main__":
    # Worker processes re-import this file; the UI is only imported in the real launch.
    multiprocessing.freeze_support()
    from recon_app.ui import main
    main()
