import azure.functions as func
import logging
import os
import sys
import tempfile
import subprocess
import threading

from pathlib import Path
from azure.storage.blob import BlobServiceClient
from azure.core.exceptions import ResourceExistsError

app = func.FunctionApp()

FILES = [
    "config.json",
    "token_cache.json",
    "sync_state.json"
]

@app.timer_trigger(
    schedule="%SYNC_SCHEDULE%",
    arg_name="timer",
    run_on_startup=False,
    use_monitor=True
)
def elentra_sync(timer: func.TimerRequest):

    logging.info("Starting Elentra synchronization.")

    service = BlobServiceClient.from_connection_string(
        os.environ["SYNC_STORAGE_CONNECTION_STRING"]
    )

    container = service.get_container_client(
        os.environ["SYNC_CONTAINER"]
    )

    lock = container.get_blob_client("sync.lock")

    try:
        lock.upload_blob(b"lock", overwrite=False)
    except ResourceExistsError:
        pass

    try:
        lease = lock.acquire_lease(lease_duration=60)
    except Exception:
        logging.warning(
            "Could not acquire synchronization lock."
        )
        raise

    stop = threading.Event()
    lease_failed = threading.Event()

    def renew_lease():
        while not stop.wait(20):
            try:
                lease.renew()
            except Exception:
                lease_failed.set()
                return

    worker = threading.Thread(
        target=renew_lease,
        daemon=True
    )
    worker.start()

    try:
        with tempfile.TemporaryDirectory() as directory:

            work = Path(directory)

            for name in FILES:
                blob = container.get_blob_client(name)
                path = work / name
                path.write_bytes(
                    blob.download_blob().readall()
                )
                path.chmod(0o600)

            env = os.environ.copy()
            env["SYNC_WORK_DIR"] = str(work)

            script = Path(__file__).parent / "sync.py"

            # Keep the sync script's output so a failure can be
            # explained in the report instead of being discarded.
            log_file = open(work / "sync.log", "wb")

            process = subprocess.Popen(
                [sys.executable, str(script)],
                env=env,
                stdout=log_file,
                stderr=subprocess.STDOUT
            )

            elapsed = 0

            while process.poll() is None:
                if lease_failed.wait(1):
                    process.kill()
                    process.wait()
                    raise RuntimeError(
                        "Synchronization lock lost."
                    )

                elapsed += 1

                if elapsed >= 480:
                    process.kill()
                    process.wait()
                    break

            if lease_failed.is_set():
                raise RuntimeError(
                    "Synchronization lock lost."
                )

            # Preserve progress even if the sync script
            # encountered an error partway through.
            for name in [
                "token_cache.json",
                "sync_state.json"
            ]:
                path = work / name

                if path.exists():
                    lease.renew()
                    container.upload_blob(
                        name=name,
                        data=path.read_bytes(),
                        overwrite=True
                    )

            # UPLOAD SYNC REPORT
            try:
                from datetime import datetime
                from zoneinfo import ZoneInfo

                report = work / "sync_report.txt"

                if process.returncode != 0:
                    timestamp = datetime.now(
                        ZoneInfo("America/Los_Angeles")
                    ).strftime("%B %d, %Y, %I:%M:%S %p %Z")

                    try:
                        log_file.flush()
                        tail = "\n".join(
                            (work / "sync.log").read_text(
                                errors="replace"
                            ).splitlines()[-15:]
                        )
                    except Exception:
                        tail = "(no output captured)"

                    report.write_text(
                        "ELENTRA CALENDAR SYNC REPORT\n"
                        "================================\n"
                        "Status: FAILED\n"
                        f"Last attempt: {timestamp}\n"
                        f"Exit code: {process.returncode}\n"
                        "\nLast output:\n"
                        f"{tail}\n",
                        encoding="utf-8"
                    )

                if report.exists():
                    from azure.storage.blob import ContentSettings

                    lease.renew()

                    container.upload_blob(
                        name="sync_report.txt",
                        data=report.read_bytes(),
                        overwrite=True,
                        content_settings=ContentSettings(
                            content_type="text/plain; charset=utf-8"
                        )
                    )

                    logging.info("Sync report uploaded.")
                else:
                    logging.warning("Sync report unavailable.")

            except Exception:
                logging.warning("Could not upload sync report.")

            if process.returncode != 0:
                logging.error(
                    "Calendar sync failed with exit code %s",
                    process.returncode
                )
                raise RuntimeError(
                    "Calendar synchronization failed."
                )

            logging.info(
                "Elentra synchronization completed."
            )

    finally:
        stop.set()
        worker.join(timeout=5)

        try:
            lease.release()
        except Exception:
            logging.warning(
                "Could not release synchronization lock."
            )
