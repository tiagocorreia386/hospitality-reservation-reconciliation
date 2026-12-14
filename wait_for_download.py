"""Local download detection from the original reservation export script."""
import os
import time

def wait_for_download(download_dir, start_time, timeout=60, poll_interval=0.5):
    """
    Wait until a new file is fully downloaded (no .crdownload),
    created AFTER start_time.

    Returns the full path of the downloaded file.
    """
    deadline = start_time + timeout

    while time.time() < deadline:
        files = os.listdir(download_dir)

        # ignore temp downloads
        if any(f.endswith(".crdownload") for f in files):
            time.sleep(poll_interval)
            continue

        # consider only files created AFTER start_time
        candidates = []
        for f in files:
            path = os.path.join(download_dir, f)
            if os.path.isfile(path) and os.path.getctime(path) >= start_time:
                candidates.append(path)

        if candidates:
            # return the newest valid file
            return max(candidates, key=os.path.getctime)

        time.sleep(poll_interval)

    raise TimeoutError("Download did not finish in time")
