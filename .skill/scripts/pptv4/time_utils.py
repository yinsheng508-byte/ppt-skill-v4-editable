from datetime import datetime


def now_iso():
    return datetime.now().astimezone().isoformat(timespec="seconds")
