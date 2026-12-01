"""PDFium (pypdfium2) is not thread-safe: two threads using it at once can
abort the whole process (the web server serves requests on several threads).
Every pdfium use holds this lock, from opening the document to closing it."""
import threading

PDFIUM_LOCK = threading.RLock()


def pdfium_locked(fn):
    """Run `fn` holding PDFIUM_LOCK."""
    import functools

    @functools.wraps(fn)
    def wrapper(*args, **kwargs):
        with PDFIUM_LOCK:
            return fn(*args, **kwargs)
    return wrapper
