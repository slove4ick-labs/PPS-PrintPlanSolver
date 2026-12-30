"""QThread worker: watches the calculation process (src/run_process.py) off the GUI thread.
Errors become signals, never crashes. cancel() stops the calculation at any stage."""
from PySide6.QtCore import QThread, Signal
from src.run_process import Run


class Worker(QThread):
    progress = Signal(int, str)
    success = Signal(str)
    failure = Signal(str, str)
    cancelled = Signal(list)

    def __init__(self, inp, norms, out, settings):
        super().__init__()
        self.args = (inp, norms, out, settings)
        self._cancel = False
        self.run_ = None

    def cancel(self):
        self._cancel = True

    def run(self):
        try:
            self.run_ = Run(*self.args)
        except Exception as e:
            self.failure.emit(f'Не вдалося запустити процес розрахунку: {e}', '')
            return
        while True:
            if self._cancel:
                self.cancelled.emit(self.run_.cancel())
                return
            for m in self.run_.poll(0.2):
                if m[0] == 'progress':
                    self.progress.emit(m[1], m[2])
                elif m[0] == 'ok':
                    self.success.emit(m[1])
                    return
                elif m[0] == 'fail':
                    self.failure.emit(m[1], m[2])
                    return
