"""Calculation in a SEPARATE PROCESS so it can be cancelled at any moment.

Why a process and not a thread: CP-SAT / HiGHS / CBC run inside native code; a Python thread cannot be stopped
there. Terminating the child process stops all solver threads immediately and frees memory.
No Qt here (testable headless). No business logic here: the child only calls engine.run_processing (SSOT).
Windows uses the 'spawn' start method; the EXE needs multiprocessing.freeze_support() in the entry point.
"""
import multiprocessing as mp
import os
import queue
import signal
import subprocess
import time
import traceback
from pathlib import Path

RESULT_GLOB = 'PrintPlan_*'


def _child(inp, norms, out, settings, q):
    """Runs in the child process. Messages: ('progress', n, text) / ('ok', path) / ('fail', text, report_path)."""
    if os.name != 'nt':
        try:
            os.setsid()
        except OSError:
            pass
    try:
        from engine.processor import run_processing, project_root
        s = dict(settings)
        s['_progress'] = lambda n, m: q.put(('progress', int(n), str(m)))
        q.put(('ok', run_processing(inp, norms, out, s)))
    except Exception as e:
        try:
            from engine.processor import project_root
            logs = project_root() / 'logs'
            logs.mkdir(exist_ok=True)
            (logs / 'gui_worker_error.log').write_text(traceback.format_exc(), encoding='utf-8')
        except Exception:
            pass
        q.put(('fail', str(e), getattr(e, 'result_path', '') or ''))


def kill_tree(pid):
    """Stops the calculation process AND its scenario worker processes (v3.0.5: variants run in parallel)."""
    if os.name == 'nt':
        try:
            subprocess.run(['taskkill', '/T', '/F', '/PID', str(pid)], stdout=subprocess.DEVNULL,
                           stderr=subprocess.DEVNULL, creationflags=getattr(subprocess, 'CREATE_NO_WINDOW', 0),
                           timeout=20)
        except Exception:
            return
    else:
        try:
            os.killpg(pid, signal.SIGKILL)
        except (OSError, ProcessLookupError):
            return


def _snapshot(folder):
    try:
        return {p.name for p in Path(folder).glob(RESULT_GLOB)}
    except OSError:
        return set()


class Run:
    """One calculation. poll() -> list of messages; cancel() stops it and removes partial output files."""

    def __init__(self, inp, norms, out, settings):
        self.out = str(out)
        # v3.3.0: ідентифікатор запуску в іменах його файлів — скасування видаляє ЛИШЕ файли цього запуску
        # (раніше — усі нові файли папки, що зачіпало паралельний запуск у спільний output)
        import uuid
        self.rid = uuid.uuid4().hex[:8]
        settings = dict(settings, _run_id=self.rid)
        ctx = mp.get_context('spawn')
        self.q = ctx.Queue()
        # daemon=False: the calculation starts scenario worker processes (a daemon may not have children)
        self.proc = ctx.Process(target=_child, args=(inp, norms, out, settings, self.q), daemon=False)
        self.proc.start()
        self.finished = False

    def poll(self, timeout=0.2):
        msgs = []
        try:
            msgs.append(self.q.get(timeout=timeout))
            while True:
                msgs.append(self.q.get_nowait())
        except queue.Empty:
            pass
        if any(m[0] in ('ok', 'fail') for m in msgs):
            self.finished = True
            return msgs
        if not self.proc.is_alive() and not self.finished:
            time.sleep(0.3)
            try:
                while True:
                    msgs.append(self.q.get_nowait())
            except queue.Empty:
                pass
            if not any(m[0] in ('ok', 'fail') for m in msgs):
                msgs.append(('fail', f'Процес розрахунку завершився аварійно (код {self.proc.exitcode}). Див. logs.', ''))
            self.finished = True
        return msgs

    def alive(self):
        return self.proc.is_alive()

    def cancel(self, wait=10):
        """Stops the child process and deletes the files this run created in the output folder. Returns removed names."""
        if self.proc.is_alive():
            kill_tree(self.proc.pid)
            self.proc.join(wait)
        if self.proc.is_alive():
            self.proc.terminate()
            self.proc.join(wait)
            if self.proc.is_alive():
                self.proc.kill()
                self.proc.join(wait)
        self.finished = True
        removed = []
        try:
            mine = sorted(p for p in Path(self.out).iterdir() if self.rid in p.name)
        except OSError:
            mine = []
        for path in mine:
            for _ in range(5):
                try:
                    if path.is_dir():
                        import shutil
                        shutil.rmtree(path)
                    else:
                        path.unlink()
                    removed.append(path.name)
                    break
                except FileNotFoundError:
                    break
                except OSError:
                    time.sleep(0.2)
        try:
            self.q.close()
        except Exception:
            pass
        return removed
