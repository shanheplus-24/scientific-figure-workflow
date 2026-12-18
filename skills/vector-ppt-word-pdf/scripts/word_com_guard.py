"""Windows-only Word owner guard. No Office import/launch at module import time.
Start an explicit /x process with a private, known DOCX. Bind only its own document window,
never the ROT or a PID obtained by subtracting snapshots. Never kill unbound processes.
"""
import csv
import ctypes
import io
import os
import subprocess
import time
import zipfile
from contextlib import contextmanager
from pathlib import Path
from word_safety import CT, PR, R, W, MAIN, check


def word_pids():
    # Unfiltered output: a localized error/empty response must not look like 'no Word running'.
    result=subprocess.run(['tasklist','/FO','CSV','/NH'],capture_output=True,check=True,timeout=15)
    rows=list(csv.reader(io.StringIO(result.stdout.decode('mbcs',errors='replace'))))
    check(rows and all(len(row)>=2 and row[1].isdecimal() for row in rows),'unable to verify Windows process list')
    return {int(row[1]) for row in rows if row[0].casefold()=='winword.exe'}


def seed(path):
    with zipfile.ZipFile(path,'x',zipfile.ZIP_DEFLATED) as z:
        z.writestr('[Content_Types].xml',f'<Types xmlns="{CT}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="{MAIN}"/></Types>')
        z.writestr('_rels/.rels',f'<Relationships xmlns="{PR}"><Relationship Id="rId1" Type="{R}/officeDocument" Target="word/document.xml"/></Relationships>')
        z.writestr('word/document.xml',f'<w:document xmlns:w="{W}"><w:body><w:p/><w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1080" w:bottom="1080" w:left="1080" w:right="1080" w:header="624" w:footer="624" w:gutter="0"/></w:sectPr></w:body></w:document>')


def exe_path():
    import winreg
    key=r'SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\Winword.exe'
    with winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE,key) as h: exe=Path(winreg.QueryValueEx(h,'')[0].strip('"'))
    check(exe.is_file() and exe.name.casefold()=='winword.exe','Word App Path invalid'); return exe


def window_pid(hwnd):
    from ctypes import wintypes as wt
    pid=wt.DWORD(); ctypes.windll.user32.GetWindowThreadProcessId(wt.HWND(hwnd),ctypes.byref(pid)); return pid.value


def native_window(pid):
    from ctypes import wintypes as wt
    from comtypes.automation import IDispatch
    from comtypes.client import GetBestInterface
    u=ctypes.windll.user32; windows=[]; children=[]
    cb=ctypes.WINFUNCTYPE(wt.BOOL,wt.HWND,wt.LPARAM)
    def top(h,_):
        if window_pid(h)==pid: windows.append(h)
        return True
    def child(h,_):
        buf=ctypes.create_unicode_buffer(128); u.GetClassNameW(wt.HWND(h),buf,128)
        if buf.value=='_WwG' and window_pid(h)==pid: children.append(h)
        return True
    u.EnumWindows(cb(top),0)
    for h in windows: u.EnumChildWindows(wt.HWND(h),cb(child),0)
    for h in children:
        disp=ctypes.POINTER(IDispatch)()
        hr=ctypes.windll.oleacc.AccessibleObjectFromWindow(wt.HWND(h),wt.DWORD(0xfffffff0),ctypes.byref(IDispatch._iid_),ctypes.byref(disp))
        if hr==0 and disp: return GetBestInterface(disp).Application
    return None


def verify_owner(proc,word,path):
    check(proc.poll() is None and window_pid(word.ActiveWindow.Hwnd)==proc.pid,'cannot verify Word HWND/PID ownership')
    check(word.Documents.Count==1 and Path(word.ActiveDocument.FullName).resolve()==path.resolve(),'private seed is not the sole Word document')


@contextmanager
def private_word(directory):
    # Session-local mutex; creating/opening it is atomic and Windows releases the handle on exit.
    from ctypes import wintypes as wt
    api=ctypes.WinDLL('kernel32',use_last_error=True); fn=api.CreateMutexW
    fn.argtypes=(ctypes.c_void_p,wt.BOOL,wt.LPCWSTR); fn.restype=wt.HANDLE
    h=fn(None,False,r'Local\VectorWordPrivateAutomation'); error=ctypes.get_last_error()
    if not h: raise ctypes.WinError(error)
    try:
        if error==183: raise RuntimeError('another private Word automation session is active')
        with _owned_word(directory) as app: yield app
    finally: api.CloseHandle(wt.HANDLE(h))


@contextmanager
def _owned_word(directory):
    check(not word_pids(),'Word is already open; close it first')
    path=Path(directory)/'private-seed.docx'; seed(path)
    proc=subprocess.Popen([str(exe_path()),'/x','/a','/q',str(path)],cwd=directory)
    print(f'Private Word PID {proc.pid}; seed {path}',flush=True)
    word=None; bound=False
    try:
        deadline=time.monotonic()+25
        while time.monotonic()<deadline and proc.poll() is None:
            word=native_window(proc.pid)
            if word is not None: break
            time.sleep(.2)
        check(word is not None,'private Word native object unavailable')
        verify_owner(proc,word,path); bound=True
        check(word_pids()=={proc.pid},'another Word process appeared during startup')
        word.DisplayAlerts=0; word.AutomationSecurity=3
        original=word.Options.UpdateLinksAtOpen
        try:
            word.Options.UpdateLinksAtOpen=False
            yield word
        finally:
            word.Options.UpdateLinksAtOpen=original
    finally:
        if proc.poll() is None:
            if not bound: raise RuntimeError(f'unbound Word PID {proc.pid}: not closed; inspect manually')
            # Refuse to quit even our own instance if it acquired any foreign document.
            verify_owner(proc,word,path); word.Quit(0)
            try: proc.wait(timeout=15)
            except subprocess.TimeoutExpired as exc: raise RuntimeError(f'private Word PID {proc.pid} did not exit') from exc
