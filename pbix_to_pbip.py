"""
Batch convert .pbix files to .pbip by driving Power BI Desktop's UI (Windows only).

Uses UIA InvokePattern (not mouse SendInput) so it still works when another
elevated window is in the foreground.

Setup:
    python -m venv .venv
    .venv\\Scripts\\pip install -r requirements.txt
    In Power BI Desktop, once: File > Options > Preview features, enable
    "Power BI Project (.pbip) Save option" (and PBIR if offered). Restart Desktop.
    Do NOT run Power BI Desktop as Administrator — UIA cannot drive elevated windows.

Usage:
    .venv\\Scripts\\python pbix_to_pbip.py pbix_files --out converted_pbip_files
    .venv\\Scripts\\python pbix_to_pbip.py pbix_files --inspect

Each report becomes:
    <out>\\<name>.pbip
    <out>\\<name>.Report\\
    <out>\\<name>.SemanticModel\\
"""
from __future__ import annotations

import argparse
import csv
import logging
import re
import subprocess
import time
from pathlib import Path

from pywinauto import Application, Desktop

log = logging.getLogger("pbix2pbip")
UIA = Desktop(backend="uia")

PBI_EXE_CANDIDATES = [
    Path(r"C:\Program Files\Microsoft Power BI Desktop\bin\PBIDesktop.exe"),
    Path(r"C:\Program Files\Microsoft Power BI Desktop\bin\x64\PBIDesktop.exe"),
]


def find_pbi_exe() -> Path:
    for p in PBI_EXE_CANDIDATES:
        if p.exists():
            return p
    raise FileNotFoundError("PBIDesktop.exe not found under Program Files")


def kill_desktop():
    """Best-effort terminate. Elevated instances may refuse — log and continue."""
    r = subprocess.run(
        ["taskkill", "/F", "/IM", "PBIDesktop.exe"],
        capture_output=True,
        text=True,
    )
    if r.returncode != 0 and r.stderr.strip():
        log.warning("taskkill: %s", r.stderr.strip())
    time.sleep(2)


def wait_for(fn, timeout, interval=1.0, what="condition"):
    end = time.time() + timeout
    last_err = None
    while time.time() < end:
        try:
            result = fn()
            if result:
                return result
        except Exception as e:
            last_err = e
        time.sleep(interval)
    raise TimeoutError(f"Timed out waiting for {what}" + (f" ({last_err})" if last_err else ""))


def invoke_ctrl(ctrl, label=""):
    """Drive a control without SendInput/mouse (works under UIPI constraints)."""
    try:
        ctrl.invoke()
        log.info("invoke %s", label)
        return True
    except Exception:
        pass
    try:
        ctrl.select()
        log.info("select %s", label)
        return True
    except Exception:
        pass
    try:
        ctrl.click()
        log.info("click() %s", label)
        return True
    except Exception as e:
        log.debug("could not activate %s: %s", label, e)
        return False


def find_and_invoke(parent, titles, types=("Button", "MenuItem", "ListItem", "TabItem", "Hyperlink", "Text")):
    for title in titles:
        for ctype in types:
            try:
                spec = parent.child_window(title=title, control_type=ctype, found_index=0)
                if spec.exists(timeout=0.5):
                    if invoke_ctrl(spec.wrapper_object(), f"{title}/{ctype}"):
                        return True
            except Exception:
                continue
    return False


def dump_controls(win, path="controls_dump.txt"):
    with open(path, "w", encoding="utf-8") as f:
        import contextlib
        with contextlib.redirect_stdout(f):
            win.print_control_identifiers()
    log.info("Control tree written to %s", path)


def connect_report(stem: str, timeout: int) -> Application:
    def ready():
        for w in UIA.windows():
            try:
                title = w.window_text() or ""
            except Exception:
                continue
            if stem not in title:
                continue
            try:
                app = Application(backend="uia").connect(handle=w.handle)
                top = app.window(handle=w.handle)
                # Prefer a window that exposes File and is not the elevated orphan
                # we cannot drive — File lookup succeeding is enough signal.
                if top.child_window(title="File", control_type="TabItem").exists(timeout=0.3) or \
                   top.child_window(title="File", control_type="Button").exists(timeout=0.3):
                    return app
            except Exception:
                continue
        return None

    return wait_for(ready, timeout, 2, f"report window for {stem}")


def open_save_as_dialog(app: Application):
    main = app.top_window()
    if not find_and_invoke(main, ["File"], types=("Button", "MenuItem", "TabItem")):
        raise RuntimeError("Could not activate File. Is Desktop elevated? Run without Admin.")
    time.sleep(1.2)
    if not find_and_invoke(main, ["Save as", "Save As"]):
        raise RuntimeError("Could not find Save as. Run with --inspect.")
    time.sleep(1.2)
    if not find_and_invoke(
        main,
        ["Browse this device", "Browse", "This device", "This PC"],
        types=("Button", "ListItem", "Hyperlink", "Text", "MenuItem"),
    ):
        raise RuntimeError("Could not find 'Browse this device' after Save as.")
    time.sleep(2)

    def dialog():
        top = app.top_window()
        # Classic dialog is often a child Window titled "Save As".
        for title_re in (r"^Save As$", r"^Save as$", r"^Save a Copy.*"):
            spec = top.child_window(title_re=title_re, control_type="Window")
            if spec.exists(timeout=0.3):
                return spec
        # Fallback: any descendant edit auto_id 1001.
        edit = top.child_window(auto_id="1001", control_type="Edit")
        if edit.exists(timeout=0.3):
            return top
        for w in UIA.windows():
            t = (w.window_text() or "").strip()
            if re.match(r"^Save ", t, re.I):
                return Application(backend="uia").connect(handle=w.handle).window(handle=w.handle)
        return None

    return wait_for(dialog, 45, what="Save As dialog")


def fill_save_dialog(dlg_spec, target: Path):
    target.parent.mkdir(parents=True, exist_ok=True)
    target_str = str(target.resolve())

    # Narrow to the nested "Save As" window when dlg_spec is the main report window.
    scope = dlg_spec
    nested = dlg_spec.child_window(title_re=r"^Save As$", control_type="Window")
    if nested.exists(timeout=0.5):
        scope = nested

    combo = scope.child_window(auto_id="FileTypeControlHost", control_type="ComboBox")
    if not combo.exists(timeout=1):
        combo = scope.child_window(auto_id="1003", control_type="ComboBox")
    chosen = False
    if combo.exists(timeout=1):
        try:
            combo.select("Power BI project files (*.pbip)")
            chosen = True
        except Exception:
            try:
                wrap = combo.wrapper_object()
                wrap.expand()
                time.sleep(0.4)
                for item in wrap.children(control_type="ListItem"):
                    text = item.window_text() or ""
                    if re.search(r"pbip|project files", text, re.I):
                        invoke_ctrl(item, text)
                        chosen = True
                        break
            except Exception as e:
                log.warning("file-type combo failed: %s", e)
    if not chosen:
        log.warning("No .pbip type selected; relying on extension in path.")

    name = scope.child_window(auto_id="1001", control_type="Edit")
    if not name.exists(timeout=1):
        name = scope.child_window(title="File name:", control_type="Edit")
    # Changing the type combo can rewrite the path to the open file's folder —
    # set the full destination twice with a short pause so it sticks.
    name.set_edit_text(target_str)
    time.sleep(0.4)
    name.set_edit_text(target_str)

    # auto_id=1 is the primary button inside the Win32 Save As dialog.
    save_btn = scope.child_window(auto_id="1", control_type="Button")
    if save_btn.exists(timeout=1):
        label = save_btn.window_text()
        if (label or "").lower() == "open":
            # Folder is highlighted — re-set filename then try again.
            name.set_edit_text(target_str)
            time.sleep(0.3)
        invoke_ctrl(save_btn.wrapper_object(), f"primary({label!r})")
        return

    edit = scope.child_window(auto_id="1001", control_type="Edit").wrapper_object()
    parent = edit.parent()
    for _ in range(6):
        if parent is None:
            break
        for b in parent.children(control_type="Button"):
            if (b.window_text() or "") == "Save" or b.element_info.automation_id == "1":
                invoke_ctrl(b, "Save via parent walk")
                return
        parent = parent.parent()
    raise RuntimeError("Could not find Save button in dialog")


def dismiss_prompts(seconds=12):
    end = time.time() + seconds
    while time.time() < end:
        for w in UIA.windows():
            try:
                title = (w.window_text() or "")
            except Exception:
                continue
            # Only touch small prompt windows — never the main report ribbon "Save".
            if not re.search(r"Power BI|Confirm|Warning|Microsoft|Project|Save As|Save a", title, re.I):
                continue
            if re.search(r"Grok Build|Chrome|Explorer|Telegram", title, re.I):
                continue
            try:
                app = Application(backend="uia").connect(handle=w.handle)
                wrap = app.window(handle=w.handle)
            except Exception:
                continue
            find_and_invoke(
                wrap,
                ["OK", "Yes", "Continue", "Got it", "Create", "Apply"],
                types=("Button",),
            )
        time.sleep(0.4)


def close_report(app: Application | None):
    try:
        if app:
            app.top_window().close()
            time.sleep(1)
            for w in UIA.windows():
                try:
                    wrap = Application(backend="uia").connect(handle=w.handle).window(handle=w.handle)
                    find_and_invoke(
                        wrap,
                        ["Don't save", "Do not save", "Don\u2019t save", "No"],
                        types=("Button",),
                    )
                except Exception:
                    pass
    except Exception:
        pass
    time.sleep(1)
    kill_desktop()


def project_artifacts(out_root: Path, stem: str) -> tuple[Path, Path, Path]:
    # Power BI writes siblings next to the .pbip path's directory.
    return (
        out_root / f"{stem}.pbip",
        out_root / f"{stem}.Report",
        out_root / f"{stem}.SemanticModel",
    )


def convert_one(pbix: Path, out_root: Path, timeout: int, inspect: bool):
    stem = pbix.stem
    target, report_dir, model_dir = project_artifacts(out_root, stem)
    if target.exists() and report_dir.exists() and model_dir.exists():
        return "skipped"

    kill_desktop()
    exe = find_pbi_exe()
    subprocess.Popen([str(exe), str(pbix.resolve())])
    app = connect_report(stem, timeout)
    time.sleep(3)

    if inspect:
        dump_controls(app.top_window())
        return "inspected"

    dlg = open_save_as_dialog(app)
    fill_save_dialog(dlg, target)
    dismiss_prompts(12)

    def saved():
        return target.exists() and (report_dir.exists() or model_dir.exists())

    wait_for(saved, 180, 1, f"{target.name} project to be written")
    time.sleep(3)
    close_report(app)
    return "converted"


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("folder", type=Path)
    ap.add_argument("--out", type=Path, default=None, help="Output root (default: <folder>\\_pbip)")
    ap.add_argument("--recursive", action="store_true")
    ap.add_argument("--timeout", type=int, default=240, help="Seconds to wait for each report to load")
    ap.add_argument("--inspect", action="store_true", help="Dump UI controls for the first file and exit")
    args = ap.parse_args()

    logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(message)s")
    out_root = args.out or (args.folder / "_pbip")
    out_root.mkdir(parents=True, exist_ok=True)

    pattern = "**/*.pbix" if args.recursive else "*.pbix"
    files = sorted(p for p in args.folder.glob(pattern) if out_root not in p.parents)
    log.info("Found %d pbix files", len(files))

    results = []
    for i, pbix in enumerate(files, 1):
        log.info("[%d/%d] %s", i, len(files), pbix.name)
        t0 = time.time()
        try:
            status, err = convert_one(pbix, out_root, args.timeout, args.inspect), ""
            log.info("Status: %s", status)
        except Exception as e:
            status, err = "failed", str(e)
            log.error("Failed: %s", e)
            kill_desktop()
        results.append((str(pbix), status, err, round(time.time() - t0, 1)))
        if args.inspect:
            break

    with open(out_root / "conversion_log.csv", "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(["file", "status", "error", "seconds"])
        w.writerows(results)

    failed = [r for r in results if r[1] == "failed"]
    log.info(
        "Done. %d ok/skipped, %d failed. Log: %s",
        len(results) - len(failed),
        len(failed),
        out_root / "conversion_log.csv",
    )


if __name__ == "__main__":
    main()
