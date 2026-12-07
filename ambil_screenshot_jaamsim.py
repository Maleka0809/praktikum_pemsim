"""
Menangkap tangkapan layar asli jendela GUI JaamSim 2026-05 untuk:
1. figures/jaamsim_soal_10_2_zippytel.png
2. figures/jaamsim_soal_10_2_klunkytel.png
3. figures/jaamsim_soal_10_4_jobshop.png
"""

import ctypes
import subprocess
import time
from pathlib import Path
from PIL import Image, ImageGrab
import win32con
import win32gui
import win32ui


JAAMSIM_EXE = r"C:\Users\Maleka Ghaniya\Downloads\JaamSim2026-05.exe"
BASE_DIR = Path(__file__).resolve().parent
MODEL_DIR = BASE_DIR / "jaamsim_models"
FIG_DIR = BASE_DIR / "figures"
FIG_DIR.mkdir(exist_ok=True)


def set_dpi_aware():
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(2)
    except Exception:
        try:
            ctypes.windll.user32.SetProcessDPIAware()
        except Exception:
            pass


def find_jaamsim_windows():
    wins = []
    def enum_cb(hwnd, _):
        if win32gui.IsWindowVisible(hwnd):
            title = win32gui.GetWindowText(hwnd)
            if title and ("JaamSim" in title or "View1" in title):
                rect = win32gui.GetWindowRect(hwnd)
                w = rect[2] - rect[0]
                h = rect[3] - rect[1]
                if w > 250 and h > 80:
                    wins.append((hwnd, title, rect, w * h))
    win32gui.EnumWindows(enum_cb, None)
    return wins


def capture_hwnd_printwindow(hwnd):
    """Menangkap jendela menggunakan Win32 PrintWindow (PW_RENDERFULLCONTENT = 2)."""
    left, top, right, bot = win32gui.GetWindowRect(hwnd)
    w, h = right - left, bot - top
    if w <= 0 or h <= 0:
        return None
    hwndDC = win32gui.GetWindowDC(hwnd)
    mfcDC = win32ui.CreateDCFromHandle(hwndDC)
    saveDC = mfcDC.CreateCompatibleDC()
    saveBitMap = win32ui.CreateBitmap()
    saveBitMap.CreateCompatibleBitmap(mfcDC, w, h)
    saveDC.SelectObject(saveBitMap)
    result = ctypes.windll.user32.PrintWindow(hwnd, saveDC.GetSafeHdc(), 2)
    bmpinfo = saveBitMap.GetInfo()
    bmpstr = saveBitMap.GetBitmapBits(True)
    img = Image.frombuffer("RGB", (bmpinfo["bmWidth"], bmpinfo["bmHeight"]), bmpstr, "raw", "BGRX", 0, 1)
    win32gui.DeleteObject(saveBitMap.GetHandle())
    saveDC.DeleteDC()
    mfcDC.DeleteDC()
    win32gui.ReleaseDC(hwnd, hwndDC)
    if result != 1:
        return None
    return img


def add_gui_enhancements(cfg_path: Path, tmp_cfg: Path):
    txt = cfg_path.read_text(encoding="ascii")
    extra = (
        "\n# --- Pengaturan Visual Tangkapan Layar GUI ---\n"
        "Simulation ShowLabels { TRUE }\n"
        "Simulation ShowEntityFlow { TRUE }\n"
        "Simulation ShowModelBuilder { FALSE }\n"
        "Simulation ShowObjectSelector { FALSE }\n"
        "Simulation ShowInputEditor { FALSE }\n"
        "Simulation ShowOutputViewer { FALSE }\n"
        "Simulation ShowPropertyViewer { FALSE }\n"
        "Simulation ShowLogViewer { FALSE }\n"
        "View1 WindowSize { 1120 600 }\n"
        "View1 WindowPosition { 60 110 }\n"
    )
    idx = txt.find("# --- Output Replikasi")
    if idx != -1:
        txt = txt[:idx] + extra + "\n" + txt[idx:]
    else:
        txt += extra
    tmp_cfg.write_text(txt, encoding="ascii")


def capture_model_gui(cfg_name: str, out_png: str):
    cfg_path = MODEL_DIR / cfg_name
    tmp_cfg = MODEL_DIR / f"_gui_{cfg_name}"
    add_gui_enhancements(cfg_path, tmp_cfg)

    subprocess.run(["taskkill", "/F", "/IM", "JaamSim2026-05.exe"], capture_output=True)
    time.sleep(0.5)

    # Jalankan JaamSim GUI (tanpa -h) dan langsung jalankan 1 replikasi sebentar agar KPI terisi?
    # Catatan: tanpa -b/-h JaamSim membuka GUI penuh; kita pakai -q? Tidak, buka GUI normal!
    proc = subprocess.Popen([JAAMSIM_EXE, str(tmp_cfg.resolve())])
    try:
        target = None
        for _ in range(30):
            time.sleep(0.5)
            wins = find_jaamsim_windows()
            view_wins = [w for w in wins if "View1" in w[1]]
            if view_wins:
                target = max(view_wins, key=lambda x: x[3])
                break
        if target is None:
            wins = find_jaamsim_windows()
            if not wins:
                log_f = tmp_cfg.with_suffix(".log")
                log_txt = log_f.read_text(errors="replace") if log_f.exists() else ""
                raise RuntimeError(f"Jendela JaamSim tidak muncul untuk {cfg_name}. Log:\n{log_txt}")
            target = max(wins, key=lambda x: x[3])

        # Tunggu OpenGL selesai render
        time.sleep(3.0)
        hwnd = target[0]
        try:
            win32gui.ShowWindow(hwnd, win32con.SW_RESTORE)
            win32gui.SetForegroundWindow(hwnd)
        except Exception:
            pass
        time.sleep(0.8)

        wins = find_jaamsim_windows()
        print(f"  Windows untuk {cfg_name}:", [(w[1], w[2]) for w in wins])

        img = capture_hwnd_printwindow(hwnd)
        # Cek apakah PrintWindow menghasilkan gambar non-kosong/non-hitam
        if img is not None:
            extrema = img.convert("L").getextrema()
            print(f"  PrintWindow extrema={extrema}, size={img.size}")
            if extrema[1] - extrema[0] < 10:
                img = None

        if img is None:
            # Fallback: clamped ImageGrab
            sw = ctypes.windll.user32.GetSystemMetrics(0)
            sh = ctypes.windll.user32.GetSystemMetrics(1)
            l, t, r, b = win32gui.GetWindowRect(hwnd)
            bbox = (max(0, l), max(0, t), min(sw, r), min(sh, b))
            print(f"  Fallback ImageGrab bbox={bbox} (screen={sw}x{sh})")
            img = ImageGrab.grab(bbox=bbox)

        out_path = FIG_DIR / out_png
        img.save(out_path, dpi=(220, 220))
        print(f"Tersimpan screenshot GUI JaamSim: {out_path} ({img.width}x{img.height}px)")
    finally:
        proc.terminate()
        subprocess.run(["taskkill", "/F", "/IM", "JaamSim2026-05.exe"], capture_output=True)
        time.sleep(0.5)
        for ext in ("", ".log", ".dat"):
            f = tmp_cfg.with_suffix(ext) if ext else tmp_cfg
            if f.exists():
                f.unlink()


def main():
    set_dpi_aware()
    capture_model_gui("Soal_10_2_Zippytel.cfg", "jaamsim_soal_10_2_zippytel.png")
    capture_model_gui("Soal_10_2_Klunkytel.cfg", "jaamsim_soal_10_2_klunkytel.png")
    capture_model_gui("Soal_10_4_JobShop_AltB_WS2.cfg", "jaamsim_soal_10_4_jobshop.png")


if __name__ == "__main__":
    main()
