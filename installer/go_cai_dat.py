"""Phần gỡ cài đặt dự phòng, do go_cai_dat.bat gọi khi trình gỡ mặc định (unins000.exe) bị chặn.

Xoá mục của app trong danh sách ứng dụng của Windows và các lối tắt. Chỉ làm khi mục đó
đúng là của bản cài nằm trong thư mục này, để không đụng tới một bản cài ở nơi khác.
"""
import os
import shutil
import winreg
from pathlib import Path

APP_NAME = "OCR tiếng Việt"
UNINSTALL_KEY = r"Software\Microsoft\Windows\CurrentVersion\Uninstall\{BF052983-E4FE-432D-9215-EC69F1E0E8EB}_is1"
SHELL_FOLDERS = r"Software\Microsoft\Windows\CurrentVersion\Explorer\User Shell Folders"
HERE = Path(__file__).resolve().parent


def shell_folder(name: str) -> Path:
    with winreg.OpenKey(winreg.HKEY_CURRENT_USER, SHELL_FOLDERS) as key:
        return Path(os.path.expandvars(winreg.QueryValueEx(key, name)[0]))


def registered_here() -> bool:
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, UNINSTALL_KEY) as key:
            app_path = winreg.QueryValueEx(key, "Inno Setup: App Path")[0]
    except OSError:
        return False
    return Path(app_path).resolve() == HERE


def main() -> None:
    if not registered_here():
        print("Khong thay muc dang ky cua ban cai nay - chi xoa file.")
        return
    winreg.DeleteKey(winreg.HKEY_CURRENT_USER, UNINSTALL_KEY)
    shutil.rmtree(shell_folder("Programs") / APP_NAME, ignore_errors=True)
    (shell_folder("Desktop") / f"{APP_NAME}.lnk").unlink(missing_ok=True)
    print("Da xoa muc trong danh sach ung dung va cac loi tat.")


if __name__ == "__main__":
    main()
