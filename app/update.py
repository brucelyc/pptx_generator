#!/usr/bin/env python3
"""Check GitHub for a newer version of the Windows package and install it.

Only files of the package are written; anything else in the folder is left
alone. A file that is about to be replaced is copied to 備份\\<old version>\\
first. The bundled python folder is never touched: it is running this script.
"""
import io
import os
import re
import shutil
import sys
import urllib.request
import zipfile
from pathlib import Path

REPO = 'brucelyc/pptx_generator'
VERSION_FILE = 'app/build_template.py'
VERSION_URL = 'https://raw.githubusercontent.com/%s/main/%s' % (REPO, VERSION_FILE)
ZIP_URL = 'https://codeload.github.com/%s/zip/refs/heads/main' % REPO


def version_of(data):
    found = re.search(r"^VERSION = '([\d.]+)'", data.decode('utf-8-sig'), re.M)
    if not found:
        raise ValueError('找不到版本號')
    return found.group(1)


def number(version):
    return tuple(int(x) for x in version.split('.'))


def fetch(url):
    request = urllib.request.Request(url, headers={'User-Agent': 'pptx-generator-update'})
    with urllib.request.urlopen(request, timeout=60) as reply:
        return reply.read()


def package_files(data):
    """{relative path: bytes} of a GitHub zip, without its top folder."""
    files = {}
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        if z.testzip():
            raise ValueError('下載的壓縮檔已損壞')
        for info in z.infolist():
            if info.is_dir():
                continue
            name = info.filename.split('/', 1)[1]
            parts = name.split('/')
            if '\\' in name or ':' in name or '' in parts or '..' in parts:
                raise ValueError('壓縮檔內有不安全的路徑：%s' % name)
            files[name] = z.read(info)
    return files


def install(root, files, old):
    """Write the changed files; put everything back if one of them fails."""
    changed = [name for name, data in files.items()
               if not name.startswith('python/')
               and not ((root / name).is_file() and (root / name).read_bytes() == data)]
    changed.sort(key=lambda name: name == VERSION_FILE)  # the version marker goes last
    backup, n = root / '備份' / old, 1
    while backup.exists():
        n += 1
        backup = root / '備份' / ('%s(%d)' % (old, n))
    saved, added = [], []
    try:
        for name in changed:
            target = root / name
            if target.is_file():
                copy = backup / name
                copy.parent.mkdir(parents=True, exist_ok=True)
                shutil.copy2(target, copy)
                saved.append(name)
            else:
                added.append(name)
            target.parent.mkdir(parents=True, exist_ok=True)
            temporary = target.with_name(target.name + '.new')
            temporary.write_bytes(files[name])
            try:
                os.replace(temporary, target)
            finally:
                if temporary.exists():
                    temporary.unlink()
    except BaseException:  # also Ctrl+C half way through
        for name in saved:
            shutil.copy2(backup / name, root / name)
        for name in added:
            if (root / name).is_file():
                (root / name).unlink()
        raise
    return changed, saved, backup


def main(root):
    current = version_of((root / VERSION_FILE).read_bytes())
    print('簡報產生器 目前版本 %s' % current)
    print('檢查新版本中……')
    latest = version_of(fetch(VERSION_URL))
    if number(latest) <= number(current):
        print('已經是最新版本。')
        return 0
    answer = input('最新版本 %s，要更新嗎？(Y/N) ' % latest).strip().lower()
    if answer not in ('y', 'yes'):
        print('沒有更新。')
        return 0
    print('下載中，檔案較大，請稍候……')
    files = package_files(fetch(ZIP_URL))
    if VERSION_FILE not in files or number(version_of(files[VERSION_FILE])) <= number(current):
        raise ValueError('下載到的不是新版本，請稍後再試')
    python_changed = any(name.startswith('python/') and
                         not ((root / name).is_file() and (root / name).read_bytes() == data)
                         for name, data in files.items())
    changed, saved, backup = install(root, files, current)
    print('已更新到 %s，共 %d 個檔案。' % (version_of(files[VERSION_FILE]), len(changed)))
    if saved:
        print('被取代的舊檔案備份在：%s' % backup)
        if any(name.startswith('app/template/') for name in saved):
            print('樣板有更新。若您在舊樣板加過頁面（例如流程圖），請從備份複製過來。')
    if python_changed:
        print('注意：內附的 python 資料夾也有更新，請到下列網址重新下載整包：')
        print('https://github.com/%s' % REPO)
    return 0


if __name__ == '__main__':
    try:
        sys.exit(main(Path(__file__).resolve().parent.parent))
    except (OSError, ValueError, zipfile.BadZipFile, EOFError, KeyboardInterrupt) as error:
        print('更新失敗，原有版本沒有變動。\n原因：%s: %s' % (type(error).__name__, error))
        sys.exit(1)
