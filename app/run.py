import sys
from pathlib import Path

import build_template as bt
import build_template_pptx  # noqa: layouts for converted decks
import pptx_to_md
sys.path.insert(0, str(bt.ROOT / 'scripts'))
from validate_pptx import validate


def free_name(path):
    n, out = 1, path
    while out.exists():
        n += 1
        out = path.with_name('%s(%d).pptx' % (path.stem, n))
    return out


def free_folder(path):
    n, out = 1, path
    while out.exists():
        n += 1
        out = path.with_name('%s(%d)' % (path.name, n))
    return out


def main(args):
    print('簡報產生器 %s 版\n' % bt.VERSION)
    keep = '--pictures' in args
    args = [a for a in args if a != '--pictures']
    if not args:
        print('沒有指定檔案，改用使用說明範例.md 試跑。\n')
        args = [str(bt.ROOT.parent / '使用說明範例.md')]
    failed = 0
    for arg in args:
        source = Path(arg).resolve()
        print('讀取：%s' % source)
        try:
            if not source.exists():
                raise SystemExit('找不到這個檔案或資料夾')
            if source.suffix.lower() == '.pptx':
                folder = free_folder(source.parent / (source.stem + '_轉換'))
                pptx_to_md.convert(source, folder, keep)
                content = folder / (source.stem + '.md')
                out = folder / (source.stem + '.pptx')
            else:
                content = source
                name = source.stem if source.is_file() else source.name
                out = free_name(source.parent / (name + '.pptx'))
            report = bt.build(content, bt.ROOT / 'template' / '樣板_合成底圖.pptx', out)
            if validate(out, verbose=False):
                raise SystemExit('產出的檔案未通過結構檢查：%s' % out)
            print('完成：%d 頁 -> %s\n' % (len(report), out))
        except SystemExit as error:
            print('錯誤：\n%s\n' % error)
            failed = 1
        except PermissionError:
            print('錯誤：無法寫入檔案，請確認資料夾可寫入、簡報沒有被開啟。\n')
            failed = 1
        except Exception as error:  # an unexpected shape of source deck
            print('錯誤：無法轉換這份簡報（%s: %s）\n' % (type(error).__name__, error))
            failed = 1
    return failed


sys.exit(main(sys.argv[1:]))
