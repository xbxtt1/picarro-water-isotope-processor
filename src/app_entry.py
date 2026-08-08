# -*- coding: utf-8 -*-
"""exe 统一入口：
- 普通启动：图形界面；
- 带 --worker：后台处理模式（由界面 exe 自举调用，输出写入日志文件）。
"""

import os
import sys


def main():
    if '--worker' in sys.argv:
        args = [a for a in sys.argv[1:] if a != '--worker']
        if '--stdout-file' in args:
            i = args.index('--stdout-file')
            if i + 1 < len(args):
                out_log = args[i + 1]
                args = args[:i] + args[i + 2:]
                try:
                    sys.stdout = open(out_log, 'w', encoding='utf-8', errors='replace')
                except Exception:
                    pass
        sys.argv = ['picarro_process'] + args
        import picarro_process
        sys.exit(picarro_process.main() or 0)

    import picarro_gui
    picarro_gui.main()


if __name__ == '__main__':
    main()
