"""命令行：生成 GMR 演示数据。

真正的生成逻辑在 gmr_core/demo.py（界面「用示例数据试用」用的是同一个函数），
这里只是一个能让非开发同学直接双击/拷贝运行的薄入口。

    python tools/make_demo_data.py --out ../demo-data
    python tools/make_demo_data.py --out ../demo-data --seed 48
"""
from __future__ import annotations

import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from gmr_core.demo import main   # noqa: E402

if __name__ == "__main__":
    raise SystemExit(main())
