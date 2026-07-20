"""Tiny helper so lesson scripts can import the shared `accounting` module
from the sibling `src/` folder, regardless of the current directory.

In a packaged project you would use a proper package install instead, but
for a self-contained teaching demo this keeps each lesson runnable with a
plain `python lessons/lessonN_...py`.
"""

import sys
from pathlib import Path


def add_src_to_path() -> None:
    src = Path(__file__).resolve().parent.parent / "src"
    if str(src) not in sys.path:
        sys.path.insert(0, str(src))
