"""Run every lesson in order. Handy for regenerating all output files.

    python run_all.py
"""

import runpy
import sys
from pathlib import Path

LESSONS_DIR = Path(__file__).resolve().parent / "lessons"


def main() -> None:
    # Lessons import a sibling helper (_bootstrap) and each other, so run
    # them with the lessons/ directory on the path.
    sys.path.insert(0, str(LESSONS_DIR))

    scripts = sorted(LESSONS_DIR.glob("lesson*.py"))
    for script in scripts:
        print(f"\n=== {script.name} ===")
        runpy.run_path(str(script), run_name="__main__")

    print("\nAll lessons complete. See the output/ folder.")


if __name__ == "__main__":
    main()
