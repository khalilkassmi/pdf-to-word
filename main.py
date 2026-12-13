import ctypes
import os
import sys

# Sans console, sys.stdout et sys.stderr valent None : les bibliothèques qui écrivent dessus planteraient.
if sys.stdout is None:
    sys.stdout = open(os.devnull, "w")
if sys.stderr is None:
    sys.stderr = open(os.devnull, "w")

ctypes.windll.shcore.SetProcessDpiAwareness(1)

from pdf_to_word.app import main  # noqa: E402

if __name__ == "__main__":
    main()
