"""
Launcher: run this from Visual Studio or VS Code (F5). No PowerShell needed.
"""
import sys
from pathlib import Path

# Ensure project root is on path when run from IDE
root = Path(__file__).resolve().parent
if str(root) not in sys.path:
    sys.path.insert(0, str(root))

from app.main import main

if __name__ == "__main__":
    main()
