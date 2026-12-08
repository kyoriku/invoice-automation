import os
import sys

# Colours turn off when output isn't going to a terminal (e.g. redirected to a file)
# or when the NO_COLOR environment variable is set (https://no-color.org)
_ENABLED = getattr(sys.stdout, "isatty", lambda: False)() and not os.environ.get("NO_COLOR")

GREEN = "\033[32m" if _ENABLED else ""
RED = "\033[31m" if _ENABLED else ""
YELLOW = "\033[33m" if _ENABLED else ""
CYAN = "\033[36m" if _ENABLED else ""
RESET = "\033[0m" if _ENABLED else ""