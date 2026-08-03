"""Allow ``python -m mergemill`` as well as the installed ``mergemill`` script."""

import sys

from .cli import main

if __name__ == "__main__":
    sys.exit(main())
