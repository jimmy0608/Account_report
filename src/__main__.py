"""__main__ 支援 python -m src 執行"""
from .main import main, _parse_cli_args
import sys

if __name__ == "__main__":
    j, c, p = _parse_cli_args(sys.argv[1:])
    sys.exit(main(j, c, p))
