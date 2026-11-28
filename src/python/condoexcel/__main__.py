"""Permite executar: python -m condoexcel arquivo.xlsx"""

import sys

from .cli import main

sys.exit(main())
