"""Compatibility import for existing out-of-repository report tools."""

import sys

from report_excel import pivot_layout

sys.modules[__name__] = pivot_layout
