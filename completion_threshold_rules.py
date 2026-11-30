"""Compatibility import for existing out-of-repository report tools."""

import sys

from report_excel import completion_thresholds

sys.modules[__name__] = completion_thresholds
