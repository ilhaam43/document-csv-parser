"""Compatibility import for existing out-of-repository report tools."""

import sys

from report_excel import automation_lock

sys.modules[__name__] = automation_lock
