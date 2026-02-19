"""
Pytest conftest — auto-registers the XL Automation plugin.

When running ``pytest`` from this project root, the plugin is loaded
automatically, enabling --xl-config and all evidence-collection hooks.

Usage:
    pytest --xl-config=config.yaml -v
    pytest --xl-config=config.yaml --xl-retry=2 --xl-video=on_failure
"""

pytest_plugins = ["xl_automation.pytest_runner"]
