"""Synthetic Click-to-Run registry tests. Never call PowerShell or Office."""

from unittest import TestCase
from unittest.mock import patch

from office_janitor import detect, registry_tools


class _FakeRegistry:
    KEY_WOW64_32KEY = 0x200
    KEY_WOW64_64KEY = 0x100

    def __init__(self):
        self.keys = {}
        self.opens = []

    def OpenKey(self, hive, path, reserved, access):
        self.opens.append((hive, path, access))
        values = self.keys.get((path, access))
        if values is None:
            raise FileNotFoundError(path)
        if isinstance(values, OSError):
            raise values
        return tuple(values.items())

    def EnumValue(self, key, index):
        if index == len(key):
            raise OSError("no more values")
        name, value = key[index]
        return name, value, 1

    def CloseKey(self, key):
        pass


class C2RRegistryProbeTests(TestCase):
    def _probe(self, registry, fallback, *, fast):
        locations = [(100, name) for name in ("native", "denied", "empty", "missing")]
        with (
            patch.object(detect.sys, "platform", "win32"),
            patch.object(registry_tools, "winreg", registry),
            patch.object(registry_tools, "_WINREG_KEY_READ", 1),
            patch.object(detect.constants, "C2R_CONFIGURATION_KEYS", locations),
            patch.object(detect, "_read_subscription_values", return_value=({}, None)),
            patch.object(detect, "_key_exists_with_fallback", return_value=False),
            patch.object(detect, "_powershell_read_values", side_effect=fallback) as powershell,
        ):
            results = detect.detect_c2r_installations(skip_absent_powershell=fast)
        return results, [call.args[1] for call in powershell.call_args_list]

    def test_absent_locations_skip_all_four_fallbacks(self):
        registry = _FakeRegistry()

        def fallback(*args):
            return {}

        baseline, baseline_calls = self._probe(registry, fallback, fast=False)
        assert len(registry.opens) == 12
        registry.opens.clear()
        candidate, candidate_calls = self._probe(registry, fallback, fast=True)

        assert baseline == candidate == []
        assert len(baseline_calls) == 4
        assert not candidate_calls
        assert len(registry.opens) == 24

    def test_mixed_results_retain_precedence_and_uncertain_fallbacks(self):
        registry = _FakeRegistry()
        registry.keys = {
            ("native", 1): {"ReleaseIds": "ProductA,ProductB", "VersionToReport": "201"},
            ("native", 0x201): {"VersionToReport": "202", "Platform": "x64"},
            ("native", 0x101): {"VersionToReport": "203", "Platform": "x86"},
            ("denied", 0x201): PermissionError("fixture"),
            ("empty", 1): {},
        }

        def fallback(_, path):
            if path == "denied":
                return {"ProductReleaseIds": "FallbackProduct", "VersionToReport": "101"}
            return {}

        baseline, baseline_calls = self._probe(registry, fallback, fast=False)
        candidate, candidate_calls = self._probe(registry, fallback, fast=True)

        assert candidate == baseline
        assert [(entry.product, entry.version, entry.architecture) for entry in candidate] == [
            ("ProductA", "201", "x64"),
            ("ProductB", "201", "x64"),
            ("FallbackProduct", "101", "unknown"),
        ]
        assert baseline_calls == ["denied", "empty", "missing"]
        assert candidate_calls == ["denied", "empty"]
