"""S5 declarative contract regression for gtm-icp-profiler."""
import unittest

from skills._shared.s5_contract_harness import assert_executable_skill_contract


class TestS5Contract(unittest.TestCase):
    def test_typed_policy_contract_and_network_guard(self) -> None:
        assert_executable_skill_contract("gtm-icp-profiler")


if __name__ == "__main__":
    unittest.main()
