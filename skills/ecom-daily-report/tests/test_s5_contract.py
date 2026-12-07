"""S5 declarative contract regression for ecom-daily-report."""
import unittest

from skills._shared.s5_contract_harness import assert_executable_skill_contract


class TestS5Contract(unittest.TestCase):
    def test_typed_policy_contract_and_network_guard(self) -> None:
        assert_executable_skill_contract("ecom-daily-report")


if __name__ == "__main__":
    unittest.main()
