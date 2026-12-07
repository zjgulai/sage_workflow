"""S5 declarative contract regression for da-voc-sentiment-analyzer."""
import unittest

from skills._shared.s5_contract_harness import assert_executable_skill_contract


class TestS5Contract(unittest.TestCase):
    def test_typed_policy_contract_and_network_guard(self) -> None:
        assert_executable_skill_contract("da-voc-sentiment-analyzer")


if __name__ == "__main__":
    unittest.main()
