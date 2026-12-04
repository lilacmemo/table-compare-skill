"""Regression tests for mistakes observed in real comparison reports."""
import copy
import tempfile
import unittest
from pathlib import Path
from audit_results import audit


class AuditRegressionTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.root = Path(self.temp.name)
        (self.root / 'proof.txt').write_text('fixture, not product evidence', encoding='utf8')
        result = {'status': 'pass', 'observation': 'Both named checks meet the fixture expectation',
                  'checks': {'initial': True, 'repeat': True}, 'evidence': ['proof.txt']}
        self.data = {'products': ['a', 'b'], 'versions': {'a': '1.0', 'b': '2.0'},
                     'cases': [{'id': '1', 'module': 'sorting', 'baseline': True,
                                'goal': 'sort and repeat', 'targets': ['initial', 'repeat'],
                                'results': {'a': copy.deepcopy(result), 'b': copy.deepcopy(result)}}]}

    def tearDown(self):
        self.temp.cleanup()

    def result(self, side='b'):
        return self.data['cases'][0]['results'][side]

    def check(self):
        return audit(self.data, self.root, final=True)

    def test_valid_common_denominator(self):
        out = self.check()
        self.assertTrue(out['ok'])
        self.assertEqual(out['modules']['sorting']['denominator'], 1)
        self.assertEqual(out['modules']['sorting']['achieved'], {'a': 1, 'b': 1})

    def test_no_throw_does_not_prove_effect(self):
        self.result()['assertion'] = 'noThrow'
        self.assertFalse(self.check()['ok'])

    def test_pass_cannot_hide_unmet_target(self):
        self.result()['checks']['repeat'] = False
        self.assertFalse(self.check()['ok'])

    def test_condition_must_be_verified(self):
        self.result().update(status='conditional', condition='one additional public API call')
        self.assertFalse(self.check()['ok'])
        self.result()['conditionVerified'] = True
        self.assertTrue(self.check()['ok'])

    def test_partial_is_not_complete_achievement(self):
        self.result().update(status='partial', failureReviewComplete=True)
        self.assertFalse(self.check()['ok'])
        self.result()['checks']['repeat'] = False
        out = self.check()
        self.assertTrue(out['ok'])
        self.assertEqual(out['modules']['sorting']['denominator'], 1)
        self.assertEqual(out['modules']['sorting']['achieved'], {'a': 1, 'b': 0})

    def test_failure_requires_review(self):
        self.result().update(status='fail', checks={'initial': False, 'repeat': False})
        self.assertFalse(self.check()['ok'])
        self.result()['failureReviewComplete'] = True
        self.assertTrue(self.check()['ok'])

    def test_missing_capability_not_na(self):
        self.result()['status'] = 'na'
        self.assertFalse(self.check()['ok'])

    def test_unfinished_excluded_from_both_denominators(self):
        self.result()['status'] = 'unverified'
        self.assertFalse(self.check()['ok'])
        out = audit(self.data, self.root)
        self.assertTrue(out['ok'])
        self.assertEqual(out['modules']['sorting']['denominator'], 0)
        self.assertEqual(out['modules']['sorting']['achieved'], {'a': 0, 'b': 0})

    def test_missing_evidence_rejected(self):
        self.result()['evidence'] = ['missing.txt']
        self.assertFalse(self.check()['ok'])

    def test_outside_evidence_rejected(self):
        self.result()['evidence'] = ['../outside.txt']
        self.assertFalse(self.check()['ok'])

    def test_document_claim_requires_source(self):
        self.data['cases'][0]['requiresPublicApi'] = True
        self.assertFalse(self.check()['ok'])
        for result in self.data['cases'][0]['results'].values():
            result['documents'] = ['https://example.invalid/fixture']
        self.assertTrue(self.check()['ok'])

    def test_duplicate_case_rejected(self):
        self.data['cases'].append(copy.deepcopy(self.data['cases'][0]))
        self.assertFalse(self.check()['ok'])


if __name__ == '__main__':
    unittest.main()
