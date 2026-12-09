#!/usr/bin/env python3
"""Local integration checks against a built Spell editor helper and installed language assets."""
import json
import subprocess
import sys
import unittest

HELPER = sys.argv.pop(1) if len(sys.argv) > 1 else "target/debug/spell"

class EditorServiceTests(unittest.TestCase):
    def exchange(self, requests):
        result = subprocess.run([HELPER, "--editor-service"],
            input="".join(json.dumps(x, ensure_ascii=False)+"\n" for x in requests),
            text=True, capture_output=True, timeout=30)
        self.assertEqual(result.returncode, 0, result.stderr[-1000:])
        return [json.loads(line) for line in result.stdout.splitlines()]

    def test_language_switch_preserves_request_identity_and_exact_unicode_occurrences(self):
        replies=self.exchange([
            dict(id=1,op="check",language="nb",text="😀 piza piza"),
            dict(id=2,op="check",language="nn",text="Eg likar piza og fotballl."),
            dict(id=3,op="hello",language="nb",text="")])
        self.assertEqual([r['id'] for r in replies],[1,2,3])
        self.assertTrue(all(r['ok'] for r in replies))
        findings=replies[0]['result']['findings']
        self.assertEqual([(r['start'],r['length']) for r in findings],[(3,4),(8,4)])
        self.assertIn('pizza',findings[0]['suggestions'])
        nn={r['word']:r for r in replies[1]['result']['findings']}
        self.assertNotIn('Eg',nn)
        self.assertNotIn('likar',nn)
        self.assertIn('pizza',nn['piza']['suggestions'])
        self.assertIn('fotball',nn['fotballl']['suggestions'])

    def test_invalid_or_oversized_input_cannot_break_the_following_request(self):
        replies=self.exchange([
            dict(id=1,op="check",language="en",text="invalid language"),
            dict(id=2,op="check",language="nb",text="x"*32769),
            dict(id=3,op="unknown",language="nb",text=""),
            dict(id=4,op="hello",language="nn",text="")])
        self.assertEqual([r['ok'] for r in replies],[False,False,False,True])

if __name__ == '__main__':
    unittest.main()
