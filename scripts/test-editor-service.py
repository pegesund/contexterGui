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
            dict(id=1,op="check",language="nb",texts=["Hei.", "😀 piza piza"]),
            dict(id=2,op="check",language="nn",texts=["Eg likar piza og fotballl."]),
            dict(id=3,op="hello",language="nb",text="")])
        self.assertEqual([r['id'] for r in replies],[1,2,3])
        self.assertTrue(all(r['ok'] for r in replies))
        self.assertEqual(replies[2]['result']['version'],2)
        self.assertEqual(replies[0]['result']['results'][0],[])
        findings=replies[0]['result']['results'][1]
        self.assertEqual([(r['start'],r['length']) for r in findings],[(3,4),(8,4)])
        self.assertIn('pizza',findings[0]['suggestions'])
        nn={r['word']:r for r in replies[1]['result']['results'][0]}
        self.assertNotIn('Eg',nn)
        self.assertNotIn('likar',nn)
        self.assertIn('pizza',nn['piza']['suggestions'])
        self.assertIn('fotball',nn['fotballl']['suggestions'])

    def test_invalid_or_oversized_input_cannot_break_the_following_request(self):
        replies=self.exchange([
            dict(id=1,op="check",language="en",texts=["invalid language"]),
            dict(id=2,op="check",language="nb",texts=["x"*20000,"x"*12769]),
            dict(id=3,op="unknown",language="nb",text=""),
            dict(id=4,op="hello",language="nn",text="")])
        self.assertEqual([r['ok'] for r in replies],[False,False,False,True])

    def test_a_long_text_is_answered_in_steps(self):
        texts=["Jeg liker piza.","Hun har en sykel.","Vi så en fillm.","Han fikk en gavve."]*10
        reply=self.exchange([dict(id=1,op="check",language="nb",texts=texts)])[0]
        done=reply['result']['results']
        self.assertGreater(len(done),0)
        self.assertLess(len(done),len(texts))
        self.assertEqual([r[0]['word'] for r in done[:4]],["piza","sykel","fillm","gavve"][:len(done)])

    def test_rules_that_print_do_not_break_the_answers(self):
        # Rules on the download server printed "DBG46 ..." for this sentence.
        replies=self.exchange([
            dict(id=1,op="grammar",language="nn",texts=["Det regna heile dagen, så vi vart inne."]),
            dict(id=2,op="hello",language="nn")])
        self.assertEqual([(r['id'],r['ok']) for r in replies],[(1,True),(2,True)])

    def test_grammar_of_a_second_language_is_refused(self):
        replies=self.exchange([
            dict(id=1,op="grammar",language="nn",texts=["Eg les."]),
            dict(id=2,op="grammar",language="nb",texts=["Jeg har spise pizza."])])
        self.assertEqual([r['ok'] for r in replies],[True,False])
        reply=self.exchange([dict(id=1,op="grammar",language="nb",texts=["Vi leser.","Jeg har spise pizza."])])[0]
        self.assertEqual([[f['word'] for f in r] for r in reply['result']['results']],[[],["spise"]])

if __name__ == '__main__':
    unittest.main()
