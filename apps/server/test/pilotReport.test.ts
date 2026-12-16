import { match, strictEqual } from 'node:assert/strict';
import { test } from 'node:test';
import { reportCounters } from '../../../scripts/pilot-report.js';

const sample =
    'HTML=2 JS=2 Signature=2 Denied=1 Skipped=0 Failed=0 applied-new=0 applied-reply=0 event-unauthorized=0';

void test('manual retrieval or only one kind of callback never confirms both variants', () => {
    const first = sample.replace('applied-new=0', 'applied-new=1');
    match(reportCounters(sample)!, /nelze potvrdit/);
    match(reportCounters(first + ' sso-13005=1')!, /nelze potvrdit/);
    match(reportCounters(first.replace('applied-reply=0', 'applied-reply=1'))!, /Oba typy/);
});

void test('unexpected diagnostic data is not persisted', () => {
    for (const suffix of [' Bearer private', ' new=1', '\r\nsecret', ' write=2'.repeat(33)]) {
        strictEqual(reportCounters(sample + suffix), null);
    }
});
