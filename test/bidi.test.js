import { orderRunsVisually } from '../src/utils/bidi.js';

const measure = (text) => text.length;
const toRuns = (text) => text.split(/(\s+)/).filter(Boolean).map(t => ({ text: t, width: t.length, runProps: {} }));
const visual = (text, rtl) => orderRunsVisually(toRuns(text), rtl, measure).map(run => run.text);

describe('orderRunsVisually', () => {
    test('leaves a left-to-right line untouched', () => {
        const runs = toRuns('Plain English 2026 ');
        expect(orderRunsVisually(runs, false, measure)).toBe(runs);
    });

    test('draws the first word of a right-to-left line last, at the right', () => {
        expect(visual('تقرير النشاط 2026', true)).toEqual(['2026', ' ', 'النشاط', ' ', 'تقرير']);
    });

    test('keeps English words in their own order inside right-to-left text', () => {
        expect(visual('في New York الآن', true)).toEqual(['الآن', ' ', 'New', ' ', 'York', ' ', 'في']);
    });

    test('reverses only the Arabic words inside left-to-right text', () => {
        expect(visual('See تقرير النشاط here', false)).toEqual(['See', ' ', 'النشاط', ' ', 'تقرير', ' ', 'here']);
    });

    test('splits a run where its direction changes', () => {
        const ordered = orderRunsVisually(toRuns('(الطابق 3)'), true, measure);
        expect(ordered.map(run => [run.text, run.rtl])).toEqual([[')', true], ['3', false], [' ', true], ['(الطابق', true]]);
    });

    test('drops trailing whitespace, which hangs past the margin', () => {
        expect(visual('تقرير  ', true)).toEqual(['تقرير']);
    });
});
