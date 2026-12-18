/**
 * Right-to-left text: visual order of a line's runs (Unicode Bidirectional Algorithm)
 *
 * Copyright 2025 gptsci.com
 * Licensed under the MIT License
 */

import bidiFactory from 'bidi-js';

const bidi = bidiFactory();
const RTL_TEXT = /[\u0590-\u08FF\uFB1D-\uFDFF\uFE70-\uFEFC]/;

export function hasRtlText(text) {
    return RTL_TEXT.test(text);
}

/**
 * Runs of a wrapped line in the order they are drawn, left to right. A run is split where its
 * direction changes, and trailing whitespace is dropped. Returns the same array when the line
 * is entirely left-to-right.
 */
export function orderRunsVisually(runs, rtlParagraph, measure) {
    const kept = runs.slice();
    while (kept.length && !kept[kept.length - 1].isTab && !/\S/.test(kept[kept.length - 1].text)) {kept.pop();}
    const lineText = kept.map(run => run.text).join('');
    if (!rtlParagraph && !hasRtlText(lineText)) {return runs;}

    const { levels } = bidi.getEmbeddingLevels(lineText, rtlParagraph ? 'rtl' : 'ltr');
    const ordered = [];
    let offset = 0;
    for (const run of kept) {
        let start = 0;
        while (start < run.text.length) {
            const level = levels[offset + start];
            let end = start + 1;
            while (end < run.text.length && levels[offset + end] === level) {end++;}
            const text = run.text.slice(start, end);
            const whole = text.length === run.text.length;
            ordered.push({ ...run, text, level, rtl: level % 2 === 1, width: whole ? run.width : measure(text, run.runProps) });
            start = end;
        }
        offset += run.text.length;
    }

    const highest = ordered.reduce((max, run) => Math.max(max, run.level), 0);
    for (let level = highest; level > 0; level--) {
        let i = 0;
        while (i < ordered.length) {
            let end = i;
            while (end < ordered.length && ordered[end].level >= level) {end++;}
            if (end > i) {ordered.splice(i, end - i, ...ordered.slice(i, end).reverse());}
            i = end + 1;
        }
    }
    return ordered;
}
