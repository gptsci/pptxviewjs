/**
 * Sanity checks for the visual regression metric (tools/visual-regression.js) on synthetic
 * slides. The full render-and-compare run is `npm run test:visual` (needs Chrome, not part of
 * `npm test`).
 *
 * The pixel loops run in a plain Node child process: inside Jest's sandbox they are ~50x slower.
 */

const path = require('path');
const { execFileSync } = require('child_process');

const TOOL = path.join(__dirname, '..', 'tools', 'visual-regression.js');

// Runs in the child process. Builds synthetic slides and returns the metric for each case.
const childScript = `
const { compareImages } = require(${JSON.stringify(TOOL)});
const W = 960, H = 540;
function makeSlide({ textSize = 24, dx = 0, dy = 0, withText = true, w = W } = {}) {
    const data = new Float32Array(w * H * 3).fill(1);
    const fill = (x0, y0, x1, y1, v) => {
        for (let y = Math.max(0, Math.round(y0)); y < Math.min(H, Math.round(y1)); y++)
            for (let x = Math.max(0, Math.round(x0)); x < Math.min(w, Math.round(x1)); x++)
                data.fill(v, (y * w + x) * 3, (y * w + x) * 3 + 3);
    };
    fill(600, 300, 900, 500, 0.4); // a shape that never moves
    if (withText) {
        const stroke = Math.max(1, textSize / 8);
        for (let line = 0; line < 4; line++) {
            const y = 60 + dy + line * textSize * 1.6;
            for (let c = 0; c < 400 / (textSize * 0.6); c++) {
                const x = 40 + dx + c * textSize * 0.6;
                const t = y + (c % 3) * textSize * 0.4;
                fill(x, y, x + stroke, y + textSize, 0.1);
                fill(x, t, x + textSize * 0.4, t + stroke, 0.1);
            }
        }
    }
    return { w, h: H, data };
}
const ref = makeSlide();
const out = {
    identical: compareImages(makeSlide(), ref),
    shifted: compareImages(makeSlide({ dx: 5, dy: 3 }), ref),
    tiny: compareImages(makeSlide({ textSize: 12 }), ref),
    missing: compareImages(makeSlide({ withText: false }), ref),
    narrow: compareImages(makeSlide({ w: W / 2 }), ref)
};
process.stdout.write(JSON.stringify(out));
`;

describe('visual regression metric', () => {
    let r;
    beforeAll(() => {
        r = JSON.parse(execFileSync(process.execPath, ['-e', childScript], { encoding: 'utf8' }));
    }, 60000);

    test('identical images score 0', () => {
        expect(r.identical.score).toBe(0);
        expect(r.identical.layout).toBe(0);
        expect(r.identical.ink).toBe(0);
    });

    test('correctly sized text a few pixels off scores better than text at half size', () => {
        expect(r.shifted.score).toBeLessThan(r.tiny.score);
        expect(r.shifted.ink).toBeLessThan(r.tiny.ink);
    });

    test('missing text scores worse than wrongly sized text', () => {
        expect(r.missing.score).toBeGreaterThan(r.tiny.score);
    });

    test('render is stretched to the reference size and aspect mismatch is reported', () => {
        expect(r.narrow.aspect).toBeGreaterThan(0.5);
        expect(Number.isFinite(r.narrow.score)).toBe(true);
    });
});
