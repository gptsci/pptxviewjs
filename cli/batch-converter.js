#!/usr/bin/env node

/**
 * Batch PPTX → JPG converter.
 *
 * Starts one local server and one browser, then renders every deck with the same code path
 * as cli/pptx-converter.js (renderDeck). Each deck gets a fresh viewer page, so charts,
 * caches and pending callbacks from one deck cannot bleed into the next.
 */

const path = require('path');
const fs = require('fs').promises;
const { glob } = require('glob');
const {
    startLocalServer,
    launchBrowser,
    openViewerPage,
    renderDeck,
    armHardTimeout
} = require('./pptx-converter.js');

class BatchPPTXConverter {
    constructor(options = {}) {
        // renderDeck reads its settings from the PPTX_* environment variables;
        // explicit options override whatever the environment provides.
        const setEnv = (name, value) => {
            if (value !== undefined && value !== null && value !== '') {
                process.env[name] = String(value);
            }
        };
        setEnv('PPTX_QUALITY', options.quality);
        setEnv('PPTX_WIDTH', options.width);
        setEnv('PPTX_HEIGHT', options.height);
        setEnv('PPTX_SCALE', options.scale);
        if (options.headless === false) {
            process.env.PPTX_HEADLESS = 'false';
        }
        if (Number.isInteger(options.slideNumber)) {
            process.env.PPTX_SLIDE_NUMBER = String(options.slideNumber);
        }

        this.verbose = options.verbose || false;
        this.server = null;
        this.browser = null;
        this.port = null;
    }

    log(message, type = 'info') {
        const prefix = type === 'error' ? '[ERROR]' : type === 'warn' ? '[WARN]' : '[INFO]';
        if (this.verbose || type === 'error') {
            console.log(`${new Date().toISOString()} ${prefix} ${message}`);
        }
    }

    async initialize() {
        const { server, port } = await startLocalServer();
        this.server = server;
        this.port = port;
        this.browser = await launchBrowser();
    }

    async convertFile(pptxPath, outputPath) {
        const startTime = Date.now();
        await fs.access(pptxPath).catch(() => {
            throw new Error(`PPTX file not found: ${pptxPath}`);
        });

        const page = await openViewerPage(this.browser, this.port);
        try {
            const savedFiles = await renderDeck(page, pptxPath, outputPath);
            this.log(`Converted ${path.basename(pptxPath)} in ${Date.now() - startTime}ms: ${savedFiles.length} files`);
            return savedFiles;
        } finally {
            await page.close().catch(() => {});
        }
    }

    async convertBatch(inputPaths, outputDir) {
        const results = { total: inputPaths.length, successful: 0, failed: 0, files: [], errors: [] };
        const batchStartTime = Date.now();

        for (const inputPath of inputPaths) {
            try {
                const basename = path.basename(inputPath, path.extname(inputPath));
                const savedFiles = await this.convertFile(inputPath, path.join(outputDir, `${basename}.jpg`));
                results.successful++;
                results.files.push(...savedFiles);
            } catch (error) {
                results.failed++;
                results.errors.push({ file: inputPath, error: error.message });
                this.log(`Failed to convert ${inputPath}: ${error.message}`, 'error');
            }
        }

        this.log(`Batch conversion completed in ${Date.now() - batchStartTime}ms`);
        return results;
    }

    async cleanup() {
        if (this.browser) {
            await this.browser.close().catch(() => {});
            this.browser = null;
        }
        if (this.server) {
            this.server.close();
            this.server = null;
        }
    }
}

async function main() {
    const args = process.argv.slice(2);
    if (args.length < 1 || args.length > 2) {
        console.error('Usage: batch-converter <input.pptx|directory> [output.jpg|output_directory]');
        return 1;
    }

    const inputPath = args[0];
    let outputPath = args[1];
    const converter = new BatchPPTXConverter({ verbose: process.env.PPTX_VERBOSE === 'true' });

    try {
        const inputStats = await fs.stat(inputPath);

        if (inputStats.isFile()) {
            if (!outputPath) {
                outputPath = path.join(path.dirname(inputPath), `${path.basename(inputPath, path.extname(inputPath))}.jpg`);
            }
            await converter.initialize();
            await converter.convertFile(inputPath, outputPath);
            return 0;
        }

        if (!inputStats.isDirectory()) {
            console.error(`Input path is neither a file nor directory: ${inputPath}`);
            return 1;
        }

        const pptxFiles = (await glob(path.join(inputPath, '**/*.pptx'), { nocase: true })).sort();
        if (pptxFiles.length === 0) {
            console.error(`No PPTX files found in directory: ${inputPath}`);
            return 1;
        }

        await converter.initialize();
        const results = await converter.convertBatch(pptxFiles, outputPath || inputPath);

        console.log('\n=== BATCH CONVERSION SUMMARY ===');
        console.log(`Total files: ${results.total}`);
        console.log(`Successful: ${results.successful}`);
        console.log(`Failed: ${results.failed}`);
        console.log(`Output files: ${results.files.length}`);
        if (results.errors.length > 0) {
            console.log('\nErrors:');
            results.errors.forEach(({ file, error }) => console.log(`  ${path.basename(file)}: ${error}`));
        }
        return results.failed > 0 ? 2 : 0;
    } catch (error) {
        console.error('Fatal error:', error.message);
        return 1;
    } finally {
        await converter.cleanup();
    }
}

if (require.main === module) {
    armHardTimeout();
    main().then(code => process.exit(code)).catch(error => {
        console.error('Unhandled error:', error);
        process.exit(1);
    });
}

module.exports = BatchPPTXConverter;
