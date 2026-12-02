#!/usr/bin/env node

const puppeteer = require('puppeteer');
const path = require('path');
const fs = require('fs').promises;
const express = require('express');

// Logging utilities
function logDebug(message) {
    console.log(`[${new Date().toLocaleTimeString()}] [DEBUG] ${message}`);
}

function logError(message) {
    console.error(`[${new Date().toLocaleTimeString()}] [ERROR] ${message}`);
}

function logInfo(message) {
    console.log(`[${new Date().toLocaleTimeString()}] [INFO] ${message}`);
}

async function startLocalServer() {
    const app = express();
    const projectRoot = path.join(__dirname, '..');
    app.use(express.static(projectRoot));
    // Serve Office fonts for accurate font metrics (Calibri etc.)
    const officeFontDir = '/Applications/Microsoft PowerPoint.app/Contents/Resources/DFonts';
    try {
        await fs.access(officeFontDir);
        app.use('/office-fonts', express.static(officeFontDir));
        logInfo('Office fonts route enabled');
    } catch {
        logInfo('Office fonts not found, skipping font route');
    }
    const server = app.listen(0);
    const port = server.address().port;
    logInfo(`Started local server on port ${port}`);
    return { server, port };
}

async function launchBrowser() {
    return puppeteer.launch({
        headless: process.env.PPTX_HEADLESS === 'false' ? false : 'new',
        protocolTimeout: 600000,
        args: ['--no-sandbox', '--disable-setuid-sandbox']
    });
}

/**
 * Open a fresh viewer page (index.html) and wait until the renderer is ready.
 * Each deck gets its own page so no state can leak from one deck into the next.
 */
async function openViewerPage(browser, port) {
    const page = await browser.newPage();
    
    // Listen to console messages from the browser
    page.on('console', (msg) => {
        const type = msg.type();
        const text = msg.text();
        if (type === 'error') {
            logError(`Browser: ${text}`);
        } else if (type === 'log') {
            logDebug(`Browser: ${text}`);
        } else if (type === 'warn') {
            logDebug(`Browser Warning: ${text}`);
        }
    });
    
    // Listen to page errors
    page.on('pageerror', (error) => {
        logError(`Page Error: ${error.message}`);
        logError(`Error stack: ${error.stack}`);
    });
    
    // Add response listener to track script loading
    page.on('response', async (response) => {
        const url = response.url();
        if (url.includes('.js') && !url.includes('cdnjs') && !url.includes('jsdelivr')) {
            const status = response.status();
            if (status >= 400) {
                logError(`Script loading error: ${url} - Status: ${status}`);
            } else {
                logDebug(`Script loaded: ${url.split('/').pop()}`);
            }
        }
    });

    // Load the main page
    await page.goto(`http://localhost:${port}/index.html`, { 
        waitUntil: 'networkidle0',
        timeout: 60000
    });

    // Set up global fallbacks immediately
    await page.evaluate(() => {
        // Add global Logger fallback before scripts finish loading
        if (typeof window.Logger === 'undefined' && typeof Logger === 'undefined') {
            window.Logger = class Logger {
                constructor(name = '') {
                    this.name = name;
                }
                log(level, category, message) {
                    console.log(`[${level}] ${category}: ${message}`);
                }
                info(message) { console.log(`[${this.name} INFO] ${message}`); }
                debug(message) { console.log(`[${this.name} DEBUG] ${message}`); }
                warn(message) { console.warn(`[${this.name} WARN] ${message}`); }
                error(message) { console.error(`[${this.name} ERROR] ${message}`); }
                logError(category, error) { 
                    console.error(`[${this.name} ERROR] ${category}:`, error); 
                }
            };
            globalThis.Logger = window.Logger;
            console.log('Fallback Logger created');
        }
    });
    
    // Inject Calibri font via @font-face so text metrics match PowerPoint
    try {
        await page.addStyleTag({ content: `
            @font-face { font-family: 'Calibri'; font-weight: 400; font-style: normal;  src: url('/office-fonts/Calibri.ttf') format('truetype'); }
            @font-face { font-family: 'Calibri'; font-weight: 700; font-style: normal;  src: url('/office-fonts/Calibrib.ttf') format('truetype'); }
            @font-face { font-family: 'Calibri'; font-weight: 400; font-style: italic;  src: url('/office-fonts/Calibrii.ttf') format('truetype'); }
            @font-face { font-family: 'Calibri'; font-weight: 700; font-style: italic;  src: url('/office-fonts/Calibriz.ttf') format('truetype'); }
            @font-face { font-family: 'Calibri Light'; font-weight: 300; font-style: normal; src: url('/office-fonts/calibril.ttf') format('truetype'); }
        ` });
        await page.evaluate(async () => {
            await document.fonts.load('16px Calibri');
            await document.fonts.load('bold 16px Calibri');
        });
        logInfo('Calibri fonts loaded successfully');
    } catch (fontErr) {
        logInfo(`Calibri font loading skipped: ${fontErr.message}`);
    }

    // Wait for scripts to initialize and check for PPTXProcessor availability
    await page.waitForFunction(
        () => typeof PPTXProcessor !== 'undefined' && typeof processFile === 'function',
        { timeout: 15000 }
    ).catch(() => {});
    
    // Check if all required classes are available
    const availabilityCheck = await page.evaluate(() => {
        return {
            PPTXProcessor: typeof PPTXProcessor,
            processFile: typeof processFile,
            logger: typeof logger,
            scripts: Array.from(document.querySelectorAll('script[src]')).map(s => s.src),
            errors: window.scriptErrors || []
        };
    });
    
    logDebug(`Script availability: ${JSON.stringify(availabilityCheck)}`);
    
    if (availabilityCheck.PPTXProcessor === 'undefined') {
        logError('PPTXProcessor class not available - checking script loading...');
        
        // Force script execution check
        await page.evaluate(() => {
            window.scriptErrors = window.scriptErrors || [];
            // Check window properties
            window.debugInfo = {
                windowKeys: Object.keys(window).filter(k => k.includes('PPT') || k.includes('Logger') || k.includes('logger')),
                scripts: Array.from(document.querySelectorAll('script')).map(s => ({
                    src: s.src,
                    loaded: !s.hasAttribute('data-error')
                }))
            };
        });
        
        const debugInfo = await page.evaluate(() => window.debugInfo);
        logDebug(`Debug info: ${JSON.stringify(debugInfo)}`);
        
        await new Promise(resolve => setTimeout(resolve, 1000));
        
        const secondCheck = await page.evaluate(() => {
            return {
                PPTXProcessor: typeof PPTXProcessor,
                processFile: typeof processFile,
                logger: typeof logger
            };
        });
        logDebug(`Second availability check: ${JSON.stringify(secondCheck)}`);
    }

    return page;
}

/**
 * Render one PPTX on a ready viewer page. Returns the list of JPG files written.
 * Multi-slide decks are saved as <basename>_p<N>.jpg, N being the 1-based slide
 * number zero-padded to the width of the slide count (p01..p21, p1..p6).
 */
async function renderDeck(page, pptxPath, outputPath) {
    const absolutePptxPath = path.resolve(pptxPath);
    const absoluteOutputPath = path.resolve(outputPath);
    const outputDir = path.dirname(absoluteOutputPath);
    const outputBasename = path.basename(absoluteOutputPath, '.jpg');

    await fs.mkdir(outputDir, { recursive: true });

    // Determine if single-slide mode is requested and, if so, stub thumbnail generation to avoid extra work/logs
    const slideRequestRaw = process.env.PPTX_SLIDE_NUMBER;
    let requestedSlide = null;
    if (slideRequestRaw && slideRequestRaw.trim() !== '') {
        requestedSlide = parseInt(slideRequestRaw, 10);
        if (Number.isNaN(requestedSlide) || requestedSlide < 1) {
            throw new Error(`Invalid slide number requested: ${slideRequestRaw}`);
        }

        await page.evaluate(() => {
            const noopAsync = async () => null;
            const noop = () => {};

            if (!window.__singleSlideThumbnailStubbed) {
                window.__singleSlideThumbnailStubbed = true;

                if (typeof window.generateOptimizedThumbnails === 'function') {
                    window.__original_generateOptimizedThumbnails = window.generateOptimizedThumbnails;
                    window.generateOptimizedThumbnails = async () => {
                        console.log('[SingleSlideMode] Skipping thumbnail generation');
                        return [];
                    };
                }

                if (typeof window.createThumbnailFromMainCanvas === 'function') {
                    window.__original_createThumbnailFromMainCanvas = window.createThumbnailFromMainCanvas;
                    window.createThumbnailFromMainCanvas = noopAsync;
                }

                if (typeof window.createThumbnailUsingMainCanvas === 'function') {
                    window.__original_createThumbnailUsingMainCanvas = window.createThumbnailUsingMainCanvas;
                    window.createThumbnailUsingMainCanvas = noopAsync;
                }

                if (typeof window.createThumbnailByRendering === 'function') {
                    window.__original_createThumbnailByRendering = window.createThumbnailByRendering;
                    window.createThumbnailByRendering = noopAsync;
                }

                if (typeof window.cloneThumbnailFromCache === 'function') {
                    window.__original_cloneThumbnailFromCache = window.cloneThumbnailFromCache;
                    window.cloneThumbnailFromCache = noopAsync;
                }

                if (typeof window.setupThumbnailInteraction === 'function') {
                    window.__original_setupThumbnailInteraction = window.setupThumbnailInteraction;
                    window.setupThumbnailInteraction = noop;
                }

                if (typeof document !== 'undefined') {
                    const thumbBar = document.getElementById('thumbnailBar');
                    if (thumbBar) {
                        thumbBar.innerHTML = '';
                    }
                }
            }
        });
    }

    // Read and process the PPTX file
    const pptxBuffer = await fs.readFile(absolutePptxPath);
    
    // Process the file and get presentation info
    const presentationInfo = await page.evaluate(async (buffer, filename) => {
        try {
            console.log('Starting PPTX processing...');
            console.log('processFile available:', typeof processFile);
            console.log('PPTXProcessor available:', typeof PPTXProcessor);
            
            const uint8Array = new Uint8Array(buffer);
            const blob = new Blob([uint8Array], { 
                type: 'application/vnd.openxmlformats-officedocument.presentationml.presentation' 
            });
            const file = new File([blob], filename, { 
                type: 'application/vnd.openxmlformats-officedocument.presentationml.presentation' 
            });
            
            console.log('File created:', file.name, file.size);
            
            // Add global fallbacks for missing classes and functions
            if (typeof window.Logger === 'undefined') {
                window.Logger = class Logger {
                    constructor(name = '') {
                        this.name = name;
                    }
                    log(level, category, message) {
                        console.log(`[${level}] ${category}: ${message}`);
                    }
                    info(message) { console.log(`[${this.name} INFO] ${message}`); }
                    debug(message) { console.log(`[${this.name} DEBUG] ${message}`); }
                    warn(message) { console.warn(`[${this.name} WARN] ${message}`); }
                    error(message) { console.error(`[${this.name} ERROR] ${message}`); }
                    logError(category, error) { 
                        console.error(`[${this.name} ERROR] ${category}:`, error); 
                    }
                };
            }
            
            // Make Logger available globally
            if (typeof Logger === 'undefined') {
                window.Logger = window.Logger;
                globalThis.Logger = window.Logger;
            }
            
            // Add fallback functions for processFile dependencies
            if (typeof showError === 'undefined') {
                window.showError = function(msg) { 
                    console.error('showError called with:', msg);
                    // Store the error for debugging
                    window.lastError = msg;
                    if (typeof msg === 'object' && msg !== null) {
                        console.error('Error object details:', {
                            message: msg.message,
                            stack: msg.stack,
                            name: msg.name
                        });
                    }
                };
            }
            if (typeof showSuccess === 'undefined') {
                window.showSuccess = function(msg) { console.log('Success:', msg); };
            }
            if (typeof clearLog === 'undefined') {
                window.clearLog = function() { console.log('clearLog called'); };
            }
            if (typeof resetProgress === 'undefined') {
                window.resetProgress = function() { console.log('resetProgress called'); };
            }
            if (typeof updateStep === 'undefined') {
                window.updateStep = function(step, status, msg) { console.log(`updateStep: ${step} -> ${status}: ${msg}`); };
            }
            if (typeof clearAllCaches === 'undefined') {
                window.clearAllCaches = function() { console.log('clearAllCaches called'); };
            }
            
            if (typeof processFile === 'function') {
                console.log('Calling processFile...');
                
                // Check processor status before
                console.log('Before processFile - currentProcessor:', typeof window.currentProcessor);
                
                try {
                    await processFile(file);
                    console.log('processFile completed successfully');
                    
                    // Check processor status after
                    console.log('After processFile - currentProcessor:', typeof window.currentProcessor);
                    console.log('After processFile - processor details:', window.currentProcessor ? {
                        slideCount: window.currentProcessor.getSlidesCount ? window.currentProcessor.getSlidesCount() : 'no getSlidesCount',
                        presentation: typeof window.currentProcessor.presentation
                    } : 'no processor');
                    
                    // Check if there was an error captured by showError
                    if (window.lastError) {
                        console.error('Last error captured:', window.lastError);
                    }
                    
                } catch (processError) {
                    console.error('Error in processFile:', processError.message);
                    console.error('processFile stack:', processError.stack);
                    return { error: 'processFile failed: ' + processError.message };
                }
                
                if (window.currentProcessor) {
                    console.log('Current processor available:', typeof window.currentProcessor);
                    console.log('Processor methods available:', {
                        getSlidesCount: typeof window.currentProcessor.getSlidesCount,
                        getSlideDimensions: typeof window.currentProcessor.getSlideDimensions,
                        presentation: typeof window.currentProcessor.presentation
                    });
                    
                    const count = window.currentProcessor.getSlidesCount ? 
                        window.currentProcessor.getSlidesCount() : 0;
                    console.log('Slide count:', count);
                    
                    // Get slide dimensions
                    let slideWidth = 9144000;  // Default width in EMU
                    let slideHeight = 6858000; // Default height in EMU
                    
                    if (window.currentProcessor.getSlideDimensions) {
                        const dimensions = window.currentProcessor.getSlideDimensions();
                        slideWidth = dimensions.cx || slideWidth;
                        slideHeight = dimensions.cy || slideHeight;
                    } else if (window.currentProcessor.presentation?.slideSize) {
                        slideWidth = window.currentProcessor.presentation.slideSize.cx || slideWidth;
                        slideHeight = window.currentProcessor.presentation.slideSize.cy || slideHeight;
                    }
                    
                    return {
                        slideCount: count,
                        slideWidth: slideWidth,
                        slideHeight: slideHeight,
                        aspectRatio: slideWidth / slideHeight
                    };
                } else {
                    console.error('window.currentProcessor is not available after processFile');
                }
            } else {
                console.error('processFile function is not available');
            }
            return null;
        } catch (error) {
            console.error('Error processing PPTX:', error);
            console.error('Error stack:', error.stack);
            return { error: error.message, stack: error.stack };
        }
    }, [...pptxBuffer], path.basename(absolutePptxPath));

    if (!presentationInfo || presentationInfo.slideCount === 0) {
        throw new Error('No slides found or failed to process PPTX');
    }

    logInfo(`Found ${presentationInfo.slideCount} slides (aspect ratio: ${presentationInfo.aspectRatio.toFixed(3)})`);

    if (requestedSlide !== null && requestedSlide > presentationInfo.slideCount) {
        throw new Error(`Requested slide ${requestedSlide} exceeds slide count (${presentationInfo.slideCount})`);
    }

    const slidesToRender = requestedSlide !== null
        ? [requestedSlide - 1]
        : Array.from({ length: presentationInfo.slideCount }, (_, idx) => idx);

    if (requestedSlide !== null) {
        logInfo(`Limiting export to slide ${requestedSlide}`);
    }

    // Calculate target dimensions so exported JPG matches pdf-to-jpg bounding behaviour
    // Convert slide dimensions from EMU to pixels at 96 DPI
    const slideWidthPx = (presentationInfo.slideWidth / 914400) * 96;
    const slideHeightPx = (presentationInfo.slideHeight / 914400) * 96;

    const baseWidthBound = process.env.PPTX_WIDTH ? parseInt(process.env.PPTX_WIDTH, 10) : 1920;
    const baseHeightBound = process.env.PPTX_HEIGHT ? parseInt(process.env.PPTX_HEIGHT, 10) : 1080;
    const scaleMultiplierRaw = process.env.PPTX_SCALE ? parseFloat(process.env.PPTX_SCALE) : 1;
    const scaleMultiplier = Number.isFinite(scaleMultiplierRaw) && scaleMultiplierRaw > 0 ? scaleMultiplierRaw : 1;

    const maxWidth = Number.isFinite(baseWidthBound) && baseWidthBound > 0
        ? Math.round(baseWidthBound * scaleMultiplier)
        : null;
    const maxHeight = Number.isFinite(baseHeightBound) && baseHeightBound > 0
        ? Math.round(baseHeightBound * scaleMultiplier)
        : null;

    const naturalWidth = Math.max(1, slideWidthPx);
    const naturalHeight = Math.max(1, slideHeightPx);

    const widthScale = maxWidth ? (maxWidth / naturalWidth) : null;
    const heightScale = maxHeight ? (maxHeight / naturalHeight) : null;

    let scaleFactor;
    if (widthScale && heightScale) {
        scaleFactor = Math.min(widthScale, heightScale);
    } else if (widthScale) {
        scaleFactor = widthScale;
    } else if (heightScale) {
        scaleFactor = heightScale;
    } else {
        scaleFactor = scaleMultiplier;
    }

    if (!Number.isFinite(scaleFactor) || scaleFactor <= 0) {
        scaleFactor = 1;
    }

    const targetWidth = Math.max(1, Math.round(naturalWidth * scaleFactor));
    const targetHeight = Math.max(1, Math.round(naturalHeight * scaleFactor));

    logInfo(`Target output dimensions: ${targetWidth}x${targetHeight} (natural slide: ${Math.round(slideWidthPx)}x${Math.round(slideHeightPx)})`);

    // Prepare a clean canvas-only environment and set exact dimensions
    await page.evaluate((w, h) => {
        
        // Force plain white background to avoid gradient bleed
        document.documentElement.style.background = '#ffffff';
        document.body.style.background = '#ffffff';
        document.body.style.margin = '0';

        // Hide any fixed overlays or debug UI that might overlap
        const slideInfo = document.getElementById('slideInfo');
        if (slideInfo) slideInfo.style.display = 'none';
        document.querySelectorAll('.shape-highlight-overlay').forEach(el => el.remove());

        const canvas = document.getElementById('slideCanvas');
        const container = document.getElementById('slideCanvasContainer');
        if (canvas) {
            canvas.style.maxWidth = 'none';
            canvas.style.border = '0';
            canvas.style.transform = 'none';
            
            // Use high-DPI canvas setup like in index.html
            const devicePixelRatio = window.devicePixelRatio || 1;
            canvas.width = w * devicePixelRatio;
            canvas.height = h * devicePixelRatio;
            canvas.style.width = w + 'px';
            canvas.style.height = h + 'px';
            
            // Scale the drawing context to match device pixel ratio  
            const ctx = canvas.getContext('2d');
            ctx.scale(devicePixelRatio, devicePixelRatio);
            ctx.setTransform(devicePixelRatio, 0, 0, devicePixelRatio, 0, 0);
            ctx.clearRect(0, 0, w, h);
            ctx.fillStyle = '#ffffff';
            ctx.fillRect(0, 0, w, h);
            
        }
        if (container) {
            container.style.width = w + 'px';
            container.style.height = h + 'px';
            container.style.maxWidth = 'none';
            container.style.overflow = 'hidden';
            container.style.border = '0';
            container.style.background = '#ffffff';
        }
        if (typeof window.currentZoom !== 'undefined') {
            window.currentZoom = 1.0;
        }
        // Hide everything except the canvas container to be extra safe
        Array.from(document.body.children).forEach(el => {
            if (el.id !== 'slideCanvasContainer') {
                el.style.display = 'none';
            }
        });
    }, targetWidth, targetHeight);

    // Get device pixel ratio from browser to match index.html behavior
    const browserDevicePixelRatio = await page.evaluate(() => window.devicePixelRatio || 1);

    // Set viewport to accommodate the canvas with native device scaling
    await page.setViewport({
        width: Math.max(targetWidth, 1920),
        height: Math.max(targetHeight, 1080),
        deviceScaleFactor: browserDevicePixelRatio
    });

    // Process each slide
    const multiSlideNaming = requestedSlide === null && presentationInfo.slideCount > 1;

    // Suppress fire-and-forget chart auto-render callbacks to prevent
    // stale chart data from previous slides bleeding into subsequent slides
    await page.evaluate(() => { window._suppressChartAutoRender = true; });

    // Wait for all async chart data parsing to complete before rendering
    await page.evaluate(async () => {
        const proc = window.currentProcessor;
        if (!proc || !proc.processor || !proc.processor.slides) return;

        // Recursively collect all shapes (including nested group shapes)
        function collectShapes(shapes, out) {
            if (!shapes) return;
            for (const s of shapes) {
                if (!s) continue;
                out.push(s);
                // Group shapes contain nested shape trees
                if (s.commonSlideData && s.commonSlideData.shapeTree) {
                    collectShapes(s.commonSlideData.shapeTree, out);
                }
                if (s.shapeTree) collectShapes(s.shapeTree, out);
                if (s.shapes) collectShapes(s.shapes, out);
            }
        }

        const allShapes = [];
        for (const slide of proc.processor.slides) {
            if (!slide) continue;
            const tree = slide.commonSlideData ? slide.commonSlideData.shapeTree : [];
            collectShapes(tree, allShapes);
        }

        const maxWait = 10000;
        const start = Date.now();
        let pending = true;
        while (pending && (Date.now() - start) < maxWait) {
            pending = false;
            for (const shape of allShapes) {
                if (shape.asyncChartProcessing) { pending = true; break; }
            }
            if (pending) await new Promise(r => setTimeout(r, 100));
        }
        if (pending) {
            console.warn('[CONVERTER] Timed out waiting for async chart processing');
        }
    });

    // Debug: print slide text content to verify ordering
    const slideDebug = await page.evaluate(() => {
        const proc = window.currentProcessor;
        if (!proc) return 'no currentProcessor';
        if (!proc.processor) return 'no proc.processor; keys=' + Object.keys(proc).join(',');
        const slides = proc.processor.slides;
        if (!slides) return 'no slides; proc.processor keys=' + Object.keys(proc.processor).join(',');
        if (slides.length === 0) return 'slides array is empty';
        function getTexts(tree) {
            const texts = [];
            for (const s of tree || []) {
                if (s && s.textBody) {
                    for (const p of (s.textBody.paragraphs || [])) {
                        for (const r of (p.runs || [])) { if (r.text) texts.push(r.text); }
                    }
                }
                if (s && s.shapeTree) {
                    texts.push(...getTexts(s.shapeTree));
                }
            }
            return texts;
        }
        return slides.slice(0, 6).map((s, i) => {
            if (!s) return `[${i}] null`;
            const tree = s.commonSlideData ? s.commonSlideData.shapeTree : (s.shapeTree || []);
            const texts = getTexts(tree);
            return `[${i}] ${texts.slice(0,3).join(' | ')} (partUri=${s.partUri})`;
        }).join('\n');
    });
    logInfo('Slide content debug:\n' + slideDebug);

    // Disable the resize-triggered autoFitSlide so that setViewport's resize event
    // (which fires a 300ms debounced autoFitSlide() → applyZoom() → renderSlide(0))
    // does not race with our per-slide renders and corrupt the canvas dimensions.
    await page.evaluate(() => {
        if (typeof window.resizeTimeout !== 'undefined') {
            clearTimeout(window.resizeTimeout);
        }
        // Replace autoFitSlide with a no-op so any pending resize callback is harmless
        if (typeof window.autoFitSlide === 'function') {
            window.autoFitSlide = async () => {};
        }
        // Also stub applyZoom as a safety net
        if (typeof window.applyZoom === 'function') {
            window.applyZoom = async () => {};
        }
    });

    const savedFiles = [];
    const slideNumberWidth = String(presentationInfo.slideCount).length;
    for (let renderIdx = 0; renderIdx < slidesToRender.length; renderIdx++) {
        const slideIndex = slidesToRender[renderIdx];
        const humanSlide = slideIndex;
        logInfo(`Rendering slide ${humanSlide + 1} (${renderIdx + 1}/${slidesToRender.length})...`);

        // Render the slide — renderSlide properly awaits chart rendering via Path B
        await page.evaluate(async (slideIndexToRender, w, h) => {
            if (window.currentProcessor && typeof window.currentProcessor.renderSlide === 'function') {
                const canvas = document.getElementById('slideCanvas');
                if (canvas) {
                    const ctx = canvas.getContext('2d');
                    const devicePixelRatio = window.devicePixelRatio || 1;

                    // Force canvas back to target export dimensions in case applyZoom() shrank it
                    // Also resize the wrapper/container so getBoundingClientRect() returns correct size
                    const wrapper = document.getElementById('canvasWrapper');
                    const container = document.getElementById('slideCanvasContainer');
                    canvas.width = w * devicePixelRatio;
                    canvas.height = h * devicePixelRatio;
                    canvas.style.width = w + 'px';
                    canvas.style.height = h + 'px';
                    if (wrapper) { wrapper.style.width = w + 'px'; wrapper.style.height = h + 'px'; }
                    if (container) { container.style.width = w + 'px'; container.style.height = h + 'px'; container.style.maxWidth = 'none'; }

                    // Reset canvas with proper scaling
                    ctx.setTransform(devicePixelRatio, 0, 0, devicePixelRatio, 0, 0);
                    ctx.clearRect(0, 0, w, h);
                    ctx.fillStyle = '#ffffff';
                    ctx.fillRect(0, 0, w, h);

                    await window.currentProcessor.renderSlide(canvas, slideIndexToRender);
                }
            }
        }, slideIndex, targetWidth, targetHeight);

        // Brief wait for font rendering and any remaining async operations
        await new Promise(resolve => setTimeout(resolve, 150));

        // Take screenshot
        // Build an export-only canvas that contains only the rendered slide
        await page.evaluate((w, h) => {
            const src = document.getElementById('slideCanvas');
            let exportCanvas = document.getElementById('exportCanvas');
            if (!exportCanvas) {
                exportCanvas = document.createElement('canvas');
                exportCanvas.id = 'exportCanvas';
                exportCanvas.style.position = 'fixed';
                exportCanvas.style.left = '0px';
                exportCanvas.style.top = '0px';
                exportCanvas.style.zIndex = '999999';
                // Use setProperty with !important to override any stylesheet rules
                // (index.html has `canvas { border: 1px solid #dee2e6; }` which adds 1px)
                exportCanvas.style.setProperty('border', 'none', 'important');
                exportCanvas.style.setProperty('outline', 'none', 'important');
                exportCanvas.style.setProperty('padding', '0', 'important');
                exportCanvas.style.setProperty('margin', '0', 'important');
                exportCanvas.style.setProperty('box-shadow', 'none', 'important');
                document.body.appendChild(exportCanvas);
            }
            
            // Match the source canvas high-DPI setup
            const devicePixelRatio = window.devicePixelRatio || 1;
            exportCanvas.width = w * devicePixelRatio;
            exportCanvas.height = h * devicePixelRatio;
            exportCanvas.style.width = w + 'px';
            exportCanvas.style.height = h + 'px';
            
            const ctx = exportCanvas.getContext('2d');
            ctx.scale(devicePixelRatio, devicePixelRatio);
            ctx.clearRect(0, 0, w, h);
            ctx.fillStyle = '#ffffff';
            ctx.fillRect(0, 0, w, h);
            
            if (src) {
                // Draw the source canvas at actual logical size
                ctx.drawImage(src, 0, 0, w, h);
            }
            
        }, targetWidth, targetHeight);

        const filename = multiSlideNaming
            ? path.join(outputDir, `${outputBasename}_p${String(humanSlide + 1).padStart(slideNumberWidth, '0')}.jpg`)
            : absoluteOutputPath;

        // Read the pixels straight from the canvas. A page screenshot goes through the browser
        // compositor, which occasionally captures a mid-update frame (tiled/zoomed output).
        const jpegQuality = parseInt(process.env.PPTX_QUALITY) || 95;
        const dataUrl = await page.evaluate((w, h, quality) => {
            try {
                const src = document.getElementById('slideCanvas');
                if (!src) return null;
                const out = document.createElement('canvas');
                out.width = w;
                out.height = h;
                const ctx = out.getContext('2d');
                ctx.fillStyle = '#ffffff';
                ctx.fillRect(0, 0, w, h);
                ctx.drawImage(src, 0, 0, w, h);
                return out.toDataURL('image/jpeg', quality / 100);
            } catch (e) {
                return null; // e.g. canvas tainted by a cross-origin image
            }
        }, targetWidth, targetHeight, jpegQuality);

        if (dataUrl && dataUrl.startsWith('data:image/jpeg;base64,')) {
            await fs.writeFile(filename, Buffer.from(dataUrl.slice('data:image/jpeg;base64,'.length), 'base64'));
        } else {
            // Fallback: screenshot the export canvas, which is fixed at (0,0)
            await page.screenshot({
                path: filename,
                type: 'jpeg',
                quality: jpegQuality,
                clip: { x: 0, y: 0, width: targetWidth, height: targetHeight }
            });
        }

        // Clean up export canvas
        await page.evaluate(() => {
            const ec = document.getElementById('exportCanvas');
            if (ec && ec.parentElement) ec.parentElement.removeChild(ec);
        });
        
        savedFiles.push(filename);
        logInfo(`Saved: ${filename}`);
    }

    return savedFiles;
}

async function convertPPTXtoJPG(pptxPath, outputPath) {
    logInfo(`Converting: ${pptxPath} → ${outputPath}`);

    try {
        await fs.access(pptxPath);
    } catch (error) {
        logError(`PPTX file not found: ${pptxPath}`);
        return 1;
    }

    const { server, port } = await startLocalServer();
    const browser = await launchBrowser();
    try {
        const page = await openViewerPage(browser, port);
        await renderDeck(page, pptxPath, outputPath);
        logInfo('Conversion completed successfully!');
        return 0;
    } catch (error) {
        logError(`Error during conversion: ${error.message}`);
        return 1;
    } finally {
        await browser.close().catch(() => {});
        server.close();
    }
}

/**
 * Exit with code 124 if the whole run exceeds PPTX_HARD_TIMEOUT seconds. Done in-process
 * so the shell wrapper does not need an external `timeout` binary (absent on stock macOS,
 * and an Intel build of it drags Node and Chrome into Rosetta emulation).
 */
function armHardTimeout() {
    const seconds = parseInt(process.env.PPTX_HARD_TIMEOUT, 10);
    if (Number.isFinite(seconds) && seconds > 0) {
        setTimeout(() => {
            logError(`Timed out after ${seconds}s`);
            process.exit(124);
        }, seconds * 1000).unref();
    }
}

module.exports = { startLocalServer, launchBrowser, openViewerPage, renderDeck, armHardTimeout, logInfo, logError };

if (require.main === module) {
    const args = process.argv.slice(2);
    if (args.length !== 2) {
        console.error('Usage: pptx-converter <input.pptx> <output.jpg>');
        process.exit(1);
    }
    armHardTimeout();
    convertPPTXtoJPG(args[0], args[1]).then(code => process.exit(code)).catch(error => {
        console.error('Fatal error:', error);
        process.exit(1);
    });
}
