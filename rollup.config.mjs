/**
 * Rollup Configuration for PptxViewJS
 * Creates multiple distribution formats following PptxGenJS patterns
 */

import resolve from '@rollup/plugin-node-resolve';
import commonjs from '@rollup/plugin-commonjs';
import terser from '@rollup/plugin-terser';
import json from '@rollup/plugin-json';
import { createRequire } from 'module';

const require = createRequire(import.meta.url);
const pkg = require('./package.json');

const banner = `/**
 * ${pkg.name} v${pkg.version}
 * JavaScript library for viewing PowerPoint presentations in web browsers
 * 
 * Copyright ${new Date().getFullYear()} gptsci.com
 * Licensed under the ${pkg.license} License
 */`;

const externalDeps = ['chart.js/auto', 'jszip'];

const commonPlugins = [
  resolve({
    browser: true,
    preferBuiltins: false
  }),
  commonjs(),
  json()
];

// Check if we should only build minified version
const buildMinifiedOnly = process.env.BUILD === 'minified';

const allConfigs = [
  // ES Module build
  {
    input: 'src/index.js',
    output: {
      file: 'dist/PptxViewJS.es.js',
      format: 'es',
      banner,
      sourcemap: true
    },
    treeshake: false,
    plugins: commonPlugins,
    external: externalDeps
  },

  // CommonJS build  
  {
    input: 'src/index.js',
    output: {
      file: 'dist/PptxViewJS.cjs.js',
      format: 'cjs',
      banner,
      sourcemap: true,
      exports: 'named'
    },
    treeshake: false,
    plugins: commonPlugins,
    external: externalDeps
  },

  // UMD build (for browsers)
  {
    input: 'src/index.js',
    output: {
      file: 'dist/PptxViewJS.js',
      format: 'umd',
      name: 'PptxViewJS',
      banner,
      sourcemap: true,
      exports: 'named',
      globals: {
        'chart.js/auto': 'Chart',
        jszip: 'JSZip'
      }
    },
    treeshake: false,
    plugins: commonPlugins,
    external: externalDeps
  },

  // Conservatively minified UMD build
  {
    input: 'src/index.js',
    output: {
      file: 'dist/PptxViewJS.min.js',
      format: 'umd',
      name: 'PptxViewJS',
      banner,
      sourcemap: false,
      exports: 'named',
      globals: {
        'chart.js/auto': 'Chart',
        jszip: 'JSZip'
      },
      footer: `;(function(){try{var DD=(typeof window!=='undefined'&&(window.CDrawingDocument||window.CDrawingDocumentClass));if(DD&&!DD.prototype.colorToRgb){DD.prototype.colorToRgb=function(c){try{if(this.graphics&&typeof this.graphics.colorToRgb==='function'){return this.graphics.colorToRgb(c);} }catch(e){}if(typeof c==='string'){return c;}if(c&&typeof c==='object'){var r=(c.r!==undefined?c.r:(c.R!==undefined?c.R:0));var g=(c.g!==undefined?c.g:(c.G!==undefined?c.G:0));var b=(c.b!==undefined?c.b:(c.B!==undefined?c.B:0));var a=(c.a!==undefined?c.a:(c.A!==undefined?c.A:255));return a!==255?('rgba('+r+', '+g+', '+b+', '+(a/255)+')'):('rgb('+r+', '+g+', '+b+')');}return 'rgb(0, 0, 0)';};}}catch(e){}})();`
    },
    // Force-include all side-effect modules to preserve functionality
    treeshake: false,
    plugins: [
      ...commonPlugins,
      terser({
        compress: {
          // Safe compression options that preserve functionality
          drop_console: true,           // Remove console.log statements
          drop_debugger: true,          // Remove debugger statements
          pure_funcs: ['console.log', 'console.info', 'console.debug', 'console.trace'],
          
          // Keep these FALSE to preserve PPTX parsing
          sequences: false,             // Don't join statements
          properties: false,            // Don't optimize property access
          conditionals: false,          // Don't optimize if statements
          comparisons: false,           // Don't optimize comparisons
          evaluate: false,              // Don't evaluate constant expressions
          booleans: false,              // Don't optimize boolean expressions
          loops: false,                 // Don't optimize loops
          unused: false,                // Don't remove unused code
          hoist_funs: false,           // Don't hoist functions
          hoist_vars: false,           // Don't hoist variables
          if_return: false,            // Don't optimize if-return
          join_vars: false,            // Don't join variable declarations
          side_effects: false,         // Don't remove side effects
          collapse_vars: false,        // Don't collapse variables
          reduce_vars: false,          // Don't reduce variables
          inline: false,               // Don't inline functions
          
          // Basic safe optimizations
          dead_code: true,             // Remove truly dead code
          directives: true,            // Remove directive prologues
          passes: 1                    // Single pass only
        },
        mangle: {
          // Preserve all critical identifiers
          reserved: [
            // Core PPTX parsing classes and methods
            'getPartByRelationshipType', 'getPartByUri', 'getPaths',
            'getDocumentContent', 'parseRelationships', 'parts',
            'StaxParser', 'XmlParserContext', 'CPresentation', 'CSlide',
            'OpenXmlPackage', 'OpenXmlPart', 'OpenXmlTypes',
            
            // Global constructors
            'PPTXSlideRenderer', 'ImageLoader', 'PptxViewJS', 'PPTXProcessor',
            'Logger', 'FontEngine', 'CanvasGraphicsAdapter', 'CDrawingDocument',
            'ZLib', 'SVGRenderer', 'CGraphics', 'Chart', 'JSZip',
            
            // Critical properties
            'relationType', 'presentation', 'slide', 'slideLayout', 'slideMaster',
            'theme', 'image', 'processXMLToDOM', 'processFile'
          ],
          // Don't mangle properties to preserve object structure
          properties: false
        },
        format: {
          comments: false,             // Remove comments
          beautify: false,             // Don't beautify
          ascii_only: false,           // Allow unicode
          semicolons: true,            // Keep semicolons
          preserve_annotations: false,  // Remove annotations
          ecma: 2015                   // Target ES2015
        }
      })
    ],
    external: externalDeps
  }
];

// Export only minified config if BUILD=minified, otherwise export all configs
export default buildMinifiedOnly ? [allConfigs[3]] : allConfigs;
