/**
 * Media Processor Module
 * Handles video, audio, and embedded media elements in PPTX presentations
 * Supports PptxGenJS media types and YouTube embeds
 */

/**
 * Media Information Structure
 */
class MediaInfo {
    constructor() {
        this.type = '';           // 'video', 'audio', 'youtube', 'image'
        this.source = '';         // File path or URL
        this.mimeType = '';       // MIME type (e.g., 'video/mp4', 'audio/wav')
        this.duration = 0;        // Duration in seconds
        this.width = 0;           // Original width
        this.height = 0;          // Original height
        this.poster = '';         // Poster image for video
        this.autoplay = false;    // Auto-play flag
        this.loop = false;        // Loop flag
        this.controls = true;     // Show controls
        this.muted = false;       // Muted flag
        this.volume = 1.0;        // Volume (0.0 to 1.0)
        this.startTime = 0;       // Start time in seconds
        this.endTime = 0;         // End time in seconds
        this.relationship = null; // Relationship ID for embedded files
        this.embeddedData = null; // Base64 encoded data for embedded media
        this.thumbnail = null;    // Thumbnail image data
    }
}

/**
 * YouTube Embed Information
 */
class YouTubeEmbed {
    constructor() {
        this.videoId = '';        // YouTube video ID
        this.startTime = 0;       // Start time in seconds
        this.endTime = 0;         // End time in seconds
        this.autoplay = false;    // Auto-play flag
        this.showControls = true; // Show player controls
        this.showInfo = false;    // Show video info
        this.loop = false;        // Loop flag
        this.fullUrl = '';        // Full YouTube URL
        this.embedUrl = '';       // Embed URL
        this.thumbnailUrl = '';   // Thumbnail URL
    }
}

/**
 * Media Processor - Main class for handling media elements
 */
class MediaProcessor {
    constructor(context) {
        this.context = context;
        this.logger = new Logger('MediaProcessor');
        this.supportedVideoTypes = ['mp4', 'webm', 'ogg', 'avi', 'mov', 'wmv'];
        this.supportedAudioTypes = ['mp3', 'wav', 'ogg', 'aac', 'm4a', 'wma'];
        this.supportedImageTypes = ['jpg', 'jpeg', 'png', 'gif', 'bmp', 'svg', 'webp'];
    }

    /**
     * Parse media from graphic frame or shape
     * @param {Element} element - The element containing media information
     * @return {MediaInfo|null} Parsed media information
     */
    parseMediaFromElement(element) {
        try {
            // Check for different media element types
            if (this.isVideoElement(element)) {
                return this.parseVideoElement(element);
            } else if (this.isAudioElement(element)) {
                return this.parseAudioElement(element);
            } else if (this.isImageElement(element)) {
                return this.parseImageElement(element);
            } else if (this.isYouTubeEmbed(element)) {
                return this.parseYouTubeEmbed(element);
            }

            return null;
        } catch (error) {
            this.logger.logError(this.constructor.name, 'Error parsing media element:', error);
            return null;
        }
    }

    /**
     * Check if element is a video element
     * @param {Element} element - Element to check
     * @return {boolean} True if video element
     */
    isVideoElement(element) {
        // Check for video-specific attributes or child elements
        const videoTags = ['video', 'p:video', 'a:video'];
        return videoTags.some(tag => element.querySelector(tag)) ||
               this.hasVideoMimeType(element);
    }

    /**
     * Check if element is an audio element
     * @param {Element} element - Element to check
     * @return {boolean} True if audio element
     */
    isAudioElement(element) {
        const audioTags = ['audio', 'p:audio', 'a:audio'];
        return audioTags.some(tag => element.querySelector(tag)) ||
               this.hasAudioMimeType(element);
    }

    /**
     * Check if element is an image element
     * @param {Element} element - Element to check
     * @return {boolean} True if image element
     */
    isImageElement(element) {
        const imageTags = ['pic', 'p:pic', 'image', 'img'];
        return imageTags.some(tag => element.querySelector(tag)) ||
               this.hasImageMimeType(element);
    }

    /**
     * Check if element is a YouTube embed
     * @param {Element} element - Element to check
     * @return {boolean} True if YouTube embed
     */
    isYouTubeEmbed(element) {
        const textContent = element.textContent || '';
        const htmlContent = element.innerHTML || '';
        
        return textContent.includes('youtube.com') ||
               textContent.includes('youtu.be') ||
               htmlContent.includes('youtube.com') ||
               htmlContent.includes('youtu.be');
    }

    /**
     * Parse video element
     * @param {Element} element - Video element
     * @return {MediaInfo} Video information
     */
    parseVideoElement(element) {
        const mediaInfo = new MediaInfo();
        mediaInfo.type = 'video';

        // Parse common media attributes
        this.parseCommonMediaAttributes(element, mediaInfo);

        // Parse video-specific attributes
        const videoElement = element.querySelector('video, p\\:video, a\\:video');
        if (videoElement) {
            mediaInfo.poster = videoElement.getAttribute('poster') || '';
            mediaInfo.autoplay = videoElement.hasAttribute('autoplay');
            mediaInfo.loop = videoElement.hasAttribute('loop');
            mediaInfo.controls = !videoElement.hasAttribute('controls') || 
                               videoElement.getAttribute('controls') !== 'false';
            mediaInfo.muted = videoElement.hasAttribute('muted');
        }

        // Try to extract video source
        this.extractMediaSource(element, mediaInfo);

        return mediaInfo;
    }

    /**
     * Parse audio element
     * @param {Element} element - Audio element
     * @return {MediaInfo} Audio information
     */
    parseAudioElement(element) {
        const mediaInfo = new MediaInfo();
        mediaInfo.type = 'audio';

        // Parse common media attributes
        this.parseCommonMediaAttributes(element, mediaInfo);

        // Parse audio-specific attributes
        const audioElement = element.querySelector('audio, p\\:audio, a\\:audio');
        if (audioElement) {
            mediaInfo.autoplay = audioElement.hasAttribute('autoplay');
            mediaInfo.loop = audioElement.hasAttribute('loop');
            mediaInfo.controls = !audioElement.hasAttribute('controls') || 
                               audioElement.getAttribute('controls') !== 'false';
            mediaInfo.muted = audioElement.hasAttribute('muted');
            
            const volumeAttr = audioElement.getAttribute('volume');
            if (volumeAttr) {
                mediaInfo.volume = parseFloat(volumeAttr) || 1.0;
            }
        }

        // Try to extract audio source
        this.extractMediaSource(element, mediaInfo);

        return mediaInfo;
    }

    /**
     * Parse image element
     * @param {Element} element - Image element
     * @return {MediaInfo} Image information
     */
    parseImageElement(element) {
        const mediaInfo = new MediaInfo();
        mediaInfo.type = 'image';

        // Parse common media attributes
        this.parseCommonMediaAttributes(element, mediaInfo);

        // Try to extract image source
        this.extractMediaSource(element, mediaInfo);

        return mediaInfo;
    }

    /**
     * Parse YouTube embed
     * @param {Element} element - Element containing YouTube reference
     * @return {MediaInfo} YouTube media information
     */
    parseYouTubeEmbed(element) {
        const mediaInfo = new MediaInfo();
        mediaInfo.type = 'youtube';

        const youtubeEmbed = new YouTubeEmbed();
        
        // Extract YouTube URL or video ID
        const textContent = element.textContent || '';
        const htmlContent = element.innerHTML || '';
        const content = textContent + ' ' + htmlContent;

        // Extract video ID from various YouTube URL formats
        const videoId = this.extractYouTubeVideoId(content);
        if (videoId) {
            youtubeEmbed.videoId = videoId;
            youtubeEmbed.fullUrl = `https://www.youtube.com/watch?v=${videoId}`;
            youtubeEmbed.embedUrl = `https://www.youtube.com/embed/${videoId}`;
            youtubeEmbed.thumbnailUrl = `https://img.youtube.com/vi/${videoId}/maxresdefault.jpg`;
        }

        // Extract start and end times if present
        const timeMatch = content.match(/[?&]t=(\d+)/);
        if (timeMatch) {
            youtubeEmbed.startTime = parseInt(timeMatch[1]);
        }

        mediaInfo.source = youtubeEmbed.embedUrl;
        mediaInfo.embeddedData = youtubeEmbed;

        return mediaInfo;
    }

    /**
     * Parse common media attributes
     * @param {Element} element - Media element
     * @param {MediaInfo} mediaInfo - Media info to populate
     */
    parseCommonMediaAttributes(element, mediaInfo) {
        // Try to get dimensions
        const width = element.getAttribute('width') || element.getAttribute('w');
        const height = element.getAttribute('height') || element.getAttribute('h');
        
        if (width) {mediaInfo.width = parseInt(width) || 0;}
        if (height) {mediaInfo.height = parseInt(height) || 0;}

        // Try to get duration
        const duration = element.getAttribute('duration');
        if (duration) {
            mediaInfo.duration = parseFloat(duration) || 0;
        }

        // Try to get relationship ID for embedded files
        const rId = element.getAttribute('r:id') || element.getAttribute('rid');
        if (rId) {
            mediaInfo.relationship = rId;
        }
    }

    /**
     * Extract media source from element
     * @param {Element} element - Media element
     * @param {MediaInfo} mediaInfo - Media info to populate
     */
    extractMediaSource(element, mediaInfo) {
        // Try different methods to find source
        
        // Method 1: Direct src attribute
        const src = element.getAttribute('src');
        if (src) {
            mediaInfo.source = src;
            mediaInfo.mimeType = this.getMimeTypeFromExtension(src);
            return;
        }

        // Method 2: Child source element
        const sourceElement = element.querySelector('source');
        if (sourceElement) {
            mediaInfo.source = sourceElement.getAttribute('src') || '';
            mediaInfo.mimeType = sourceElement.getAttribute('type') || 
                               this.getMimeTypeFromExtension(mediaInfo.source);
            return;
        }

        // Method 3: Relationship reference
        if (mediaInfo.relationship && this.context) {
            // Try to resolve relationship to actual file
            const resolvedSource = this.resolveRelationship(mediaInfo.relationship);
            if (resolvedSource) {
                mediaInfo.source = resolvedSource;
                mediaInfo.mimeType = this.getMimeTypeFromExtension(resolvedSource);
                
                // For SVG files, try to create data URI if we have access to ZIP
                if (this.getMimeTypeFromExtension(resolvedSource) === 'image/svg+xml') {
                    try {
                        const zipPackage = this.getZipPackage();
                        if (zipPackage && zipPackage.getFileData) {
                            // Try to load the SVG file data and create data URI
                            zipPackage.getFileData(resolvedSource).then(fileData => {
                                if (fileData) {
                                    const svgContent = new TextDecoder('utf-8').decode(fileData);
                                    const base64Data = btoa(svgContent);
                                    mediaInfo.embeddedData = `data:image/svg+xml;base64,${base64Data}`;
                                }
                            }).catch(error => {
                                this.logger.log("warn", this.constructor.name, `Failed to create SVG data URI for ${resolvedSource}:`, error);
                            });
                        }
                    } catch (error) {
                        this.logger.log("warn", this.constructor.name, `Error creating SVG data URI for ${resolvedSource}:`, error);
                    }
                }
                return;
            }
        }

        // Method 4: Embedded data
        const embeddedData = this.extractEmbeddedData(element);
        if (embeddedData) {
            mediaInfo.embeddedData = embeddedData;
            mediaInfo.mimeType = this.getMimeTypeFromData(embeddedData);
        }
    }

    /**
     * Get ZIP package from context
     * @return {Object|null} ZIP package object
     */
    getZipPackage() {
        if (this.context && this.context.zip) {
            return this.context.zip;
        } else if (this.context && this.context.package) {
            return this.context.package;
        } else if (window.currentProcessor && window.currentProcessor.package) {
            return window.currentProcessor.package;
        } else if (window.currentProcessor && window.currentProcessor.zip) {
            return window.currentProcessor.zip;
        }
        return null;
    }

    /**
     * Extract YouTube video ID from various URL formats
     * @param {string} content - Content containing YouTube URL
     * @return {string|null} Video ID or null if not found
     */
    extractYouTubeVideoId(content) {
        const patterns = [
            /(?:youtube\.com\/watch\?v=|youtu\.be\/)([^&\n?#]+)/,
            /youtube\.com\/embed\/([^&\n?#]+)/,
            /youtube\.com\/v\/([^&\n?#]+)/
        ];

        for (const pattern of patterns) {
            const match = content.match(pattern);
            if (match && match[1]) {
                return match[1];
            }
        }

        return null;
    }

    /**
     * Get MIME type from file extension
     * @param {string} filename - File name or path
     * @return {string} MIME type
     */
    getMimeTypeFromExtension(filename) {
        if (!filename) {return '';}

        const extension = filename.split('.').pop().toLowerCase();
        
        const mimeTypes = {
            // Video
            'mp4': 'video/mp4',
            'webm': 'video/webm',
            'ogg': 'video/ogg',
            'avi': 'video/x-msvideo',
            'mov': 'video/quicktime',
            'wmv': 'video/x-ms-wmv',
            
            // Audio
            'mp3': 'audio/mpeg',
            'wav': 'audio/wav',
            'aac': 'audio/aac',
            'm4a': 'audio/mp4',
            'wma': 'audio/x-ms-wma',
            
            // Image
            'jpg': 'image/jpeg',
            'jpeg': 'image/jpeg',
            'png': 'image/png',
            'gif': 'image/gif',
            'bmp': 'image/bmp',
            'svg': 'image/svg+xml',
            'webp': 'image/webp'
        };

        return mimeTypes[extension] || '';
    }

    /**
     * Resolve relationship ID to actual file path
     * @param {string} relationshipId - Relationship ID
     * @return {string|null} Resolved file path
     */
    resolveRelationship(relationshipId) {
        try {
            if (!relationshipId || !this.context) {
                return null;
            }

            // Try to get the ZIP package from context
            let zipPackage = null;
            if (this.context.zip) {
                zipPackage = this.context.zip;
            } else if (this.context.package) {
                zipPackage = this.context.package;
            } else if (window.currentProcessor && window.currentProcessor.package) {
                zipPackage = window.currentProcessor.package;
            }

            if (!zipPackage || !zipPackage.relationships) {
                return null;
            }

            // Look for the relationship in all available relationship maps
            const relationshipMaps = Object.values(zipPackage.relationships);
            
            for (const relMap of relationshipMaps) {
                if (relMap && relMap[relationshipId]) {
                    const rel = relMap[relationshipId];
                    let mediaPath = rel.target;
                    
                    // Convert relative path to absolute path
                    if (mediaPath.startsWith('../')) {
                        mediaPath = mediaPath.replace('../', 'ppt/');
                    } else if (!mediaPath.startsWith('/')) {
                        mediaPath = `/ppt/${mediaPath}`;
                    }
                    
                    return mediaPath;
                }
            }

            this.logger.log("warn", this.constructor.name, `Could not resolve relationship ID: ${relationshipId}`);
            return null;
        } catch (error) {
            this.logger.logError(this.constructor.name, `Error resolving relationship ${relationshipId}:`, error);
            return null;
        }
    }

    /**
     * Extract embedded data from element
     * @param {Element} element - Element to check
     * @return {string|null} Base64 encoded data
     */
    extractEmbeddedData(element) {
        // Look for base64 data in various attributes
        const dataAttrs = ['data', 'data-src', 'data-url', 'src', 'href'];
        
        for (const attr of dataAttrs) {
            const data = element.getAttribute(attr);
            if (data && data.startsWith('data:')) {
                return data;
            }
        }

        // Also check text content for embedded data URIs (common in PPTX)
        const textContent = element.textContent || '';
        const dataUriMatch = textContent.match(/data:[^;]+;base64,[A-Za-z0-9+/]+=*/g);
        if (dataUriMatch && dataUriMatch.length > 0) {
            return dataUriMatch[0];
        }

        return null;
    }

    /**
     * Get MIME type from base64 data
     * @param {string} data - Base64 data string
     * @return {string} MIME type
     */
    getMimeTypeFromData(data) {
        if (!data || !data.startsWith('data:')) {return '';}
        
        const match = data.match(/^data:([^;]+)/);
        return match ? match[1] : '';
    }

    /**
     * Check if data URI contains SVG content
     * @param {string} dataUri - Data URI string
     * @return {boolean} True if contains SVG
     */
    isSVGDataUri(dataUri) {
        if (!dataUri || !dataUri.startsWith('data:')) {return false;}
        
        const mimeType = this.getMimeTypeFromData(dataUri);
        return mimeType === 'image/svg+xml';
    }

    /**
     * Extract SVG content from base64 data URI
     * @param {string} dataUri - SVG data URI
     * @return {string|null} SVG content string
     */
    extractSVGFromDataUri(dataUri) {
        if (!this.isSVGDataUri(dataUri)) {return null;}
        
        try {
            const base64Data = dataUri.split(',')[1];
            if (!base64Data) {return null;}
            
            const svgContent = atob(base64Data);
            return svgContent;
        } catch (error) {
            return null;
        }
    }

    /**
     * Check if element has video MIME type
     * @param {Element} element - Element to check
     * @return {boolean} True if has video MIME type
     */
    hasVideoMimeType(element) {
        const type = element.getAttribute('type') || '';
        return type.startsWith('video/');
    }

    /**
     * Check if element has audio MIME type
     * @param {Element} element - Element to check
     * @return {boolean} True if has audio MIME type
     */
    hasAudioMimeType(element) {
        const type = element.getAttribute('type') || '';
        return type.startsWith('audio/');
    }

    /**
     * Check if element has image MIME type
     * @param {Element} element - Element to check
     * @return {boolean} True if has image MIME type
     */
    hasImageMimeType(element) {
        const type = element.getAttribute('type') || '';
        return type.startsWith('image/');
    }

    /**
     * Create media placeholder information
     * @param {string} type - Media type
     * @return {MediaInfo} Placeholder media info
     */
    createPlaceholder(type = 'media') {
        const mediaInfo = new MediaInfo();
        mediaInfo.type = type;
        mediaInfo.source = '';
        mediaInfo.width = 320;
        mediaInfo.height = 240;
        mediaInfo.controls = true;
        
        return mediaInfo;
    }
}

/**
 * Minimal EMF (Enhanced Metafile, [MS-EMF]) renderer for canvas.
 *
 * Browsers cannot decode EMF, yet PowerPoint stores OLE object previews (embedded
 * Excel/Word objects, equations) and some pictures as EMF. This interprets the common
 * GDI drawing records - lines, polygons, rectangles, ellipses, paths, solid brushes and
 * pens, Unicode text, BitBlt pattern fills and StretchDIBits bitmaps - which covers the
 * typical preview. Unsupported records are skipped.
 */
class EmfRenderer {
    /**
     * Render EMF bytes into a new canvas. Returns null if the data is not an EMF.
     * @param {ArrayBuffer|Uint8Array} data
     * @param {number} maxSize - longest side of the output canvas in pixels
     */
    static render(data, maxSize = 2000) {
        try {
            const bytes = data instanceof Uint8Array ? data : new Uint8Array(data);
            const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
            if (bytes.length < 88 || view.getUint32(0, true) !== 1 || view.getUint32(40, true) !== 0x464D4520) {
                return null;
            }
            return new EmfRenderer(bytes, view).draw(maxSize);
        } catch (_e) {
            return null;
        }
    }

    constructor(bytes, view) {
        this.bytes = bytes;
        this.view = view;
    }

    i32(o) { return this.view.getInt32(o, true); }
    u32(o) { return this.view.getUint32(o, true); }
    i16(o) { return this.view.getInt16(o, true); }
    colorAt(o) { return `rgb(${this.bytes[o]}, ${this.bytes[o + 1]}, ${this.bytes[o + 2]})`; }

    draw(maxSize) {
        const v = this.view;
        // Picture frame (0.01 mm) converted to device units via the reference device size
        const devW = this.i32(72), devH = this.i32(76), mmW = this.i32(80), mmH = this.i32(84);
        const kx = mmW > 0 ? devW / (mmW * 100) : 1, ky = mmH > 0 ? devH / (mmH * 100) : 1;
        let left = this.i32(24) * kx, top = this.i32(28) * ky;
        let right = this.i32(32) * kx, bottom = this.i32(36) * ky;
        if (!(right > left && bottom > top)) {
            left = this.i32(8); top = this.i32(12); right = this.i32(16) + 1; bottom = this.i32(20) + 1;
        }
        const w = right - left, h = bottom - top;
        if (!(w > 0 && h > 0)) {return null;}
        const scale = Math.min(4, maxSize / Math.max(w, h));
        const canvas = document.createElement('canvas');
        canvas.width = Math.max(1, Math.round(w * scale));
        canvas.height = Math.max(1, Math.round(h * scale));
        const ctx = canvas.getContext('2d');
        this.ctx = ctx;
        this.devToCanvas = { sx: scale, sy: scale, ox: -left * scale, oy: -top * scale };

        const st = {
            mapMode: 1, winOrg: [0, 0], winExt: [1, 1], vpOrg: [0, 0], vpExt: [1, 1],
            world: [1, 0, 0, 1, 0, 0], pen: { color: 'rgb(0, 0, 0)', width: 0, none: false },
            brush: { color: 'rgb(255, 255, 255)', none: false }, font: null,
            textColor: 'rgb(0, 0, 0)', bkColor: 'rgb(255, 255, 255)', bkMode: 2, textAlign: 0,
            polyFill: 1, cur: [0, 0]
        };
        this.state = st;
        const stack = [];
        const objects = {};
        let inPath = false;
        ctx.lineJoin = 'miter';
        ctx.lineCap = 'butt';

        const stock = (idx) => {
            switch (idx) {
                case 0: return { kind: 'brush', color: 'rgb(255, 255, 255)', none: false };
                case 1: return { kind: 'brush', color: 'rgb(192, 192, 192)', none: false };
                case 2: return { kind: 'brush', color: 'rgb(128, 128, 128)', none: false };
                case 3: return { kind: 'brush', color: 'rgb(64, 64, 64)', none: false };
                case 4: return { kind: 'brush', color: 'rgb(0, 0, 0)', none: false };
                case 5: return { kind: 'brush', color: 'rgb(0, 0, 0)', none: true };
                case 6: return { kind: 'pen', color: 'rgb(255, 255, 255)', width: 0, none: false };
                case 7: return { kind: 'pen', color: 'rgb(0, 0, 0)', width: 0, none: false };
                case 8: return { kind: 'pen', color: 'rgb(0, 0, 0)', width: 0, none: true };
                default: return null;
            }
        };

        let offset = 0;
        const total = this.bytes.length;
        let guard = 0;
        while (offset + 8 <= total && guard++ < 500000) {
            const type = v.getUint32(offset, true);
            const size = v.getUint32(offset + 4, true);
            if (size < 8 || offset + size > total) {break;}
            const o = offset;
            try {
                switch (type) {
                    case 9: st.winExt = [this.i32(o + 8), this.i32(o + 12)]; break;
                    case 10: st.winOrg = [this.i32(o + 8), this.i32(o + 12)]; break;
                    case 11: st.vpExt = [this.i32(o + 8), this.i32(o + 12)]; break;
                    case 12: st.vpOrg = [this.i32(o + 8), this.i32(o + 12)]; break;
                    case 17: st.mapMode = this.u32(o + 8); break;
                    case 18: st.bkMode = this.u32(o + 8); break;
                    case 19: st.polyFill = this.u32(o + 8); break;
                    case 22: st.textAlign = this.u32(o + 8); break;
                    case 24: st.textColor = this.colorAt(o + 8); break;
                    case 25: st.bkColor = this.colorAt(o + 8); break;
                    case 27: st.cur = [this.i32(o + 8), this.i32(o + 12)]; if (inPath) {ctx.moveTo(...this.tp(st.cur));} break;
                    case 54: { // LINETO
                        const p = [this.i32(o + 8), this.i32(o + 12)];
                        if (inPath) {
                            ctx.lineTo(...this.tp(p));
                        } else {
                            ctx.beginPath(); ctx.moveTo(...this.tp(st.cur)); ctx.lineTo(...this.tp(p)); this.strokeCurrent();
                        }
                        st.cur = p;
                        break;
                    }
                    case 33: stack.push(JSON.parse(JSON.stringify(st))); ctx.save(); break;
                    case 34: { // RESTOREDC (relative)
                        let n = this.i32(o + 8);
                        while (n++ < 0 && stack.length) {
                            Object.assign(st, stack.pop());
                            ctx.restore();
                        }
                        break;
                    }
                    case 35: st.world = this.readXform(o + 8); break;
                    case 36: {
                        const x = this.readXform(o + 8);
                        const mode = this.u32(o + 32);
                        if (mode === 1) {st.world = [1, 0, 0, 1, 0, 0];}
                        else if (mode === 2) {st.world = this.mul(x, st.world);}
                        else if (mode === 3) {st.world = this.mul(st.world, x);}
                        else if (mode === 4) {st.world = x;}
                        break;
                    }
                    case 30: { // INTERSECTCLIPRECT
                        const a = this.tp([this.i32(o + 8), this.i32(o + 12)]);
                        const b = this.tp([this.i32(o + 16), this.i32(o + 20)]);
                        ctx.beginPath();
                        ctx.rect(Math.min(a[0], b[0]), Math.min(a[1], b[1]), Math.abs(b[0] - a[0]), Math.abs(b[1] - a[1]));
                        ctx.clip();
                        break;
                    }
                    case 37: { // SELECTOBJECT
                        const ih = this.u32(o + 8);
                        const obj = (ih & 0x80000000) ? stock(ih & 0x7FFFFFFF) : objects[ih];
                        if (obj && obj.kind === 'pen') {st.pen = obj;}
                        else if (obj && obj.kind === 'brush') {st.brush = obj;}
                        else if (obj && obj.kind === 'font') {st.font = obj;}
                        break;
                    }
                    case 38: { // CREATEPEN
                        const style = this.u32(o + 12);
                        objects[this.u32(o + 8)] = { kind: 'pen', none: (style & 0xF) === 5, width: this.i32(o + 16), color: this.colorAt(o + 24) };
                        break;
                    }
                    case 95: { // EXTCREATEPEN
                        const style = this.u32(o + 28);
                        objects[this.u32(o + 8)] = { kind: 'pen', none: (style & 0xF) === 5 || this.u32(o + 36) === 1, width: this.u32(o + 32), color: this.colorAt(o + 40) };
                        break;
                    }
                    case 39: { // CREATEBRUSHINDIRECT
                        const style = this.u32(o + 12);
                        objects[this.u32(o + 8)] = { kind: 'brush', none: style === 1, color: this.colorAt(o + 16) };
                        break;
                    }
                    case 82: { // EXTCREATEFONTINDIRECTW (LOGFONTW at +12)
                        let face = '';
                        for (let i = 0; i < 32; i++) {
                            const c = this.view.getUint16(o + 40 + i * 2, true);
                            if (!c) {break;}
                            face += String.fromCharCode(c);
                        }
                        objects[this.u32(o + 8)] = {
                            kind: 'font', height: this.i32(o + 12), weight: this.i32(o + 28),
                            italic: this.bytes[o + 32] !== 0, underline: this.bytes[o + 33] !== 0,
                            escapement: this.i32(o + 20), face: face || 'Arial'
                        };
                        break;
                    }
                    case 40: delete objects[this.u32(o + 8)]; break;
                    case 43: case 42: { // RECTANGLE / ELLIPSE
                        const a = this.tp([this.i32(o + 8), this.i32(o + 12)]);
                        const b = this.tp([this.i32(o + 16), this.i32(o + 20)]);
                        if (!inPath) {ctx.beginPath();}
                        if (type === 43) {
                            ctx.rect(Math.min(a[0], b[0]), Math.min(a[1], b[1]), Math.abs(b[0] - a[0]), Math.abs(b[1] - a[1]));
                        } else {
                            ctx.ellipse((a[0] + b[0]) / 2, (a[1] + b[1]) / 2, Math.abs(b[0] - a[0]) / 2, Math.abs(b[1] - a[1]) / 2, 0, 0, Math.PI * 2);
                        }
                        if (!inPath) {this.fillCurrent(); this.strokeCurrent();}
                        break;
                    }
                    case 3: case 4: case 2: case 5: case 6: case 86: case 87: case 85: case 88: case 89: {
                        const small = type >= 85;
                        const n = this.u32(o + 24);
                        const pts = [];
                        for (let i = 0; i < n; i++) {
                            pts.push(small ? [this.i16(o + 28 + i * 4), this.i16(o + 30 + i * 4)] : [this.i32(o + 28 + i * 8), this.i32(o + 32 + i * 8)]);
                        }
                        const isTo = type === 5 || type === 6 || type === 88 || type === 89;
                        const isBez = type === 2 || type === 5 || type === 85 || type === 88;
                        const isPolygon = type === 3 || type === 86;
                        if (!inPath) {ctx.beginPath();}
                        let start = 0;
                        if (isTo) {
                            if (!inPath) {ctx.moveTo(...this.tp(st.cur));}
                        } else if (pts.length) {
                            ctx.moveTo(...this.tp(pts[0]));
                            start = 1;
                        }
                        if (isBez) {
                            for (let i = start; i + 2 < pts.length; i += 3) {
                                ctx.bezierCurveTo(...this.tp(pts[i]), ...this.tp(pts[i + 1]), ...this.tp(pts[i + 2]));
                            }
                        } else {
                            for (let i = start; i < pts.length; i++) {ctx.lineTo(...this.tp(pts[i]));}
                        }
                        if (pts.length) {st.cur = pts[pts.length - 1];}
                        if (isPolygon) {ctx.closePath();}
                        if (!inPath) {
                            if (isPolygon) {this.fillCurrent();}
                            this.strokeCurrent();
                        }
                        break;
                    }
                    case 7: case 8: case 90: case 91: { // POLYPOLYLINE / POLYPOLYGON
                        const small = type >= 90;
                        const nPolys = this.u32(o + 24);
                        let p = o + 32 + nPolys * 4;
                        if (!inPath) {ctx.beginPath();}
                        for (let k = 0; k < nPolys; k++) {
                            const cnt = this.u32(o + 32 + k * 4);
                            for (let i = 0; i < cnt; i++) {
                                const pt = small ? [this.i16(p), this.i16(p + 2)] : [this.i32(p), this.i32(p + 4)];
                                p += small ? 4 : 8;
                                if (i === 0) {ctx.moveTo(...this.tp(pt));} else {ctx.lineTo(...this.tp(pt));}
                            }
                            if (type === 8 || type === 91) {ctx.closePath();}
                        }
                        if (!inPath) {
                            if (type === 8 || type === 91) {this.fillCurrent();}
                            this.strokeCurrent();
                        }
                        break;
                    }
                    case 59: inPath = true; ctx.beginPath(); break;
                    case 60: inPath = false; break;
                    case 61: ctx.closePath(); break;
                    case 62: this.fillCurrent(); break;
                    case 63: this.fillCurrent(); this.strokeCurrent(); break;
                    case 64: this.strokeCurrent(); break;
                    case 67: ctx.clip(); break; // SELECTCLIPPATH
                    case 76: this.bitBlt(o); break;
                    case 81: this.stretchDIBits(o); break;
                    case 84: this.extTextOut(o); break;
                    case 14: offset = total; break;
                    default: break;
                }
            } catch (_e) { /* skip malformed record */ }
            offset += size;
        }
        return canvas;
    }

    readXform(o) {
        const f = (k) => this.view.getFloat32(o + k * 4, true);
        return [f(0), f(1), f(2), f(3), f(4), f(5)];
    }

    // XFORM product: apply a then b
    mul(a, b) {
        return [
            a[0] * b[0] + a[1] * b[2], a[0] * b[1] + a[1] * b[3],
            a[2] * b[0] + a[3] * b[2], a[2] * b[1] + a[3] * b[3],
            a[4] * b[0] + a[5] * b[2] + b[4], a[4] * b[1] + a[5] * b[3] + b[5]
        ];
    }

    /** Logical point -> canvas point (world transform, window/viewport mapping, output scale). */
    tp(p) {
        const st = this.state;
        const m = st.world;
        let x = p[0] * m[0] + p[1] * m[2] + m[4];
        let y = p[0] * m[1] + p[1] * m[3] + m[5];
        if (st.mapMode === 7 || st.mapMode === 8) {
            const sx = st.winExt[0] ? st.vpExt[0] / st.winExt[0] : 1;
            let sy = st.winExt[1] ? st.vpExt[1] / st.winExt[1] : 1;
            if (st.mapMode === 7) {sy = Math.sign(sy || 1) * Math.abs(sx);}
            x = (x - st.winOrg[0]) * sx + st.vpOrg[0];
            y = (y - st.winOrg[1]) * sy + st.vpOrg[1];
        } else {
            x = x - st.winOrg[0] + st.vpOrg[0];
            y = y - st.winOrg[1] + st.vpOrg[1];
        }
        const d = this.devToCanvas;
        return [x * d.sx + d.ox, y * d.sy + d.oy];
    }

    /** Canvas length of a logical vertical distance. */
    tlen(len) {
        const a = this.tp([0, 0]), b = this.tp([0, len]);
        return Math.hypot(b[0] - a[0], b[1] - a[1]);
    }

    fillCurrent() {
        const st = this.state;
        if (st.brush && !st.brush.none) {
            this.ctx.fillStyle = st.brush.color;
            this.ctx.fill(st.polyFill === 2 ? 'nonzero' : 'evenodd');
        }
    }

    strokeCurrent() {
        const st = this.state;
        if (st.pen && !st.pen.none) {
            const a = this.tp([0, 0]), b = this.tp([st.pen.width || 0, 0]);
            this.ctx.lineWidth = Math.max(1, Math.hypot(b[0] - a[0], b[1] - a[1]));
            this.ctx.strokeStyle = st.pen.color;
            this.ctx.stroke();
        }
    }

    bitBlt(o) {
        const x = this.i32(o + 24), y = this.i32(o + 28), cx = this.i32(o + 32), cy = this.i32(o + 36);
        const rop = this.u32(o + 40);
        const cbBmi = this.u32(o + 88);
        const a = this.tp([x, y]), b = this.tp([x + cx, y + cy]);
        const rx = Math.min(a[0], b[0]), ry = Math.min(a[1], b[1]), rw = Math.abs(b[0] - a[0]), rh = Math.abs(b[1] - a[1]);
        if (cbBmi === 0) {
            // Pattern/solid operations without a source bitmap
            let color = null;
            if (rop === 0x00F00021) {color = this.state.brush && !this.state.brush.none ? this.state.brush.color : null;}
            else if (rop === 0x00FF0062) {color = 'rgb(255, 255, 255)';}
            else if (rop === 0x00000042) {color = 'rgb(0, 0, 0)';}
            if (color) {
                this.ctx.fillStyle = color;
                this.ctx.fillRect(rx, ry, rw, rh);
            }
            return;
        }
        const img = this.decodeDib(o + this.u32(o + 84), cbBmi, o + this.u32(o + 92));
        if (img) {this.ctx.drawImage(img, this.i32(o + 44), this.i32(o + 48), cx, cy, rx, ry, rw, rh);}
    }

    stretchDIBits(o) {
        const x = this.i32(o + 24), y = this.i32(o + 28);
        const xs = this.i32(o + 32), ys = this.i32(o + 36), cxs = this.i32(o + 40), cys = this.i32(o + 44);
        const cxd = this.i32(o + 72), cyd = this.i32(o + 76);
        const img = this.decodeDib(o + this.u32(o + 48), this.u32(o + 52), o + this.u32(o + 56));
        if (!img) {return;}
        const a = this.tp([x, y]), b = this.tp([x + cxd, y + cyd]);
        // DIB rows are bottom-up; decodeDib already flips, so the source y is from the top
        const srcY = img.height - ys - cys;
        this.ctx.drawImage(img, xs, Math.max(0, srcY), cxs, cys,
            Math.min(a[0], b[0]), Math.min(a[1], b[1]), Math.abs(b[0] - a[0]), Math.abs(b[1] - a[1]));
    }

    /** Decode an uncompressed DIB (1/4/8/24/32 bpp) to a canvas. */
    decodeDib(bmiOff, bmiSize, bitsOff) {
        if (!bmiSize) {return null;}
        const w = this.i32(bmiOff + 4);
        const hRaw = this.i32(bmiOff + 8);
        const bpp = this.view.getUint16(bmiOff + 14, true);
        const compression = this.u32(bmiOff + 16);
        const h = Math.abs(hRaw);
        if (!(w > 0 && h > 0) || w * h > 16e6 || (compression !== 0 && compression !== 3)) {return null;}
        const hdrSize = this.u32(bmiOff);
        let clrUsed = this.u32(bmiOff + 32);
        if (!clrUsed && bpp <= 8) {clrUsed = 1 << bpp;}
        const palOff = bmiOff + hdrSize + (compression === 3 && hdrSize === 40 ? 12 : 0);
        const stride = Math.floor((w * bpp + 31) / 32) * 4;
        const canvas = document.createElement('canvas');
        canvas.width = w; canvas.height = h;
        const c2 = canvas.getContext('2d');
        const out = c2.createImageData(w, h);
        const d = out.data;
        const by = this.bytes;
        for (let row = 0; row < h; row++) {
            const srcRow = hRaw > 0 ? h - 1 - row : row;
            const rowOff = bitsOff + srcRow * stride;
            for (let col = 0; col < w; col++) {
                let r = 0, g = 0, b = 0, a = 255;
                if (bpp === 24) {
                    const p = rowOff + col * 3; b = by[p]; g = by[p + 1]; r = by[p + 2];
                } else if (bpp === 32) {
                    const p = rowOff + col * 4; b = by[p]; g = by[p + 1]; r = by[p + 2];
                } else if (bpp <= 8) {
                    const bitPos = col * bpp;
                    const byte = by[rowOff + (bitPos >> 3)];
                    const idx = (byte >> (8 - bpp - (bitPos & 7))) & ((1 << bpp) - 1);
                    const p = palOff + idx * 4; b = by[p]; g = by[p + 1]; r = by[p + 2];
                } else {
                    return null;
                }
                const q = (row * w + col) * 4;
                d[q] = r; d[q + 1] = g; d[q + 2] = b; d[q + 3] = a;
            }
        }
        c2.putImageData(out, 0, 0);
        return canvas;
    }

    extTextOut(o) {
        const st = this.state;
        const n = this.u32(o + 44);
        const offString = this.u32(o + 48);
        const options = this.u32(o + 52);
        if (!n) {return;}
        let text = '';
        for (let i = 0; i < n; i++) {text += String.fromCharCode(this.view.getUint16(o + offString + i * 2, true));}
        const ref = [this.i32(o + 36), this.i32(o + 40)];
        const ctx = this.ctx;
        const font = st.font || { height: -12, weight: 400, italic: false, face: 'Arial' };
        const px = Math.max(1, this.tlen(Math.abs(font.height || 12)));
        // lfHeight < 0: character height; > 0: cell height (~ 1.15 x character height)
        const size = font.height > 0 ? px / 1.15 : px;
        ctx.save();
        // ETO_CLIPPED (0x4) / ETO_OPAQUE (0x2) use the record's rectangle
        if (options & 0x6) {
            const a = this.tp([this.i32(o + 56), this.i32(o + 60)]), b = this.tp([this.i32(o + 64), this.i32(o + 68)]);
            const rx = Math.min(a[0], b[0]), ry = Math.min(a[1], b[1]), rw = Math.abs(b[0] - a[0]), rh = Math.abs(b[1] - a[1]);
            if ((options & 0x2) && rw > 0 && rh > 0) {
                ctx.fillStyle = st.bkColor;
                ctx.fillRect(rx, ry, rw, rh);
            }
            if ((options & 0x4) && rw > 0 && rh > 0) {
                ctx.beginPath(); ctx.rect(rx, ry, rw, rh); ctx.clip();
            }
        }
        ctx.font = `${font.italic ? 'italic ' : ''}${font.weight >= 600 ? 'bold ' : ''}${size}px "${font.face}", Arial, sans-serif`;
        ctx.fillStyle = st.textColor;
        const align = st.textAlign;
        const hAlign = align & 6;
        ctx.textAlign = hAlign === 6 ? 'center' : (hAlign === 2 ? 'right' : 'left');
        const vAlign = align & 24;
        ctx.textBaseline = vAlign === 24 ? 'alphabetic' : (vAlign === 8 ? 'bottom' : 'top');
        const pt = (align & 1) ? this.tp(st.cur) : this.tp(ref);
        const offDx = this.u32(o + 72);
        if (offDx && hAlign === 0) {
            // Per-glyph advances (logical units) keep Excel's character placement
            let x = pt[0];
            const a0 = this.tp([0, 0]), a1 = this.tp([1, 0]);
            const unitX = Math.hypot(a1[0] - a0[0], a1[1] - a0[1]) || 1;
            for (let i = 0; i < n; i++) {
                ctx.fillText(text[i], x, pt[1]);
                x += this.i32(o + offDx + i * 4) * unitX;
            }
        } else {
            ctx.fillText(text, pt[0], pt[1]);
        }
        ctx.restore();
    }
}

// Export classes

// Export classes (maintain backward compatibility)
if (typeof window !== 'undefined') {
    window.MediaInfo = MediaInfo;
    window.YouTubeEmbed = YouTubeEmbed;
    window.MediaProcessor = MediaProcessor;
    window.EmfRenderer = EmfRenderer;
}

// ES Module exports (disabled for script-tag compatibility)
// export { MediaInfo,YouTubeEmbed,MediaProcessor };
