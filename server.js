import express from "express";
import cors from "cors";
import axios from "axios";
import fs from "fs";
import path from "path";
import { fileURLToPath } from "url";
import { loadEnvFile } from "node:process";
import JSZip from "jszip";
import PptxGenJS from "pptxgenjs";
import sharp from "sharp";
import importAiRouter from "./routes/importAi.js";
import checkBalanceRouter from "./routes/checkBalance.js";
import askAiRouter from "./routes/askAi.js";
import templatePptRouter from "./routes/templatePpt.js";
import powPptRouter from "./routes/powPpt.js";
import smartSearchRouter from "./routes/smartSearch.js";
import placeSearchRouter from "./routes/placeSearch.js";
import { createRequestTempDirectory, initializeTempDirectory, publishUniqueFile } from "./services/tempDirectory.js";

import {
    Automizer,
    modify,
    ModifyImageHelper,
} from "pptx-automizer";

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

const envFilePath = path.join(__dirname, ".env");
if (fs.existsSync(envFilePath)) {
    loadEnvFile(envFilePath);
}
initializeTempDirectory();

const app = express();
const PORT = 5000;
const APP_BASE_URL = `https://pptooh.inventive.in`;
// const APP_BASE_URL = `http://localhost:${PORT}`;

app.use(cors());
app.use(express.json({ limit: "150mb" }));
app.use("/api/import-AI", importAiRouter);
app.use("/api/check-balance", checkBalanceRouter);
app.use("/api/ask-ai", askAiRouter);
app.use("/api/template-ppt", templatePptRouter);
app.use("/api/pow-ppt", powPptRouter);
app.use("/api/smartsearch", smartSearchRouter);
app.use("/api/place-search", placeSearchRouter);
// Additive template-onboarding/generation endpoints. The existing AI import
// and manual PPT routes remain unchanged.
app.use("/api/ai-import", templatePptRouter);
app.use("/api/ai-import", askAiRouter);

const TEMPLATE_DIR = path.join(__dirname, "templates");
const OUTPUT_DIR = path.join(__dirname, "output");

const TEMPLATE_FILE = "proposal-template.pptx";
const JOB_TTL_MS = 1000 * 60 * 60; // 1 hour
const COMPRESS_THRESHOLD_BYTES = 50 * 1024 * 1024; // 50 MB
const MAX_GENERATED_SLIDES = 510;
const IMAGE_MAX_WIDTH = 1920;
const IMAGE_MAX_HEIGHT = 1080;
const IMAGE_JPEG_QUALITY = 88;
const jobs = new Map();
let lastJobId = 0;

process.on("uncaughtException", (error) => {
    console.error("[PPT][FATAL] Uncaught exception:", formatErrorForLog(error));
});

process.on("unhandledRejection", (reason) => {
    console.error("[PPT][FATAL] Unhandled rejection:", formatErrorForLog(reason));
});

app.use("/output", express.static(OUTPUT_DIR));

function ensureDir(dir) {
    if (!fs.existsSync(dir)) {
        fs.mkdirSync(dir, { recursive: true });
    }
}

function safeText(value) {
    if (value === null || value === undefined) return "";
    return String(value);
}

function safeErrorValue(getter) {
    try {
        const value = getter();
        return value === undefined ? null : value;
    } catch {
        return null;
    }
}

function toJsonSafeValue(value) {
    if (value === undefined) return null;
    if (value === null) return null;
    try {
        return JSON.parse(JSON.stringify(value));
    } catch {
        return safeText(value);
    }
}

function toSerializableError(error) {
    try {
        const response = safeErrorValue(() => error.response);
        const config = safeErrorValue(() => error.config);
        const message =
            safeErrorValue(() => error.message) ||
            (typeof error === "string" ? error : null);

        return {
            message,
            name: safeErrorValue(() => error.name),
            stack: safeErrorValue(() => error.stack),
            code: safeErrorValue(() => error.code),
            status: safeErrorValue(() => error.status),
            statusCode: safeErrorValue(() => error.statusCode),
            errno: safeErrorValue(() => error.errno),
            syscall: safeErrorValue(() => error.syscall),
            path: safeErrorValue(() => error.path),
            url: safeErrorValue(() => error.url) || safeErrorValue(() => config.url),
            method: safeErrorValue(() => error.method) || safeErrorValue(() => config.method),
            timeout: safeErrorValue(() => config.timeout),
            responseStatus: safeErrorValue(() => response.status),
            responseData: toJsonSafeValue(safeErrorValue(() => response.data)),
            timestamp: new Date().toISOString(),
        };
    } catch (formatError) {
        return {
            message: "Unable to serialize error",
            name: safeErrorValue(() => formatError.name),
            stack: safeErrorValue(() => formatError.stack),
            code: null,
            status: null,
            statusCode: null,
            errno: null,
            syscall: null,
            path: null,
            url: null,
            method: null,
            timeout: null,
            responseStatus: null,
            responseData: null,
            timestamp: new Date().toISOString(),
        };
    }
}

function sanitizeErrorForResponse(errorInfo) {
    if (process.env.NODE_ENV !== "production" || !errorInfo) return errorInfo;

    return {
        ...errorInfo,
        message: "Internal server error",
        stack: null,
        path: null,
        url: null,
        responseData: null,
    };
}

function sanitizeReasonForResponse(reason, fallback = "PPT generation failed") {
    if (process.env.NODE_ENV !== "production") return reason || fallback;
    return fallback;
}

function formatErrorForLog(error) {
    const errorInfo = toSerializableError(error);
    return errorInfo.stack || JSON.stringify(errorInfo);
}

function logJobError(jobId, job, error, context = {}) {
    const errorInfo = toSerializableError(error);
    console.error("[PPT] Job error", {
        jobId,
        step: context.step || job?.step || null,
        progress: context.progress ?? job?.progress ?? null,
        currentRow: context.currentRow ?? job?.currentRow ?? null,
        totalRows: context.totalRows ?? job?.totalRows ?? null,
        currentImage: context.currentImage ?? job?.currentImage ?? null,
        currentOperation: context.currentOperation ?? job?.currentOperation ?? null,
        stack: errorInfo.stack,
        error: errorInfo,
    });
    return errorInfo;
}

function sanitizePathSegment(value, fallback = "General") {
    const text = safeText(value).trim();
    if (!text) return fallback;
    return text.replace(/[<>:"/\\|?*\x00-\x1F]/g, "_");
}

function pad2(value) {
    return String(value).padStart(2, "0");
}

function formatFileTimestamp(date = new Date()) {
    return [
        pad2(date.getDate()),
        pad2(date.getMonth() + 1),
        date.getFullYear(),
        pad2(date.getHours()),
        pad2(date.getMinutes()),
        pad2(date.getSeconds()),
    ].join("_");
}

function getRowValue(row, keys) {
    for (const key of keys) {
        if (row[key] !== undefined && row[key] !== null) {
            return row[key];
        }
    }
    return "";
}

async function downloadImage(url, outputPath) {
    const response = await axios.get(url, {
        responseType: "arraybuffer",
        timeout: 30000,
    });

    await optimizeImageBuffer(response.data, outputPath);
}

async function optimizeImageBuffer(inputBuffer, outputPath) {
    try {
        const optimized = await sharp(inputBuffer, { failOn: "none" })
            .rotate()
            .resize({
                width: IMAGE_MAX_WIDTH,
                height: IMAGE_MAX_HEIGHT,
                fit: "inside",
                withoutEnlargement: true,
            })
            .flatten({ background: "#ffffff" })
            .jpeg({
                quality: IMAGE_JPEG_QUALITY,
                mozjpeg: true,
                chromaSubsampling: "4:4:4",
            })
            .toBuffer();

        fs.writeFileSync(outputPath, optimized);
        console.log(
            `[PPT] Image optimized: ${inputBuffer.length} -> ${optimized.length} bytes`
        );
    } catch (error) {
        fs.writeFileSync(outputPath, inputBuffer);
        console.log("[PPT] Image optimization skipped:", formatErrorForLog(error));
    }
}

async function downloadBinary(url, outputPath) {
    const response = await axios.get(url, {
        responseType: "arraybuffer",
        timeout: 60000,
    });
    fs.writeFileSync(outputPath, response.data);
}

function joinUrl(baseUrl, relativePath) {
    const base = safeText(baseUrl).trim().replace(/\/+$/, "");
    const rel = safeText(relativePath).trim().replace(/^\/+/, "");
    if (!base || !rel) return "";
    return `${base}/${rel}`;
}

function unique(values) {
    return [...new Set(values)];
}

function normalizeLookupKey(value) {
    return safeText(value).toLowerCase().replace(/[^a-z0-9]/g, "");
}

function buildRowLookup(row) {
    const lookup = new Map();

    for (const [key, value] of Object.entries(row || {})) {
        lookup.set(key, value);
        lookup.set(normalizeLookupKey(key), value);
    }

    return lookup;
}

function getPlaceholderValue(rowLookup, placeholder, debug = false) {
    const variants = unique([
        placeholder,
        placeholder.replace(/\s+/g, ""),
        placeholder.replace(/_/g, ""),
        placeholder.replace(/_/g, " "),
        normalizeLookupKey(placeholder),
    ]);

    for (const key of variants) {
        if (rowLookup.has(key)) {
            if (debug) {
                console.log(
                    `[PPT][DEBUG] Placeholder match: "${placeholder}" -> key "${key}" -> value "${safeText(rowLookup.get(key))}"`
                );
            }
            return safeText(rowLookup.get(key));
        }
    }

    if (debug) {
        console.log(
            `[PPT][DEBUG] Placeholder miss: "${placeholder}" | variants=${JSON.stringify(variants)}`
        );
    }

    return "";
}

function resolveTemplateText(templateText, rowLookup, debug = false) {
    return safeText(templateText).replace(/\{([^{}]+)\}/g, (_, placeholder) => {
        const rawPlaceholder = safeText(placeholder);
        const trimmedPlaceholder = rawPlaceholder.trim();

        if (debug) {
            console.log(
                `[PPT][DEBUG] Resolving placeholder raw="${rawPlaceholder}" trimmed="${trimmedPlaceholder}" normalized="${normalizeLookupKey(trimmedPlaceholder)}"`
            );
        }

        return getPlaceholderValue(rowLookup, trimmedPlaceholder, debug);
    });
}

async function extractTemplateSlideBindings(templatePath, slideNo) {
    const fileBuffer = fs.readFileSync(templatePath);
    const zip = await JSZip.loadAsync(fileBuffer);
    const slideEntry = zip.file(`ppt/slides/slide${slideNo}.xml`);

    if (!slideEntry) {
        throw new Error(`slide${slideNo}.xml not found in template`);
    }

    const xml = await slideEntry.async("string");
    const textBindings = [];
    const pictureNames = [];

    const shapeBlocks = Array.from(
        xml.matchAll(/<p:sp>([\s\S]*?)<\/p:sp>/g),
        (m) => m[1]
    );

    console.log(`[PPT] Slide ${slideNo} placeholders/shapes from template:`);

    for (const block of shapeBlocks) {
        const nameMatch = /<p:cNvPr[^>]*name="([^"]+)"/.exec(block);
        if (!nameMatch) continue;

        const shapeName = nameMatch[1];
        const textRuns = Array.from(
            block.matchAll(/<a:t>(.*?)<\/a:t>/g),
            (m) => m[1]
        );
        const joinedText = textRuns.join("").trim();
        const placeholders = unique(
            Array.from(joinedText.matchAll(/\{([^{}]+)\}/g), (m) => m[1].trim())
        );

        if (joinedText) {
            console.log(` - ${shapeName} => ${joinedText}`);
        } else {
            console.log(` - ${shapeName}`);
        }

        if (placeholders.length > 0) {
            textBindings.push({
                shapeName,
                originalText: joinedText,
                placeholders,
            });
        }
    }

    const pictureBlocks = Array.from(
        xml.matchAll(/<p:pic>([\s\S]*?)<\/p:pic>/g),
        (m) => m[1]
    );

    for (const block of pictureBlocks) {
        const nameMatch = /<p:cNvPr[^>]*name="([^"]+)"/.exec(block);
        if (!nameMatch) continue;
        pictureNames.push(nameMatch[1]);
    }

    if (pictureNames.length > 0) {
        console.log(`[PPT] Slide ${slideNo} picture shapes from template: ${pictureNames.join(", ")}`);
    }

    return {
        textBindings,
        pictureNames,
    };
}

async function normalizePptxForMsOffice(pptxPath) {
    const fileBuffer = fs.readFileSync(pptxPath);
    const zip = await JSZip.loadAsync(fileBuffer);
    const contentTypesFile = zip.file("[Content_Types].xml");
    let changed = false;

    if (!contentTypesFile) return;

    let contentTypesXml = await contentTypesFile.async("string");
    const originalContentTypesXml = contentTypesXml;

    // Fix invalid MIME type sometimes found in legacy templates: image/.jpg
    contentTypesXml = contentTypesXml.replace(/ContentType="image\/\.jpg"/g, 'ContentType="image/jpeg"');

    if (contentTypesXml !== originalContentTypesXml) {
        zip.file("[Content_Types].xml", contentTypesXml);
        changed = true;
    }

    // PowerPoint breaks on custom relationship ids like rId10-created.
    // Normalize these ids across all XML and rels parts.
    const xmlFiles = Object.keys(zip.files).filter(
        (name) => name.endsWith(".xml") || name.endsWith(".rels")
    );
    for (const name of xmlFiles) {
        const file = zip.file(name);
        if (!file) continue;
        const xml = await file.async("string");
        const normalized = xml.replace(/rId(\d+)-created/g, "rId$1");
        if (normalized !== xml) {
            zip.file(name, normalized);
            changed = true;
        }
    }

    // Keep this post-processing minimal: only MIME + created-id normalization.

    if (changed) {
        const fixedBuffer = await zip.generateAsync({ type: "nodebuffer" });
        fs.writeFileSync(pptxPath, fixedBuffer);
        console.log(`[PPT] Normalized MS Office compatibility: ${path.basename(pptxPath)}`);
    }
}

async function compressPptxIfNeeded(pptxPath) {
    const before = fs.statSync(pptxPath);
    if (before.size <= COMPRESS_THRESHOLD_BYTES) {
        console.log(`[PPT] Compression skipped (<= 50MB): ${before.size} bytes`);
        return;
    }

    console.log(`[PPT] Compression started (> 50MB): ${before.size} bytes`);
    const input = fs.readFileSync(pptxPath);
    const zip = await JSZip.loadAsync(input);
    const output = await zip.generateAsync({
        type: "nodebuffer",
        compression: "DEFLATE",
        compressionOptions: { level: 9 },
    });
    fs.writeFileSync(pptxPath, output);
    const after = fs.statSync(pptxPath);
    console.log(`[PPT] Compression completed: ${before.size} -> ${after.size} bytes`);
}

function createJob() {
    lastJobId = Math.max(Date.now(), lastJobId + 1);
    const jobId = lastJobId.toString();
    jobs.set(jobId, {
        jobId,
        status: "processing",
        progress: 0,
        step: "queued",
        success: false,
        fileName: null,
        fileUrl: null,
        stateFolder: null,
        error: null,
        reason: null,
        currentRow: null,
        totalRows: null,
        currentImage: null,
        currentOperation: null,
        createdAt: Date.now(),
        updatedAt: Date.now(),
    });
    return jobId;
}

function updateJob(jobId, patch) {
    const current = jobs.get(jobId);
    if (!current) return;
    jobs.set(jobId, {
        ...current,
        ...patch,
        updatedAt: Date.now(),
    });
}

function isJobCancelled(jobId) {
    const job = jobs.get(jobId);
    return Boolean(job && job.cancelRequested);
}

function throwIfJobCancelled(jobId) {
    if (isJobCancelled(jobId)) {
        const err = new Error("Job aborted by user");
        err.name = "AbortError";
        throw err;
    }
}

function setJobProgress(jobId, progress, step, metadata = {}) {
    updateJob(jobId, {
        progress: Math.max(0, Math.min(100, Number(progress) || 0)),
        step: step || "processing",
        ...metadata,
    });
}

function cleanupOldJobs() {
    const now = Date.now();
    for (const [jobId, job] of jobs.entries()) {
        if (now - job.createdAt > JOB_TTL_MS) {
            jobs.delete(jobId);
        }
    }
}

function emuToInches(emu) {
    const n = Number(emu);
    if (!Number.isFinite(n) || n <= 0) return null;
    return n / 914400;
}

async function getTemplateSlideCount(templatePath) {
    const fileBuffer = fs.readFileSync(templatePath);
    const zip = await JSZip.loadAsync(fileBuffer);
    const presentation = zip.file("ppt/presentation.xml");

    if (!presentation) {
        throw new Error("presentation.xml not found in template");
    }

    const xml = await presentation.async("string");
    const slideIds = xml.match(/<p:sldId\b/g) || [];

    if (slideIds.length > 0) {
        return slideIds.length;
    }

    const slideFiles = Object.keys(zip.files).filter((name) =>
        /^ppt\/slides\/slide\d+\.xml$/.test(name)
    );

    if (slideFiles.length === 0) {
        throw new Error("No slides found in template");
    }

    return slideFiles.length;
}

async function createBlankRootFromTemplate(templatePath, rootPath) {
    const fileBuffer = fs.readFileSync(templatePath);
    const zip = await JSZip.loadAsync(fileBuffer);
    const presentation = zip.file("ppt/presentation.xml");

    let widthIn = 10;
    let heightIn = 7.5;

    if (presentation) {
        const xml = await presentation.async("string");
        const m = xml.match(/<p:sldSz[^>]*cx="(\d+)"[^>]*cy="(\d+)"/);
        if (m) {
            const w = emuToInches(m[1]);
            const h = emuToInches(m[2]);
            if (w && h) {
                widthIn = w;
                heightIn = h;
            }
        }
    }

    const pptx = new PptxGenJS();
    pptx.defineLayout({
        name: "TEMPLATE_SIZE",
        width: widthIn,
        height: heightIn,
    });
    pptx.layout = "TEMPLATE_SIZE";
    pptx.addSlide();
    await pptx.writeFile({ fileName: rootPath });
    console.log(`[PPT] Created blank root template with size ${widthIn}x${heightIn} inches`);
    return rootPath;
}

/**
 * API BODY:
 *
 * {
 *   "rows": [
 *     {
 *       "SideName": "Main Gate",
 *       "Location": "Delhi",
 *       "Description": "Demo description",
 *       "MediaType": "Hoarding",
 *       "MediaImage": "https://example.com/image.jpg"
 *     }
 *   ]
 * }
 */
async function processGenerateProposalJob(jobId, payload) {
    console.log(`[PPT] Job started: ${jobId}`);

    let workspace;

    try {
        setJobProgress(jobId, 2, "initializing", {
            currentOperation: "initializing",
        });
        ensureDir(TEMPLATE_DIR);
        workspace = createRequestTempDirectory("ooh-proposal-ppt-");
        const jobMediaDir = path.join(workspace.directory, "media");
        const jobTemplateDir = path.join(workspace.directory, "templates");
        ensureDir(jobMediaDir);
        ensureDir(jobTemplateDir);
        ensureDir(OUTPUT_DIR);

        throwIfJobCancelled(jobId);
        setJobProgress(jobId, 5, "validating-request", {
            currentOperation: "validating-request",
        });
        // API sends media rows in reverse order, so normalize once here before
        // downloading images and appending slides.
        const rows = [...(payload.rows || payload.data || [])].reverse();
        const templateInfo = payload.template || payload.Template || {};
        const baseUrl = payload.baseUrl || payload.BaseUrl || "";
        const templatePathFromApi = templateInfo.TemplatePath || payload.TemplatePath || "";
        const templateFileNameFromApi =
            templateInfo.fileName ||
            templateInfo.TemplateFileName ||
            payload.fileName ||
            payload.TemplateFileName ||
            "";
        const dynamicSlideNo = Number(
            templateInfo.DynamicSlideNo || payload.DynamicSlideNo || 2
        ) || 2;
        console.log(`[PPT] DynamicSlideNo received: ${dynamicSlideNo}`);
        throwIfJobCancelled(jobId);
        setJobProgress(jobId, 10, "preparing-template", {
            currentOperation: "preparing-template",
        });

        if (!Array.isArray(rows) || rows.length === 0) {
            console.log("[PPT] Validation failed: rows array missing/empty");
            throw new Error("rows array is required");
        }
        if (rows.length > MAX_GENERATED_SLIDES) {
            throw new Error(
                `PPT slide limit exceeded. Maximum ${MAX_GENERATED_SLIDES} slides are allowed.`
            );
        }
        console.log(`[PPT] Rows count: ${rows.length}`);
        updateJob(jobId, {
            totalRows: rows.length,
            currentOperation: "preparing-template",
        });

        const stateName = sanitizePathSegment(
            getRowValue(rows[0], ["State", "state"]),
            "General"
        );
        const stateOutputDir = path.join(OUTPUT_DIR, stateName);
        const preferredFileName = `Proposal_${formatFileTimestamp()}.pptx`;

        ensureDir(stateOutputDir);

        let selectedTemplateFile = TEMPLATE_FILE;
        let selectedTemplatePath = path.join(TEMPLATE_DIR, selectedTemplateFile);

        if (templatePathFromApi && baseUrl) {
            const templateUrl = joinUrl(baseUrl, templatePathFromApi);
            console.log(`[PPT] Downloading template from URL: ${templateUrl}`);
            const sourceName =
                path.basename(templatePathFromApi) ||
                path.basename(templateFileNameFromApi) ||
                `template_${jobId}.pptx`;
            selectedTemplateFile = `${jobId}_${sourceName}`;
            selectedTemplatePath = path.join(jobTemplateDir, selectedTemplateFile);
            await downloadBinary(templateUrl, selectedTemplatePath);
            console.log(`[PPT] Template downloaded: ${selectedTemplatePath}`);
            throwIfJobCancelled(jobId);
        } else if (templateFileNameFromApi) {
            selectedTemplateFile = templateFileNameFromApi;
            selectedTemplatePath = path.join(TEMPLATE_DIR, selectedTemplateFile);
            console.log(`[PPT] Using local template by fileName: ${selectedTemplatePath}`);
        } else {
            console.log(`[PPT] Using default template: ${selectedTemplatePath}`);
        }

        if (!fs.existsSync(selectedTemplatePath)) {
            console.log(`[PPT] Template not found: ${selectedTemplatePath}`);
            throw new Error("Template not found. Sent TemplatePath/fileName could not be resolved.");
        }
        const templateSlideCount = await getTemplateSlideCount(selectedTemplatePath);
        if (dynamicSlideNo < 1 || dynamicSlideNo > templateSlideCount) {
            throw new Error(
                `DynamicSlideNo ${dynamicSlideNo} is invalid for template with ${templateSlideCount} slide(s)`
            );
        }
        console.log(
            `[PPT] Template slide count: ${templateSlideCount}; dynamic slide: ${dynamicSlideNo}`
        );
        const generatedSlideCount = rows.length + templateSlideCount - 1;
        if (generatedSlideCount > MAX_GENERATED_SLIDES) {
            throw new Error(
                `PPT slide limit exceeded. This request would generate ${generatedSlideCount} slides; maximum ${MAX_GENERATED_SLIDES} slides are allowed.`
            );
        }
        console.log(`[PPT] Generated slide count: ${generatedSlideCount}`);
        const templateBindings = await extractTemplateSlideBindings(
            selectedTemplatePath,
            dynamicSlideNo
        );
        throwIfJobCancelled(jobId);
        setJobProgress(jobId, 20, "template-ready", {
            currentOperation: "template-ready",
        });

        const rootTemplatePath = path.join(jobTemplateDir, `${jobId}__root_blank.pptx`);
        await createBlankRootFromTemplate(selectedTemplatePath, rootTemplatePath);
        throwIfJobCancelled(jobId);
        setJobProgress(jobId, 28, "root-ready", {
            currentOperation: "root-ready",
        });
        const rootTemplateBuffer = fs.readFileSync(rootTemplatePath);
        const selectedTemplateBuffer = fs.readFileSync(selectedTemplatePath);

        const automizer = new Automizer({
            templateDir: jobTemplateDir,
            mediaDir: jobMediaDir,
            outputDir: workspace.directory,
            removeExistingSlides: true,
            useCreationIds: false,
        });

        const pres = automizer
            .loadRoot(rootTemplateBuffer)
            .load(selectedTemplateBuffer, "root");

        // Keep every static opening slide before the configured dynamic slide.
        for (let slideNo = 1; slideNo < dynamicSlideNo; slideNo++) {
            pres.addSlide("root", slideNo);
            console.log(`[PPT] Opening static slide appended from template slide ${slideNo}`);
        }

        const downloadedImageNames = [];

        for (let i = 0; i < rows.length; i++) {
            throwIfJobCancelled(jobId);
            const row = rows[i];
            updateJob(jobId, {
                currentRow: i + 1,
                currentImage: null,
                currentOperation: "downloading-images",
            });

            const imageUrl = getRowValue(row, [
                "MediaImage",
                "mediaImage",
                "Image",
                "image",
                "SelectedImage",
                "selectedImage",
            ]);

            if (!imageUrl) {
                downloadedImageNames[i] = null;
                console.log(`[PPT] Row ${i + 1}: image missing`);
                continue;
            }

            const imageName = `media_${i + 1}.jpg`;
            const imagePath = path.join(jobMediaDir, imageName);

            updateJob(jobId, {
                currentImage: imageName,
            });
            await downloadImage(imageUrl, imagePath);
            downloadedImageNames[i] = imageName;
            console.log(`[PPT] Row ${i + 1}: image downloaded -> ${imageName}`);
            const p = 28 + Math.floor(((i + 1) / rows.length) * 30); // 28..58
            setJobProgress(jobId, p, "downloading-images", {
                currentRow: i + 1,
                currentImage: imageName,
                currentOperation: "downloading-images",
            });
        }

        const imagesToLoad = downloadedImageNames.filter(Boolean);

        if (imagesToLoad.length > 0) {
            pres.loadMedia(imagesToLoad);
            console.log(`[PPT] Media loaded count: ${imagesToLoad.length}`);
        }
        setJobProgress(jobId, 62, "building-slides", {
            currentImage: null,
            currentOperation: "building-slides",
        });

        // Duplicate the configured media slide once per JSON row.
        for (let index = 0; index < rows.length; index++) {
            throwIfJobCancelled(jobId);
            updateJob(jobId, {
                currentRow: index + 1,
                currentOperation: "building-slides",
            });
            const row = rows[index];
            const imageName = downloadedImageNames[index];
            const rowLookup = buildRowLookup(row);
            const debugRow = index === 0;

            if (debugRow) {
                console.log(
                    `[PPT][DEBUG] Row 1 keys: ${Object.keys(row).join(", ")}`
                );
            }

            pres.addSlide("root", dynamicSlideNo, (slide) => {
                for (const binding of templateBindings.textBindings) {
                    const resolvedText = resolveTemplateText(
                        binding.originalText,
                        rowLookup,
                        debugRow
                    );

                    if (debugRow) {
                        console.log(
                            `[PPT][DEBUG] Shape "${binding.shapeName}" template="${binding.originalText}" resolved="${resolvedText}"`
                        );
                    }

                    slide.modifyElement(binding.shapeName, [
                        modify.setText(resolvedText),
                    ]);
                }

                if (imageName && templateBindings.pictureNames.length > 0) {
                    slide.modifyElement(templateBindings.pictureNames[0], [
                        ModifyImageHelper.setRelationTarget(imageName),
                    ]);
                }
            });
            console.log(`[PPT] Row ${index + 1}: slide appended from template slide ${dynamicSlideNo}`);
            const p = 62 + Math.floor(((index + 1) / rows.length) * 24); // 62..86
            setJobProgress(jobId, p, "building-slides", {
                currentRow: index + 1,
                currentOperation: "building-slides",
            });
        }

        // Keep every static ending slide after the configured dynamic slide.
        for (let slideNo = dynamicSlideNo + 1; slideNo <= templateSlideCount; slideNo++) {
            pres.addSlide("root", slideNo);
            console.log(`[PPT] Ending static slide appended from template slide ${slideNo}`);
        }
        throwIfJobCancelled(jobId);
        setJobProgress(jobId, 90, "writing-ppt", {
            currentOperation: "writing-ppt",
        });

        await pres.write(preferredFileName);
        console.log(`[PPT] File written: ${preferredFileName}`);
        throwIfJobCancelled(jobId);
        const stagedFilePath = path.join(workspace.directory, preferredFileName);
        setJobProgress(jobId, 94, "normalizing", {
            currentOperation: "normalizing",
        });
        await normalizePptxForMsOffice(stagedFilePath);
        setJobProgress(jobId, 97, "compressing", {
            currentOperation: "compressing",
        });
        await compressPptxIfNeeded(stagedFilePath);
        const outputFileName = await publishUniqueFile(stagedFilePath, stateOutputDir, preferredFileName);
        console.log(`[PPT] Job completed: ${path.join(stateOutputDir, outputFileName)}`);

        updateJob(jobId, {
            success: true,
            status: "success",
            progress: 100,
            step: "completed",
            message: "PPT generated successfully",
            fileName: outputFileName,
            fileUrl: `${APP_BASE_URL}/output/${encodeURIComponent(stateName)}/${encodeURIComponent(outputFileName)}`,
            stateFolder: stateName,
            error: null,
            reason: null,
            currentOperation: "completed",
        });
    } catch (error) {
        const currentJob = jobs.get(jobId);
        const errorInfo = logJobError(jobId, currentJob, error);
        const reason = errorInfo.message || "PPT generation failed";

        if (errorInfo.name === "AbortError") {
            updateJob(jobId, {
                status: "aborted",
                success: false,
                step: "aborted",
                reason: "Job aborted by user",
                error: errorInfo,
                currentOperation: "aborted",
            });
        } else {
            updateJob(jobId, {
                status: "error",
                success: false,
                step: "failed",
                reason,
                error: errorInfo,
                currentOperation: "failed",
            });
        }
    } finally {
        cleanupOldJobs();
        await workspace?.cleanup();
    }
}

app.post("/api/ppt/generate-proposal", async (req, res) => {
    const rows = req.body.rows || req.body.data || [];
    if (!Array.isArray(rows) || rows.length === 0) {
        return res.status(400).json({
            success: false,
            status: "error",
            message: "rows array is required",
        });
    }
    if (rows.length > MAX_GENERATED_SLIDES) {
        return res.status(400).json({
            success: false,
            status: "error",
            message: `PPT slide limit exceeded. Maximum ${MAX_GENERATED_SLIDES} slides are allowed.`,
        });
    }

    const jobId = createJob();
    const payload = JSON.parse(JSON.stringify(req.body));
    void processGenerateProposalJob(jobId, payload).catch((error) => {
        const currentJob = jobs.get(jobId);
        const errorInfo = logJobError(jobId, currentJob, error);
        updateJob(jobId, {
            status: "error",
            success: false,
            step: "failed",
            reason: errorInfo.message || "PPT generation failed",
            error: errorInfo,
            currentOperation: "failed",
        });
    });

    return res.status(202).json({
        success: true,
        status: "processing",
        message: "PPT generation started",
        jobId,
        statusUrl: `${APP_BASE_URL}/api/ppt/job-status/${jobId}`,
    });
});

app.get("/api/ppt/job-status/:jobId", (req, res) => {
    cleanupOldJobs();
    const { jobId } = req.params;
    const job = jobs.get(jobId);

    if (!job) {
        return res.status(404).json({
            success: false,
            status: "error",
            message: "Job not found or expired",
        });
    }

    if (job.status === "success") {
        return res.json({
            success: true,
            status: "success",
            jobId: job.jobId,
            progress: job.progress,
            step: job.step,
            createdAt: job.createdAt,
            updatedAt: job.updatedAt,
            fileName: job.fileName,
            fileUrl: job.fileUrl,
            stateFolder: job.stateFolder,
            currentRow: job.currentRow,
            totalRows: job.totalRows,
            currentImage: job.currentImage,
            currentOperation: job.currentOperation,
        });
    }

    if (job.status === "error") {
        return res.status(500).json({
            success: false,
            status: "error",
            jobId: job.jobId,
            progress: job.progress,
            step: job.step,
            createdAt: job.createdAt,
            updatedAt: job.updatedAt,
            reason: sanitizeReasonForResponse(job.reason, "PPT generation failed"),
            error: sanitizeErrorForResponse(job.error) || null,
            currentRow: job.currentRow,
            totalRows: job.totalRows,
            currentImage: job.currentImage,
            currentOperation: job.currentOperation,
        });
    }

    if (job.status === "aborted") {
        return res.status(409).json({
            success: false,
            status: "aborted",
            jobId: job.jobId,
            progress: job.progress,
            step: job.step,
            createdAt: job.createdAt,
            updatedAt: job.updatedAt,
            reason: sanitizeReasonForResponse(job.reason, "Job aborted by user"),
            error: sanitizeErrorForResponse(job.error) || null,
            currentRow: job.currentRow,
            totalRows: job.totalRows,
            currentImage: job.currentImage,
            currentOperation: job.currentOperation,
        });
    }

    return res.json({
        success: true,
        status: "processing",
        jobId: job.jobId,
        progress: job.progress,
        step: job.step,
        createdAt: job.createdAt,
        updatedAt: job.updatedAt,
        message: "PPT is still generating",
        currentRow: job.currentRow,
        totalRows: job.totalRows,
        currentImage: job.currentImage,
        currentOperation: job.currentOperation,
    });
});

app.post("/api/ppt/abort-job/:jobId", (req, res) => {
    cleanupOldJobs();
    const { jobId } = req.params;
    const job = jobs.get(jobId);

    if (!job) {
        return res.status(404).json({
            success: false,
            status: "error",
            message: "Job not found or expired",
        });
    }

    if (job.status === "success") {
        return res.status(409).json({
            success: false,
            status: "success",
            message: "Job already completed",
            jobId,
            fileUrl: job.fileUrl,
        });
    }

    if (job.status === "error" || job.status === "aborted") {
        return res.status(409).json({
            success: false,
            status: job.status,
            message: `Job already ${job.status}`,
            jobId,
            error: sanitizeErrorForResponse(job.error) || null,
        });
    }

    updateJob(jobId, {
        cancelRequested: true,
    });

    return res.json({
        success: true,
        status: "processing",
        message: "Abort requested. Job will stop shortly.",
        jobId,
    });
});

app.use((error, req, res, next) => {
    if (res.headersSent) {
        return next(error);
    }

    const errorInfo = toSerializableError(error);
    console.error("[PPT] Express error:", formatErrorForLog(error));

    const statusCode = Number(errorInfo.statusCode || errorInfo.status) || 500;
    const safeStatusCode = statusCode >= 400 && statusCode < 600 ? statusCode : 500;
    const responseError = sanitizeErrorForResponse(errorInfo);

    return res.status(safeStatusCode).json({
        success: false,
        status: "error",
        message:
            process.env.NODE_ENV === "production"
                ? "Internal server error"
                : errorInfo.message || "Internal server error",
        error: responseError,
    });
});

const server = app.listen(PORT);

server.on("listening", () => {
    console.log(`PPT API running: http://localhost:${PORT}`);
});

server.on("error", (error) => {
    if (error.code === "EADDRINUSE") {
        console.error(`Cannot start PPT API: port ${PORT} is already in use.`);
        console.error("Stop the existing Node process or change PORT in server.js.");
    } else {
        console.error("Cannot start PPT API:", formatErrorForLog(error));
    }

    process.exitCode = 1;
});
