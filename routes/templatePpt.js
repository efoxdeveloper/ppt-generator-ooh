import fs from "fs";
import multer from "multer";
import path from "path";
import { Router } from "express";
import {
    analyzeAndRegisterTemplate,
    buildTemplateDataContext,
    generateFromTemplate,
    getGeneratedPath,
    getTemplateConfig,
    getTemplatePptJobDirectory,
    getTemplatePreviewPath,
    listRegisteredTemplates,
    hasGroupingData,
    readImportDataRecords,
    readMainVendorImportDataRecords,
    readExcelDataRecords,
    readJsonDataRecords,
    normalizeMediaDimensionFormat,
    saveTemplatePptJobArtifacts,
} from "../services/templatePptEngine.js";

const router = Router();
const upload = multer({
    storage: multer.memoryStorage(),
    limits: { fileSize: 100 * 1024 * 1024, files: 1 },
});
const jobs = new Map();
const JOB_TTL_MS = 24 * 60 * 60 * 1000;
const GENERATION_PROGRESS_INTERVAL_MS = 2000;
const SMART_PPT_ANALYSIS_MESSAGES = [
    "We are reading your template.",
    "We are matching your data with the template.",
    "We are preparing your presentation layout.",
    "We are checking your images and content.",
];

function safeText(value) {
    return value === null || value === undefined ? "" : String(value);
}

function parseBoolean(value) {
    if (typeof value === "boolean") return value;
    return ["true", "1", "yes", "y", "on"].includes(safeText(value).trim().toLowerCase());
}

function readMainVendorImportId(input = {}) {
    return safeText(
        input.mainVendorImportId ??
        input.MainVendorImportID ??
        input.mainvendorimportid
    ).trim() || null;
}

function normalizeOwnership(input = {}) {
    const companyId = safeText(input.companyId ?? input.company_id).trim() || null;
    const companyName = safeText(input.companyName ?? input.company_name).trim();
    const userId = safeText(input.userId ?? input.user_id).trim() || null;
    const userName = safeText(
        input.userName ??
        input.user_name ??
        input.name
    ).trim() || null;
    return { companyId, companyName, userId, userName };
}

function buildTemplateReviewAction(reasons = []) {
    return {
        type: "TEMPLATE_MAPPING_REVIEW",
        title: "Template mapping needs your confirmation",
        message: "We need your help to confirm the cover, section, and content slides before continuing.",
        reasons,
        choices: [
            {
                id: "review-mapping",
                label: "Review template mapping",
                kind: "primary",
            },
            {
                id: "retry-analysis",
                label: "Retry analysis",
                kind: "secondary",
            },
            {
                id: "cancel",
                label: "Cancel",
                kind: "secondary",
            },
        ],
    };
}

function enrichReviewError(errorInfo) {
    if (!errorInfo || errorInfo.code !== "TEMPLATE_CONFIG_REVIEW_REQUIRED") return errorInfo;
    const reasons = Array.isArray(errorInfo.reasons) && errorInfo.reasons.length
        ? errorInfo.reasons
        : safeText(errorInfo.message)
            .split(/\s*;\s*/)
            .map((reason) => reason.trim())
            .filter(Boolean);
    return {
        ...errorInfo,
        severity: "action_required",
        requiresAction: true,
        reasons,
        action: errorInfo.action || buildTemplateReviewAction(reasons),
    };
}

function errorResponse(error, fallback = "Template PPT operation failed") {
    const message = error?.message || fallback;
    const [code, ...rest] = message.split(":");
    const knownCode = /^[A-Z][A-Z0-9_]+$/.test(code) ? code : "PPT_GENERATION_FAILED";
    const cleanMessage = rest.length ? rest.join(":").trim() : message;
    const response = {
        code: knownCode,
        message: cleanMessage,
    };
    if (knownCode === "TEMPLATE_CONFIG_REVIEW_REQUIRED") {
        const reasons = cleanMessage
            .split(/\s*;\s*/)
            .map((reason) => reason.trim())
            .filter(Boolean);
        response.reasons = reasons;
    }
    return enrichReviewError(response);
}

function pad(value) {
    return String(value).padStart(2, "0");
}

function formatRelativeTime(value) {
    const timestamp = new Date(value).getTime();
    if (!Number.isFinite(timestamp)) return null;
    const elapsedSeconds = Math.max(0, Math.floor((Date.now() - timestamp) / 1000));
    if (elapsedSeconds < 60) return "just now";
    const minutes = Math.floor(elapsedSeconds / 60);
    if (minutes < 60) return `${minutes} minute${minutes === 1 ? "" : "s"} ago`;
    const hours = Math.floor(minutes / 60);
    if (hours < 24) return `${hours} hour${hours === 1 ? "" : "s"} ago`;
    const days = Math.floor(hours / 24);
    if (days < 30) return `${days} day${days === 1 ? "" : "s"} ago`;
    const months = Math.floor(days / 30);
    if (months < 12) return `${months} month${months === 1 ? "" : "s"} ago`;
    const years = Math.floor(days / 365);
    return `${years} year${years === 1 ? "" : "s"} ago`;
}

function templateDisplayName(config, templateId) {
    const fileName = safeText(config?.templateFileName).trim() || `${templateId}.pptx`;
    return {
        name: path.basename(fileName, path.extname(fileName)),
        fileName: path.basename(fileName),
    };
}

function createGenId() {
    const now = new Date();
    const base = `GEN${pad(now.getDate())}${pad(now.getMonth() + 1)}${now.getFullYear()}${pad(now.getHours())}${pad(now.getMinutes())}${pad(now.getSeconds())}`;
    let genId = base;
    let suffix = 0;
    while (jobs.has(genId) || fs.existsSync(getTemplatePptJobDirectory(genId) || "")) {
        suffix += 1;
        genId = `${base}-${String(suffix).padStart(2, "0")}`;
    }
    return genId;
}

function isTerminal(status) {
    return status === "completed" || status === "failed" || status === "template_review_required";
}

function statusPayload(job) {
    const result = job.result || null;
    const rawErrorDetails = job.errorDetails ||
        (job.error && typeof job.error === "object" ? job.error : null);
    const errorDetails = enrichReviewError(rawErrorDetails);
    const errorMessage = typeof job.error === "string"
        ? job.error
        : errorDetails?.message || null;
    const displayMessage = errorDetails?.action?.title || job.message;
    const templateReview = job.templateReview || result?.templateReview || null;
    const reviewAction = templateReview?.action || null;
    const totalMedia = result?.totalRecords ?? job.totalMedia ?? job.totalRecords ?? null;
    const processedMedia = job.status === "completed" && totalMedia !== null
        ? totalMedia
        : job.processedMedia ?? 0;
    const currentStep = job.currentStep || (
        job.status === "queued"
            ? "Waiting to start"
            : job.status === "completed"
                ? "Your presentation is ready"
                : job.status === "failed"
                    ? "Something went wrong"
                    : job.status === "template_review_required"
                        ? "Waiting for your confirmation"
                        : "Working on your presentation"
    );
    return {
        success: job.status === "completed",
        genId: job.genId,
        generationId: job.genId,
        type: job.type,
        status: job.status,
        progress: job.progress,
        currentStep,
        processedMedia,
        totalMedia,
        message: displayMessage,
        createdAt: job.createdAt,
        updatedAt: job.updatedAt,
        statusUrl: `/api/template-ppt/${encodeURIComponent(job.genId)}/status`,
        eventsUrl: `/api/template-ppt/${encodeURIComponent(job.genId)}/events`,
        downloadUrl: job.downloadUrl || null,
        orderJsonUrl: job.orderJsonUrl || null,
        templateId: job.templateId || null,
        templateName: job.templateName || job.templateId || null,
        importId: job.importId || null,
        companyId: job.companyId || null,
        companyName: job.companyName || null,
        userId: job.userId || null,
        userName: job.userName || null,
        inputFiles: {
            templateFileName: job.templateFileName || null,
            dataFileName: job.dataFileName || null,
            importIds: job.inputImportIds || [],
        },
        directGenerate: Boolean(job.directGenerate),
        mainVendorImportId: job.mainVendorImportId || null,
        MainVendorImportID: job.mainVendorImportId || null,
        metadata: {
            companyId: job.companyId || null,
            companyName: job.companyName || null,
            userId: job.userId || null,
            userName: job.userName || null,
        },
        // Keep summary values at the top level for simple UI cards while
        // retaining the complete result object for existing consumers.
        totalRecords: result?.totalRecords ?? job.totalRecords ?? null,
        totalGroups: result?.totalGroups ?? job.totalGroups ?? null,
        totalSlides: result?.totalSlides ?? job.totalSlides ?? null,
        analysisMeta: result?.analysisMeta || null,
        slideFamilies: result?.slideFamilies || [],
        recordLayouts: result?.recordLayouts || [],
        warnings: result?.warnings || result?.result?.warnings || [],
        templateReview,
        templatePreviewUrl: job.templatePreviewUrl || result?.templatePreviewUrl || null,
        confirmTemplateUrl: job.confirmTemplateUrl || result?.confirmTemplateUrl || null,
        result,
        // Keep error render-safe for clients that place it directly inside a
        // React text node. Preserve the structured contract separately.
        error: errorMessage,
        errorMessage,
        errorDetails,
        requiresAction: Boolean(
            job.requiresAction ||
            errorDetails?.requiresAction ||
            templateReview?.requiresAction
        ),
        action: job.action || errorDetails?.action || reviewAction,
    };
}

function failureMessage(info, fallback) {
    return info?.requiresAction
        ? info.action?.title || "Template mapping needs your confirmation"
        : fallback;
}

function buildPlannedSlideMap(config, records) {
    if (!Array.isArray(records)) return [];
    const plannedSlides = [];
    const groupingDataAvailable = hasGroupingData(records, config);
    const add = (role, label, sourceSlideNumber = null, group = null, recordIndex = null) => {
        plannedSlides.push({
            slideNumber: plannedSlides.length + 1,
            role,
            label,
            sourceSlideNumber,
            group,
            recordIndex,
        });
    };
    for (const item of (config.staticSlides || [])
        .filter((slide) => slide.placement === "before-content")
        .sort((first, second) => first.slideNumber - second.slideNumber)) {
        add("static-introduction", "Introduction / static slide", item.slideNumber);
    }
    if (config.cover?.enabled) add("cover", "Cover slide", config.cover.slideNumber);

    const groups = new Map();
    for (const [index, record] of records.entries()) {
        const groupValue = groupingDataAvailable
            ? safeText(record?.[config.grouping.field]).trim() || config.grouping.fallback || "Other"
            : null;
        const key = groupValue || "__all__";
        if (!groups.has(key)) groups.set(key, { display: groupValue, records: [] });
        groups.get(key).records.push({ record, index });
    }
    for (const group of groups.values()) {
        if (groupingDataAvailable) {
            add("group-divider", `Group by ${config.grouping.field}`, config.grouping.dividerSlide, group.display);
        }
        for (const item of group.records) {
            add("media-record", "Media slide", config.record.slideNumber, group.display, item.index + 1);
        }
    }
    for (const item of (config.staticSlides || [])
        .filter((slide) => slide.placement === "after-content")
        .sort((first, second) => first.slideNumber - second.slideNumber)) {
        add("static-closing", "Thank-you / closing slide", item.slideNumber);
    }
    return plannedSlides;
}

function buildTemplateReview(job, analyzed, records = null) {
    const slideMap = analyzed.slideMap || { slides: [], roles: {}, includedSlideNumbers: [] };
    const reasons = Array.isArray(analyzed.config?.analysisMeta?.reviewReasons)
        ? analyzed.config.analysisMeta.reviewReasons.filter(Boolean)
        : [];
    return {
        status: "review_required",
        requiresAction: true,
        reasons,
        action: buildTemplateReviewAction(reasons),
        title: "Review your template before continuing",
        message: "Please check the template layout and branding before we create your presentation.",
        templateId: analyzed.templateId,
        previewUrl: `/api/template-ppt/${encodeURIComponent(job.genId)}/template-preview`,
        confirmUrl: job.type === "template-data-ppt"
            ? `/api/template-ppt/${encodeURIComponent(job.genId)}/confirm-template`
            : null,
        templateSlides: slideMap.slides || [],
        roles: slideMap.roles || {},
        includedSlideNumbers: slideMap.includedSlideNumbers || [],
        plannedSlides: buildPlannedSlideMap(analyzed.config, records),
    };
}

function writeJobStatus(job) {
    const directory = getTemplatePptJobDirectory(job.genId);
    if (!directory) return;
    fs.writeFileSync(path.join(directory, "status.json"), JSON.stringify(statusPayload(job), null, 2), "utf8");
}

function sendSse(res, payload, event = "status") {
    if (res.destroyed || res.writableEnded) return false;
    try {
        res.write(`event: ${event}\ndata: ${JSON.stringify(payload)}\n\n`);
        return true;
    } catch {
        return false;
    }
}

function updateJob(genId, changes) {
    const job = jobs.get(genId);
    if (!job) return null;
    Object.assign(job, changes, { updatedAt: new Date().toISOString() });
    console.log(`[PPT] ${job.message} (${job.progress}%)`);
    writeJobStatus(job);
    for (const client of [...job.clients]) {
        if (!sendSse(client, statusPayload(job))) job.clients.delete(client);
    }
    return job;
}

function startSmartPptAnalysisMessages(job) {
    let messageIndex = 0;
    let timer = null;
    const publishMessage = () => {
        if (!jobs.has(job.genId) || job.status !== "processing") {
            if (timer) clearInterval(timer);
            return;
        }
        updateJob(job.genId, {
            message: SMART_PPT_ANALYSIS_MESSAGES[messageIndex % SMART_PPT_ANALYSIS_MESSAGES.length],
        });
        messageIndex += 1;
    };

    publishMessage();
    timer = setInterval(publishMessage, 2000);
    return () => {
        if (timer) clearInterval(timer);
    };
}

function createThrottledGenerationReporter(job) {
    let lastPublishedAt = 0;
    let pending = null;
    let timer = null;

    const publish = (payload) => {
        if (!jobs.has(job.genId) || job.status !== "processing") return;
        lastPublishedAt = Date.now();
        updateJob(job.genId, {
            status: "processing",
            progress: payload.progress,
            currentStep: payload.currentStep || job.currentStep || "Working on your presentation",
            ...(payload.processedMedia === undefined ? {} : { processedMedia: payload.processedMedia }),
            ...(payload.totalMedia === undefined ? {} : { totalMedia: payload.totalMedia }),
            message: payload.message,
        });
    };

    const report = (payload) => {
        pending = payload;
        const elapsed = Date.now() - lastPublishedAt;
        if (!lastPublishedAt || elapsed >= GENERATION_PROGRESS_INTERVAL_MS) {
            pending = null;
            publish(payload);
            return;
        }
        if (!timer) {
            timer = setTimeout(() => {
                timer = null;
                if (pending) {
                    const next = pending;
                    pending = null;
                    publish(next);
                }
            }, GENERATION_PROGRESS_INTERVAL_MS - elapsed);
        }
    };

    return {
        report,
        stop() {
            if (timer) clearTimeout(timer);
            timer = null;
            pending = null;
        },
    };
}

function createJob(type, values = {}) {
    const genId = createGenId();
    const now = new Date().toISOString();
    const ownership = normalizeOwnership(values);
    const job = {
        genId,
        type,
        status: "queued",
        progress: 0,
        currentStep: "Waiting to start",
        processedMedia: 0,
        totalMedia: null,
        message: "Job queued.",
        createdAt: now,
        updatedAt: now,
        templateId: values.templateId || null,
        importId: values.importId || null,
        templateFileName: values.templateFileName || values.fileName || null,
        dataFileName: values.dataFileName || null,
        inputImportIds: Array.isArray(values.importIds) ? values.importIds : [],
        mainVendorImportId: values.mainVendorImportId || null,
        mediaDimensionFormat: values.mediaDimensionFormat || null,
        directGenerate: Boolean(values.directGenerate),
        ...ownership,
        result: null,
        error: null,
        downloadUrl: null,
        clients: new Set(),
    };
    jobs.set(genId, job);
    const directory = getTemplatePptJobDirectory(genId);
    fs.mkdirSync(directory, { recursive: true });
    fs.writeFileSync(
        path.join(directory, "request.json"),
        JSON.stringify({ genId, type, ...values, ...ownership, metadata: ownership, createdAt: now }, null, 2),
        "utf8"
    );
    writeJobStatus(job);
    return job;
}

function readStoredJob(genId) {
    const directory = getTemplatePptJobDirectory(genId);
    if (!directory) return null;
    try {
        return statusPayload(JSON.parse(fs.readFileSync(path.join(directory, "status.json"), "utf8")));
    } catch {
        return null;
    }
}

function getJobForAction(genId) {
    const activeJob = jobs.get(genId);
    if (activeJob) return activeJob;
    const storedJob = readStoredJob(genId);
    if (!storedJob) return null;
    const hydratedJob = {
        ...storedJob,
        templateFileName: storedJob.inputFiles?.templateFileName || null,
        dataFileName: storedJob.inputFiles?.dataFileName || null,
        inputImportIds: storedJob.inputFiles?.importIds || [],
        error: storedJob.errorDetails || storedJob.error || null,
        clients: new Set(),
    };
    jobs.set(genId, hydratedJob);
    return hydratedJob;
}

function readPreparedTemplateData(genId) {
    const directory = getTemplatePptJobDirectory(genId);
    if (!directory) throw new Error("GENERATION_ID_INVALID: invalid GENID.");
    const recordsPath = path.join(directory, "processing", "records.json");
    const metadataPath = path.join(directory, "processing", "metadata.json");
    if (!fs.existsSync(recordsPath) || !fs.existsSync(metadataPath)) {
        throw new Error("TEMPLATE_REVIEW_DATA_NOT_FOUND: prepared template data is no longer available.");
    }
    let recordsPayload;
    let metadata;
    try {
        recordsPayload = JSON.parse(fs.readFileSync(recordsPath, "utf8"));
        metadata = JSON.parse(fs.readFileSync(metadataPath, "utf8"));
    } catch {
        throw new Error("TEMPLATE_REVIEW_DATA_INVALID: prepared template data is invalid.");
    }
    if (!Array.isArray(recordsPayload?.records) || !recordsPayload.records.length) {
        throw new Error("NO_RECORDS: prepared template data contains no records.");
    }
    return { directory, records: recordsPayload.records, metadata };
}

function cleanupJobs() {
    const threshold = Date.now() - JOB_TTL_MS;
    for (const [genId, job] of jobs.entries()) {
        if (Date.parse(job.createdAt) < threshold && job.clients.size === 0) jobs.delete(genId);
    }
}

async function processAnalyzeJob(job, file) {
    let stopSmartPptMessages = () => {};
    try {
        updateJob(job.genId, {
            status: "processing",
            progress: 10,
            currentStep: "Checking your template",
            message: "We are checking your template.",
        });
        stopSmartPptMessages = startSmartPptAnalysisMessages(job);
        const analyzed = await analyzeAndRegisterTemplate({
            buffer: file.buffer,
            fileName: file.originalname,
            templateId: job.templateId,
            apiKey: process.env.OPENAI_API_KEY,
            model: process.env.OPENAI_MODEL,
        });
        saveTemplatePptJobArtifacts(job.genId, {
            inputBuffer: file.buffer,
            inputFileName: file.originalname,
            result: analyzed,
        });
        const templateReview = buildTemplateReview(job, analyzed);
        updateJob(job.genId, {
            status: "template_review_required",
            progress: 100,
            message: "Template is ready for review before generation.",
            templateId: analyzed.templateId,
            templateReview,
            templatePreviewUrl: templateReview.previewUrl,
            result: {
                templateId: analyzed.templateId,
                config: analyzed.config,
                analysis: analyzed.rawAnalysis,
                slideMap: analyzed.slideMap,
                analysisMeta: analyzed.config?.analysisMeta || null,
                slideFamilies: analyzed.config?.slideFamilies || analyzed.descriptor?.slideFamilies || [],
                recordLayouts: analyzed.config?.recordLayouts || [],
                warnings: analyzed.config?.analysisMeta?.warnings || [],
                templateReview,
                metadata: normalizeOwnership(job),
                templateLocation: `TemplatedbasedPPT generate/templates/${analyzed.templateId}/template.pptx`,
                configLocation: `TemplatedbasedPPT generate/templates/${analyzed.templateId}/config.json`,
                jobFolder: `TemplatedbasedPPT generate/jobs/${job.genId}`,
            },
        });
    } catch (error) {
        const info = errorResponse(error, "Template analysis failed");
        updateJob(job.genId, {
            status: "failed",
            progress: 100,
            currentStep: "Something went wrong",
            message: failureMessage(info, "Template analysis failed."),
            error: info,
        });
    } finally {
        stopSmartPptMessages();
    }
}

async function processTemplateDataJob(job, templateFile, dataFile, importIds = []) {
    let stopSmartPptMessages = () => {};
    try {
        // A registered template can be reused by templateId without uploading
        // or re-analyzing the original PPTX for every new data file.
        const registeredTemplate = !templateFile && job.templateId
            ? await getTemplateConfig(job.templateId)
            : null;
        const reusingRegisteredTemplate = Boolean(registeredTemplate);

        updateJob(job.genId, {
            status: "processing",
            progress: 5,
            currentStep: reusingRegisteredTemplate ? "Opening your template" : "Preparing your data",
            message: reusingRegisteredTemplate
                ? "We are opening your selected template and preparing your new data."
                : importIds.length
                ? "We are preparing your selected data."
                : "We are saving your template and new data.",
        });
        saveTemplatePptJobArtifacts(job.genId, {
            ...(templateFile
                ? {
                    inputBuffer: templateFile.buffer,
                    inputFileName: templateFile.originalname,
                }
                : {}),
            ...(dataFile
                ? { dataBuffer: dataFile.buffer, dataFileName: dataFile.originalname }
                : {}),
        });

        updateJob(job.genId, {
            progress: 15,
            currentStep: "Preparing your data",
            message: importIds.length
                ? "We are reading your selected data."
                : "We are preparing your new data.",
        });
        let data = job.mainVendorImportId
            ? readMainVendorImportDataRecords(job.mainVendorImportId, normalizeOwnership(job))
            : importIds.length
                ? readImportDataRecords(importIds, normalizeOwnership(job))
            : (/\.json$/i.test(dataFile.originalname)
                ? readJsonDataRecords(dataFile.buffer, dataFile.originalname)
                : readExcelDataRecords(dataFile.buffer, dataFile.originalname));
        const mediaDimensionFormat = normalizeMediaDimensionFormat(job.mediaDimensionFormat);
        if (mediaDimensionFormat) {
            data = {
                ...data,
                // This is a display format/mask, not the literal dimension for
                // every record. Keep it outside the records so generation can
                // apply it to each record's own length and width.
                mediaDimensionFormat,
            };
        }

        updateJob(job.genId, {
            progress: 30,
            currentStep: reusingRegisteredTemplate ? "Creating your presentation" : "Checking your template",
            processedMedia: 0,
            totalMedia: data.records.length,
            message: reusingRegisteredTemplate
                ? "Your template is ready. We are now creating your presentation."
                : "We are checking your template and preparing your presentation.",
        });
        const analyzed = registeredTemplate
            ? {
                templateId: job.templateId,
                config: registeredTemplate.config,
                sourceConfig: registeredTemplate.config,
                descriptor: null,
                rawAnalysis: null,
                slideMap: { slides: [], roles: {}, includedSlideNumbers: [] },
            }
            : await (async () => {
                stopSmartPptMessages = startSmartPptAnalysisMessages(job);
                return analyzeAndRegisterTemplate({
                    buffer: templateFile.buffer,
                    fileName: templateFile.originalname,
                    templateId: job.templateId,
                    apiKey: process.env.OPENAI_API_KEY,
                    model: process.env.OPENAI_MODEL,
                    dataContext: buildTemplateDataContext(data.records),
                });
            })();
        saveTemplatePptJobArtifacts(job.genId, {
            result: analyzed,
        });

        const effectiveTemplateFileName = templateFile?.originalname ||
            job.templateFileName ||
            analyzed.config?.templateFileName ||
            null;
        job.templateFileName = effectiveTemplateFileName;

        const jobDirectory = getTemplatePptJobDirectory(job.genId);
        const processingDirectory = path.join(jobDirectory, "processing");
        fs.mkdirSync(processingDirectory, { recursive: true });
        const persistedData = {
            ...data,
            records: data.records.map(({ __sourceDirectory, ...record }) => record),
        };
        fs.writeFileSync(path.join(processingDirectory, "records.json"), JSON.stringify(persistedData, null, 2), "utf8");
        fs.writeFileSync(
            path.join(processingDirectory, "metadata.json"),
            JSON.stringify({
                genId: job.genId,
                importId: data.sourceId,
                mainVendorImportId: job.mainVendorImportId || null,
                MainVendorImportID: job.mainVendorImportId || null,
                templateId: analyzed.templateId,
                templateFile: effectiveTemplateFileName,
                dataFile: dataFile?.originalname || null,
                importIds: data.importIds || [],
                mediaDimensionFormat: data.mediaDimensionFormat || null,
                metadata: normalizeOwnership(job),
                createdAt: job.createdAt,
            }, null, 2),
            "utf8"
        );

        job.templateId = analyzed.templateId;
        job.importId = data.sourceId;
        if (job.directGenerate || reusingRegisteredTemplate) {
            stopSmartPptMessages();
            stopSmartPptMessages = () => {};
            await processConfirmedTemplateDataJob(job);
            return;
        }

        const templateReview = buildTemplateReview(job, analyzed, data.records);
        updateJob(job.genId, {
            status: "template_review_required",
            progress: 70,
            message: "Your template is ready. Please review it before we create your presentation.",
            templateId: analyzed.templateId,
            importId: data.sourceId,
            templateReview,
            templatePreviewUrl: templateReview.previewUrl,
            confirmTemplateUrl: templateReview.confirmUrl,
            result: {
                templateId: analyzed.templateId,
                mainVendorImportId: job.mainVendorImportId || null,
                MainVendorImportID: job.mainVendorImportId || null,
                config: analyzed.config,
                slideMap: analyzed.slideMap,
                analysisMeta: analyzed.config?.analysisMeta || null,
                slideFamilies: analyzed.config?.slideFamilies || analyzed.descriptor?.slideFamilies || [],
                recordLayouts: analyzed.config?.recordLayouts || [],
                warnings: analyzed.config?.analysisMeta?.warnings || [],
                templateReview,
                totalRecords: data.records.length,
                inputFile: dataFile?.originalname || null,
                templateFile: effectiveTemplateFileName,
                importIds: data.importIds || [],
                metadata: normalizeOwnership(job),
                jobFolder: `TemplatedbasedPPT generate/jobs/${job.genId}`,
            },
        });
    } catch (error) {
        const info = errorResponse(error, "Template/data processing failed");
        console.error(`[TEMPLATE-PPT][${job.genId}] failed`, info);
        updateJob(job.genId, {
            status: "failed",
            progress: 100,
            currentStep: "Something went wrong",
            message: failureMessage(info, "We could not prepare your presentation."),
            error: info,
        });
    } finally {
        stopSmartPptMessages();
    }
}

async function processConfirmedTemplateDataJob(job) {
    const progressReporter = createThrottledGenerationReporter(job);
    try {
        const prepared = readPreparedTemplateData(job.genId);
        const templateId = job.templateId || prepared.metadata.templateId;
        const templateFileName = job.templateFileName || prepared.metadata.templateFile;
        updateJob(job.genId, {
            status: "processing",
            progress: 75,
            currentStep: "Creating your presentation",
            processedMedia: 0,
            totalMedia: prepared.records.length,
            message: "We are creating your presentation from the selected template.",
            templateId,
        });
        const generated = await generateFromTemplate({
            importId: prepared.metadata.importId,
            templateId,
            genId: job.genId,
            records: prepared.records,
            mediaDimensionFormat: prepared.metadata.mediaDimensionFormat || null,
            sourceDirectory: path.join(prepared.directory, "input"),
            templatePathOverride: path.join(prepared.directory, "output", "mapped-template.pptx"),
            templateFileName,
            onProgress: progressReporter.report,
        });
        updateJob(job.genId, {
            status: "completed",
            progress: 100,
            currentStep: "Your presentation is ready",
            processedMedia: prepared.records.length,
            totalMedia: prepared.records.length,
            message: "Your presentation is ready.",
            templateId,
            importId: prepared.metadata.importId,
            downloadUrl: `/api/template-ppt/${encodeURIComponent(job.genId)}/download`,
            orderJsonUrl: `/api/template-ppt/${encodeURIComponent(job.genId)}/mediaorder.json`,
            result: {
                ...generated,
                outputPath: undefined,
                downloadUrl: `/api/template-ppt/${encodeURIComponent(job.genId)}/download`,
                orderJsonUrl: `/api/template-ppt/${encodeURIComponent(job.genId)}/mediaorder.json`,
                inputFile: job.dataFileName || prepared.metadata.dataFile || null,
                templateFile: templateFileName,
                importIds: prepared.metadata.importIds || [],
                metadata: normalizeOwnership(job),
                jobFolder: `TemplatedbasedPPT generate/jobs/${job.genId}`,
            },
        });
    } catch (error) {
        const info = errorResponse(error, "Template/data processing failed");
        console.error(`[TEMPLATE-PPT][${job.genId}] confirmed generation failed`, info);
        updateJob(job.genId, {
            status: "failed",
            progress: 100,
            currentStep: "Something went wrong",
            message: failureMessage(info, "We could not create your presentation."),
            error: info,
        });
    } finally {
        progressReporter.stop();
    }
}

async function processGenerateJob(job) {
    const progressReporter = createThrottledGenerationReporter(job);
    try {
        updateJob(job.genId, {
            status: "processing",
            progress: 10,
            currentStep: "Opening your template",
            message: "We are opening your template and preparing your presentation.",
        });
        const result = await generateFromTemplate({
            importId: job.importId,
            templateId: job.templateId,
            genId: job.genId,
            templateFileName: job.templateFileName || null,
            mediaDimensionFormat: job.mediaDimensionFormat || null,
            onProgress: progressReporter.report,
        });
        updateJob(job.genId, {
            status: "completed",
            progress: 100,
            currentStep: "Your presentation is ready",
            processedMedia: result.totalRecords ?? job.totalMedia ?? 0,
            totalMedia: result.totalRecords ?? job.totalMedia ?? null,
            message: "Your presentation is ready.",
            downloadUrl: `/api/template-ppt/${encodeURIComponent(job.genId)}/download`,
            orderJsonUrl: `/api/template-ppt/${encodeURIComponent(job.genId)}/mediaorder.json`,
            result: {
                ...result,
                outputPath: undefined,
                metadata: normalizeOwnership(job),
                downloadUrl: `/api/template-ppt/${encodeURIComponent(job.genId)}/download`,
                orderJsonUrl: `/api/template-ppt/${encodeURIComponent(job.genId)}/mediaorder.json`,
                jobFolder: `TemplatedbasedPPT generate/jobs/${job.genId}`,
            },
        });
    } catch (error) {
        const info = errorResponse(error);
        updateJob(job.genId, {
            status: "failed",
            progress: 100,
            currentStep: "Something went wrong",
            message: failureMessage(info, "We could not create your presentation."),
            error: info,
        });
    } finally {
        progressReporter.stop();
    }
}

router.get("/templates", async (req, res) => {
    const templateIds = listRegisteredTemplates();
    const templates = (await Promise.all(templateIds.map(async (templateId) => {
        try {
            const registered = await getTemplateConfig(templateId);
            const directoryStat = fs.statSync(registered.directory);
            const templateStat = fs.statSync(registered.templatePath);
            const display = templateDisplayName(registered.config, templateId);
            const createdAt = (directoryStat.birthtime || directoryStat.ctime).toISOString();
            const updatedAt = templateStat.mtime.toISOString();
            const encodedId = encodeURIComponent(templateId);
            return {
                id: templateId,
                templateId,
                name: display.name,
                fileName: display.fileName,
                createdAt,
                createdAgo: formatRelativeTime(createdAt),
                updatedAt,
                updatedAgo: formatRelativeTime(updatedAt),
                updatedLabel: `Updated ${formatRelativeTime(updatedAt)}`,
                previewUrl: `/api/template-ppt/templates/${encodedId}/preview`,
                detailsUrl: `/api/template-ppt/templates/${encodedId}`,
                fileUrl: `/api/template-ppt/templates/${encodedId}/file`,
            };
        } catch (error) {
            console.warn(`[TEMPLATE-PPT] Skipping invalid registered template ${templateId}: ${error.message}`);
            return null;
        }
    }))).filter(Boolean);

    return res.json({
        success: true,
        // Preserve the existing templates field as a string ID list.
        templates: templateIds,
        templateDetails: templates,
        templateIds,
        storageRoot: "TemplatedbasedPPT generate",
    });
});

router.get("/templates/:templateId", async (req, res) => {
    try {
        const registered = await getTemplateConfig(req.params.templateId);
        return res.json({ success: true, templateId: req.params.templateId, config: registered.config });
    } catch (error) {
        return res.status(404).json({ success: false, error: errorResponse(error, "Template not found") });
    }
});

router.get("/templates/:templateId/file", async (req, res) => {
    try {
        const registered = await getTemplateConfig(req.params.templateId);
        return res.download(registered.templatePath, `${req.params.templateId}-mapped.pptx`);
    } catch (error) {
        return res.status(404).json({ success: false, error: errorResponse(error, "Template not found") });
    }
});

router.get("/templates/:templateId/preview", async (req, res) => {
    try {
        const previewPath = await getTemplatePreviewPath(req.params.templateId);
        res.setHeader("Cache-Control", "public, max-age=300");
        return res.sendFile(previewPath);
    } catch (error) {
        return res.status(404).json({ success: false, error: errorResponse(error, "Template preview not found") });
    }
});

router.post("/analyze", upload.single("template"), (req, res) => {
    if (!req.file) {
        return res.status(400).json({ success: false, error: { code: "TEMPLATE_REQUIRED", message: "Upload a .pptx file in the template field." } });
    }
    const job = createJob("template-analysis", {
        templateId: req.body?.templateId || null,
        fileName: req.file.originalname,
        ...normalizeOwnership(req.body),
    });
    saveTemplatePptJobArtifacts(job.genId, {
        inputBuffer: req.file.buffer,
        inputFileName: req.file.originalname,
    });
    void processAnalyzeJob(job, req.file);
    return res.status(202).json({
        success: true,
        genId: job.genId,
        generationId: job.genId,
        status: job.status,
        statusUrl: `/api/template-ppt/${encodeURIComponent(job.genId)}/status`,
        eventsUrl: `/api/template-ppt/${encodeURIComponent(job.genId)}/events`,
        message: "Template analysis started.",
    });
});

const processUpload = multer({
    storage: multer.memoryStorage(),
    limits: { fileSize: 100 * 1024 * 1024, files: 2 },
});

function firstUploadedFile(files, names) {
    for (const name of names) {
        if (Array.isArray(files?.[name]) && files[name][0]) return files[name][0];
    }
    return null;
}

function parseImportIds(value) {
    if (Array.isArray(value)) return [...new Set(value.map((item) => safeText(item).trim()).filter(Boolean))];
    const text = safeText(value).trim();
    if (!text) return [];
    try {
        const parsed = JSON.parse(text);
        if (Array.isArray(parsed)) return parseImportIds(parsed);
    } catch {
        // Support comma-separated Import IDs as a simple fallback.
    }
    return [...new Set(text.split(",").map((item) => item.trim()).filter(Boolean))];
}

router.post(
    "/process",
    processUpload.fields([
        { name: "template", maxCount: 1 },
        { name: "data", maxCount: 1 },
        { name: "json", maxCount: 1 },
        { name: "excel", maxCount: 1 },
    ]),
    (req, res) => {
        const templateFile = firstUploadedFile(req.files, ["template"]);
        const dataFile = firstUploadedFile(req.files, ["data", "json", "excel"]);
        const importIds = parseImportIds(req.body?.importIds);
        const mainVendorImportId = readMainVendorImportId(req.body);
        const templateId = safeText(req.body?.templateId).trim() || null;
        let mediaDimensionFormat;
        try {
            mediaDimensionFormat = normalizeMediaDimensionFormat(
                req.body?.mediaDimensionFormat ?? req.body?.meidaDimensionFormat
            );
        } catch (error) {
            const info = errorResponse(error, "Invalid media dimension format");
            return res.status(400).json({ success: false, error: info });
        }
        if ((!templateFile && !templateId) || (!dataFile && !importIds.length && !mainVendorImportId)) {
            return res.status(400).json({
                success: false,
                error: {
                    code: "INPUT_REQUIRED",
                    message: "Provide a template file or an existing templateId, and either a data file, Import IDs, or a MainVendorImportID.",
                },
            });
        }
        const job = createJob("template-data-ppt", {
            templateId,
            templateFileName: templateFile?.originalname || req.body?.templateFileName || null,
            dataFileName: dataFile?.originalname || null,
            importIds,
            mainVendorImportId,
            mediaDimensionFormat,
            directGenerate: parseBoolean(
                req.body?.directGenerate ??
                req.body?.skipTemplateReview ??
                req.body?.autoGenerate
            ),
            ...normalizeOwnership(req.body),
        });
        console.log(
            "[TEMPLATE-PPT][" + job.genId + "] received template=" +
            (templateFile?.originalname || `registered:${templateId}`) +
            " data=" + (dataFile?.originalname || "selected-imports") +
            " imports=" + importIds.join(",") +
            " mainVendorImportId=" + (mainVendorImportId || "")
        );
        void processTemplateDataJob(job, templateFile, dataFile, importIds);
        return res.status(202).json({
            success: true,
            genId: job.genId,
            generationId: job.genId,
            status: job.status,
            statusUrl: `/api/template-ppt/${encodeURIComponent(job.genId)}/status`,
            eventsUrl: `/api/template-ppt/${encodeURIComponent(job.genId)}/events`,
            message: "Your presentation request has been received.",
        });
    }
);

function generateHandler(req, res) {
    const importId = req.params.importId || req.body?.importId;
    const templateId = req.body?.templateId || req.params.templateId;
    if (!importId || !templateId) {
        return res.status(400).json({ success: false, error: { code: "INVALID_REQUEST", message: "importId and templateId are required." } });
    }
    const job = createJob("ppt-generation", {
        importId,
        templateId,
        ...normalizeOwnership(req.body),
    });
    void processGenerateJob(job);
    return res.status(202).json({
        success: true,
        genId: job.genId,
        generationId: job.genId,
        status: job.status,
        statusUrl: `/api/template-ppt/${encodeURIComponent(job.genId)}/status`,
        eventsUrl: `/api/template-ppt/${encodeURIComponent(job.genId)}/events`,
        message: "We are starting your presentation.",
    });
}

router.post("/generate", generateHandler);
router.post("/:importId/generate-ppt", generateHandler);

router.get("/:genId/template-preview", (req, res) => {
    const job = getJobForAction(req.params.genId);
    if (!job || !["template-analysis", "template-data-ppt"].includes(job.type)) {
        return res.status(404).json({
            success: false,
            error: { code: "TEMPLATE_PREVIEW_NOT_FOUND", message: "Template preview was not found." },
        });
    }
    const directory = getTemplatePptJobDirectory(req.params.genId);
    const previewPath = directory ? path.join(directory, "output", "mapped-template.pptx") : null;
    if (!previewPath || !fs.existsSync(previewPath)) {
        return res.status(404).json({
            success: false,
            error: { code: "TEMPLATE_PREVIEW_NOT_FOUND", message: "Template preview is not ready." },
        });
    }
    return res.download(previewPath, `${job.templateId || "template"}-preview.pptx`);
});

router.post("/:genId/confirm-template", (req, res) => {
    const job = getJobForAction(req.params.genId);
    if (!job) {
        return res.status(404).json({ success: false, error: { code: "GENERATION_NOT_FOUND", message: "Generation job was not found." } });
    }
    if (job.type !== "template-data-ppt") {
        return res.status(400).json({ success: false, error: { code: "TEMPLATE_CONFIRMATION_INVALID", message: "This request cannot start presentation creation." } });
    }
    if (job.status !== "template_review_required") {
        return res.status(409).json({
            success: false,
            error: {
                code: "TEMPLATE_CONFIRMATION_INVALID",
                message: `Template cannot be confirmed while the job is ${job.status}.`,
            },
        });
    }

    updateJob(job.genId, {
        status: "processing",
        progress: 72,
            message: "Your template is confirmed. We are creating your presentation.",
    });
    void processConfirmedTemplateDataJob(job);
    return res.status(202).json({
        success: true,
        genId: job.genId,
        generationId: job.genId,
        status: job.status,
        statusUrl: `/api/template-ppt/${encodeURIComponent(job.genId)}/status`,
        eventsUrl: `/api/template-ppt/${encodeURIComponent(job.genId)}/events`,
        message: "We are creating your presentation.",
    });
});

router.get("/:genId/status", (req, res, next) => {
    cleanupJobs();
    const job = jobs.get(req.params.genId);
    const status = job ? statusPayload(job) : readStoredJob(req.params.genId);
    if (!status) return next();
    return res.json(status);
});

router.get("/:genId/events", (req, res, next) => {
    const job = jobs.get(req.params.genId);
    const status = job ? statusPayload(job) : readStoredJob(req.params.genId);
    if (!status) return next();

    res.status(200);
    res.setHeader("Content-Type", "text/event-stream; charset=utf-8");
    res.setHeader("Cache-Control", "no-cache, no-transform");
    res.setHeader("Connection", "keep-alive");
    res.setHeader("X-Accel-Buffering", "no");
    res.flushHeaders();
    sendSse(res, status);

    if (!job || isTerminal(job.status)) return res.end();

    job.clients.add(res);
    const heartbeat = setInterval(() => sendSse(res, statusPayload(job), "heartbeat"), 15000);
    const cleanup = () => {
        clearInterval(heartbeat);
        job.clients.delete(res);
    };
    req.once("close", cleanup);
    res.once("close", cleanup);
    return undefined;
});

router.get("/:genId/download", (req, res) => {
    const job = jobs.get(req.params.genId) || readStoredJob(req.params.genId);
    if (!job || job.status !== "completed" || !["ppt-generation", "template-data-ppt"].includes(job.type)) {
        return res.status(404).json({ success: false, error: { code: "PPT_NOT_FOUND", message: "Generated PPT is not ready." } });
    }
    const filePath = getGeneratedPath(req.params.genId, job.importId, job.templateId);
    if (!filePath) return res.status(404).json({ success: false, error: { code: "PPT_NOT_FOUND", message: "Generated PPT file was not found." } });
    return res.download(filePath, path.basename(filePath));
});

router.get("/:genId/mediaorder.json", (req, res) => {
    const job = jobs.get(req.params.genId) || readStoredJob(req.params.genId);
    if (!job || job.status !== "completed" || !["ppt-generation", "template-data-ppt"].includes(job.type)) {
        return res.status(404).json({
            success: false,
            error: { code: "MEDIA_ORDER_NOT_FOUND", message: "Media order JSON is not ready." },
        });
    }
    const directory = getTemplatePptJobDirectory(req.params.genId);
    const filePath = directory ? path.join(directory, "output", "mediaorder.json") : null;
    if (!filePath || !fs.existsSync(filePath)) {
        return res.status(404).json({
            success: false,
            error: { code: "MEDIA_ORDER_NOT_FOUND", message: "Media order JSON file was not found." },
        });
    }
    try {
        const mediaOrder = JSON.parse(fs.readFileSync(filePath, "utf8"));
        return res.json(mediaOrder);
    } catch (error) {
        return res.status(500).json({
            success: false,
            error: { code: "MEDIA_ORDER_INVALID", message: "Media order JSON could not be read." },
        });
    }
});

export default router;

