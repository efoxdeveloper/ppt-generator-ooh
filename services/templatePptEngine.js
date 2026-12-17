import axios from "axios";
import { createHash } from "crypto";
import fs from "fs";
import path from "path";
import { fileURLToPath } from "url";
import JSZip from "jszip";
import PptxGenJS from "pptxgenjs";
import sharp from "sharp";
import * as XLSX from "xlsx";
import { createRequestTempDirectory } from "./tempDirectory.js";
import {
    Automizer,
    modify,
    ModifyImageHelper,
} from "pptx-automizer";

const ROOT_DIR = path.join(path.dirname(fileURLToPath(import.meta.url)), "..");
export const TEMPLATE_PPT_BASE_DIR = path.join(ROOT_DIR, "TemplatedbasedPPT generate");
const TEMPLATE_REGISTRY_DIR = path.join(TEMPLATE_PPT_BASE_DIR, "templates");
const TEMPLATE_PPT_JOBS_DIR = path.join(TEMPLATE_PPT_BASE_DIR, "jobs");
const IMPORTS_DIR = path.join(ROOT_DIR, "imports");
const OPENAI_RESPONSES_URL = "https://api.openai.com/v1/responses";
const MAX_TEMPLATE_SLIDES = 510;
const MAX_IMAGE_BYTES = 20 * 1024 * 1024;
const IMAGE_MAX_WIDTH = 1920;
const IMAGE_MAX_HEIGHT = 1080;
const DEFAULT_IMAGE_BASE_URL = "https://beta.api.weboohsuite.efoxtechnologies.com";
const TEMPLATE_GROUP_FIELDS = ["state", "district", "city", "mediaType", "genre"];

function safeText(value) {
    return value === null || value === undefined ? "" : String(value);
}

function safeFileName(value, fallback) {
    const name = path.basename(safeText(value || fallback)).replace(/[^a-zA-Z0-9._-]/g, "_");
    return name || fallback;
}

function slugify(value, fallback = "vendor-template") {
    const slug = safeText(value)
        .trim()
        .toLowerCase()
        .replace(/[^a-z0-9]+/g, "-")
        .replace(/^-+|-+$/g, "");
    return slug || fallback;
}

function isSafeId(value) {
    return /^[a-z0-9][a-z0-9_-]{0,99}$/i.test(safeText(value));
}

function isSafeOutputId(value) {
    return /^[a-zA-Z0-9][a-zA-Z0-9_-]{0,99}$/.test(safeText(value));
}

function ensureDirectory(directory) {
    fs.mkdirSync(directory, { recursive: true });
}

function getNextTemplateId(baseId) {
    let candidate = baseId;
    let version = 2;

    while (fs.existsSync(path.join(TEMPLATE_REGISTRY_DIR, candidate))) {
        candidate = `${baseId}-v${version}`;
        version += 1;
    }

    return candidate;
}

function xmlEscape(value) {
    return safeText(value)
        .replace(/&/g, "&amp;")
        .replace(/</g, "&lt;")
        .replace(/>/g, "&gt;")
        .replace(/"/g, "&quot;")
        .replace(/'/g, "&apos;");
}

function xmlDecode(value) {
    return safeText(value)
        .replace(/&lt;/g, "<")
        .replace(/&gt;/g, ">")
        .replace(/&quot;/g, '"')
        .replace(/&apos;/g, "'")
        .replace(/&amp;/g, "&");
}

function xmlAttribute(tag, attributeName) {
    const escapedName = attributeName.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
    return tag.match(new RegExp(`${escapedName}="([^"]*)"`))?.[1] || null;
}

function replaceXmlAttribute(tag, attributeName, value) {
    const escapedName = attributeName.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
    return tag.replace(
        new RegExp(`(${escapedName}=")[^"]*(")`),
        `$1${xmlEscape(value)}$2`
    );
}

function getSlideNumber(fileName) {
    return Number(fileName.match(/slide(\d+)\.xml$/i)?.[1] || 0);
}

function getShapeName(block) {
    const name = block.match(/<p:cNvPr\b[^>]*\bname="([^"]+)"/i)?.[1];
    return name ? xmlDecode(name) : null;
}

function getShapeText(block) {
    return [...block.matchAll(/<a:t\b[^>]*>([\s\S]*?)<\/a:t>/gi)]
        .map((match) => xmlDecode(match[1]))
        .join("")
        .replace(/\s+/g, " ")
        .trim();
}

function getShapePosition(block) {
    const transform = block.match(/<a:xfrm\b[\s\S]*?<a:off\b([^>]*)\/>[\s\S]*?<a:ext\b([^>]*)\/>/i);
    if (!transform) return null;

    const read = (attributes, name) => Number(xmlAttribute(attributes, name) || 0);
    return {
        x: read(transform[1], "x"),
        y: read(transform[1], "y"),
        cx: read(transform[2], "cx"),
        cy: read(transform[2], "cy"),
    };
}

function getShapeKind(block, elementName = "sp") {
    if (elementName === "cxnSp") return "connector";
    if (elementName === "graphicFrame") return "graphic-frame";
    return block.match(/<a:prstGeom\b[^>]*\bprst="([^"]+)"/i)?.[1]
        || (/<a:custGeom\b/i.test(block) ? "custom" : "shape");
}

function normalizedPosition(position, slideSizeEmu) {
    const width = Number(slideSizeEmu?.width || 0) || 1;
    const height = Number(slideSizeEmu?.height || 0) || 1;
    return {
        x: Number(position?.x || 0) / width,
        y: Number(position?.y || 0) / height,
        width: Number(position?.cx || 0) / width,
        height: Number(position?.cy || 0) / height,
    };
}

function approximatelyEqual(first, second, tolerance = 0.01) {
    return Math.abs(Number(first || 0) - Number(second || 0)) <= tolerance;
}

function approximatelyEqualGeometry(first, second, tolerance = 0.01) {
    if (!first || !second) return false;
    return ["x", "y", "width", "height"].every((key) =>
        approximatelyEqual(first[key], second[key], tolerance)
    );
}

function normalizedGeometrySignature(items, slideSizeEmu) {
    return (items || [])
        .filter((item) => item.position)
        .map((item) => normalizedPosition(item.position, slideSizeEmu))
        .sort((first, second) =>
            (first.x - second.x) || (first.y - second.y) ||
            (first.width - second.width) || (first.height - second.height)
        )
        .map((item) => [item.x, item.y, item.width, item.height]
            .map((value) => Math.round(value * 1000) / 1000)
            .join(","))
        .join("|");
}

function buildSlideFingerprint(slide, slideSizeEmu) {
    const textShapes = slide.textShapes || [];
    const pictures = slide.pictures || [];
    const drawingShapes = slide.drawingShapes || [];
    const largePictureCount = pictures.filter((picture) => {
        const position = normalizedPosition(picture.position, slideSizeEmu);
        return position.width * position.height >= 0.2;
    }).length;
    const textPatterns = textShapes
        .map((shape) => normalizeComparableText(shape.text)
            .replace(/[0-9]+/g, "#")
            .replace(/#+/g, "#"))
        .filter(Boolean);
    return {
        slideNumber: slide.slideNumber,
        textShapeCount: textShapes.length,
        pictureCount: pictures.length,
        drawingCount: drawingShapes.length,
        groupedShapeCount: Number(slide.groupedShapeCount || 0),
        graphicFrameCount: (slide.drawingShapes || []).filter((shape) => shape.kind === "graphic-frame").length,
        largePictureCount,
        smallPictureCount: Math.max(0, pictures.length - largePictureCount),
        textPatterns,
        normalizedGeometrySignature: [
            normalizedGeometrySignature(textShapes, slideSizeEmu),
            normalizedGeometrySignature(pictures, slideSizeEmu),
            normalizedGeometrySignature(drawingShapes, slideSizeEmu),
        ].join("||"),
        textPositions: textShapes.map((shape) => normalizedPosition(shape.position, slideSizeEmu)),
        picturePositions: pictures.map((shape) => normalizedPosition(shape.position, slideSizeEmu)),
    };
}

function compareSlideFingerprints(first, second, tolerance = 0.01) {
    if (!first || !second) return 0;
    const checks = [
        first.textShapeCount === second.textShapeCount,
        first.pictureCount === second.pictureCount,
        first.drawingCount === second.drawingCount,
        first.groupedShapeCount === second.groupedShapeCount,
        first.largePictureCount === second.largePictureCount,
        first.textPositions.length === second.textPositions.length &&
            first.textPositions.every((position, index) => approximatelyEqualGeometry(position, second.textPositions[index], tolerance)),
        first.picturePositions.length === second.picturePositions.length &&
            first.picturePositions.every((position, index) => approximatelyEqualGeometry(position, second.picturePositions[index], tolerance)),
    ];
    return checks.filter(Boolean).length / checks.length;
}

function clusterSlideFamilies(descriptor, tolerance = 0.01) {
    const families = [];
    for (const slide of descriptor?.slides || []) {
        const fingerprint = slide.fingerprint || buildSlideFingerprint(slide, descriptor.slideSizeEmu);
        const family = families.find((candidate) =>
            compareSlideFingerprints(candidate.fingerprint, fingerprint, tolerance) >= 0.8
        );
        if (family) family.slides.push(slide.slideNumber);
        else families.push({
            id: `family-${families.length + 1}`,
            slides: [slide.slideNumber],
            representativeSlide: slide.slideNumber,
            fingerprint,
        });
    }
    return families;
}

function extractNamedDrawingShapes(xml) {
    const shapes = [];
    for (const elementName of ["sp", "cxnSp", "graphicFrame"]) {
        const pattern = new RegExp(`<p:${elementName}\\b[\\s\\S]*?<\\/p:${elementName}>`, "gi");
        for (const match of xml.matchAll(pattern)) {
            const block = match[0];
            const shapeName = getShapeName(block);
            if (!shapeName) continue;
            shapes.push({
                shapeName,
                kind: getShapeKind(block, elementName),
                text: getShapeText(block),
                position: getShapePosition(block),
            });
        }
    }
    return shapes;
}

function extractSlideDescriptor(xml, slideNumber) {
    const textShapes = [...xml.matchAll(/<p:sp\b[\s\S]*?<\/p:sp>/gi)].map((match) => match[0])
        .map((block) => ({
            shapeName: getShapeName(block),
            text: getShapeText(block),
            position: getShapePosition(block),
        }))
        .filter((shape) => shape.shapeName);
    const pictures = [...xml.matchAll(/<p:pic\b[\s\S]*?<\/p:pic>/gi)].map((match) => match[0])
        .map((block) => ({
            shapeName: getShapeName(block),
            position: getShapePosition(block),
            relationshipId: block.match(/<a:blip\b[^>]*\br:embed="([^"]+)"/i)?.[1] || null,
        }))
        .filter((shape) => shape.shapeName);
    const drawingShapes = extractNamedDrawingShapes(xml);

    return {
        slideNumber,
        text: textShapes.map((shape) => shape.text).filter(Boolean).join(" "),
        textShapes,
        drawingShapes,
        groupedShapeCount: (xml.match(/<p:grpSp\b/gi) || []).length,
        pictures,
    };
}

async function enrichPictureRelationships(zip, slide) {
    const relsFile = zip.file(`ppt/slides/_rels/slide${slide.slideNumber}.xml.rels`);
    if (!relsFile || !slide.pictures?.length) return;
    const relationshipsXml = await relsFile.async("string");
    const relationships = new Map();
    for (const relationship of relationshipsXml.match(/<Relationship\b[^>]*>/g) || []) {
        const id = xmlAttribute(relationship, "Id");
        const target = xmlAttribute(relationship, "Target");
        if (id && target) relationships.set(id, target);
    }
    for (const picture of slide.pictures) {
        const target = relationships.get(picture.relationshipId) || null;
        const mediaPath = target
            ? path.posix.normalize(path.posix.join("ppt/slides", target)).replace(/^\/+/, "")
            : null;
        let mediaHash = null;
        if (mediaPath && zip.file(mediaPath)) {
            const mediaBuffer = await zip.file(mediaPath).async("nodebuffer");
            mediaHash = createHash("sha256").update(mediaBuffer).digest("hex");
        }
        picture.mediaTarget = mediaPath;
        picture.mediaHash = mediaHash;
    }
}

function positionKey(position) {
    if (!position) return "missing-position";
    return [position.x, position.y, position.cx, position.cy].join(":");
}

function drawingGeometryKey(shape) {
    return [shape.kind || "shape", shape.position?.cx || 0, shape.position?.cy || 0].join(":");
}

function detectVariableMarkerShapeNames(descriptor, config) {
    const recordSlideNumber = Number(config.record?.slideNumber);
    const recordSlide = descriptor.slides.find((slide) => slide.slideNumber === recordSlideNumber);
    if (!recordSlide || !Array.isArray(recordSlide.drawingShapes)) return [];

    const excludedSlides = new Set([
        config.cover?.enabled ? Number(config.cover.slideNumber) : null,
        config.grouping?.enabled ? Number(config.grouping.dividerSlide) : null,
    ].filter((slideNumber) => Number.isInteger(slideNumber)));
    const bindingNames = new Set(
        (config.record?.textBindings || []).map((binding) => safeText(binding.shapeName).trim()).filter(Boolean)
    );

    // A media slide uses the same mapped text shape as the selected record
    // slide and contains at least one picture. This excludes cover/divider
    // slides while still supporting templates with multiple pictures.
    const mediaSlides = descriptor.slides.filter((slide) => {
        if (excludedSlides.has(slide.slideNumber) || !slide.pictures?.length) return false;
        if (slide.slideNumber === recordSlideNumber) return true;
        return slide.textShapes?.some((shape) => bindingNames.has(shape.shapeName));
    });
    if (mediaSlides.length < 2) return [];

    const variableNames = new Set();
    for (const shape of recordSlide.drawingShapes.filter((item) => !item.text && item.position)) {
        const sourcePosition = normalizedPosition(shape.position, descriptor.slideSizeEmu);
        const matchingShapes = mediaSlides.flatMap((slide) =>
            (slide.drawingShapes || [])
                .filter((candidate) => !candidate.text && candidate.position &&
                    (candidate.kind || "shape") === (shape.kind || "shape") &&
                    approximatelyEqualGeometry(
                        normalizedPosition(candidate.position, descriptor.slideSizeEmu),
                        sourcePosition,
                        0.01
                    ))
                .map((candidate) => ({ ...candidate, slideNumber: slide.slideNumber }))
        );
        const slideCoverage = new Set(matchingShapes.map((item) => item.slideNumber)).size;
        const positions = matchingShapes.map((item) => normalizedPosition(item.position, descriptor.slideSizeEmu));
        const moved = positions.some((position) => !approximatelyEqualGeometry(position, sourcePosition, 0.01));
        const area = sourcePosition.width * sourcePosition.height;
        const mainPicture = (recordSlide.pictures || [])
            .map((picture) => normalizedPosition(picture.position, descriptor.slideSizeEmu))
            .sort((first, second) => (second.width * second.height) - (first.width * first.height))[0];
        const overlapsMainPicture = mainPicture &&
            sourcePosition.x < mainPicture.x + mainPicture.width &&
            sourcePosition.x + sourcePosition.width > mainPicture.x &&
            sourcePosition.y < mainPicture.y + mainPicture.height &&
            sourcePosition.y + sourcePosition.height > mainPicture.y;
        const score =
            (slideCoverage < mediaSlides.length ? 2 : 0) +
            (moved ? 2 : 0) +
            (overlapsMainPicture ? 1 : 0) +
            (area < 0.3 ? 1 : 0) +
            (["connector", "line"].includes(shape.kind) ? 1 : 0);

        // Preserve uncertain drawings. Only remove a shape when several
        // structural signals agree that it is a variable media-position marker.
        if (score >= 3) {
            variableNames.add(shape.shapeName);
        }
    }
    return [...variableNames];
}

export async function inspectTemplateBuffer(buffer) {
    const zip = await JSZip.loadAsync(buffer);
    const presentationFile = zip.file("ppt/presentation.xml");
    if (!presentationFile) throw new Error("TEMPLATE_INVALID: presentation.xml is missing.");

    const presentationXml = await presentationFile.async("string");
    const sizeMatch = presentationXml.match(/<p:sldSz\b[^>]*cx="(\d+)"[^>]*cy="(\d+)"/i);
    const slideFiles = Object.keys(zip.files)
        .filter((fileName) => /^ppt\/slides\/slide\d+\.xml$/i.test(fileName))
        .sort((a, b) => getSlideNumber(a) - getSlideNumber(b));

    if (slideFiles.length === 0) throw new Error("TEMPLATE_INVALID: no slides were found.");
    if (slideFiles.length > MAX_TEMPLATE_SLIDES) {
        throw new Error(`TEMPLATE_INVALID: templates cannot exceed ${MAX_TEMPLATE_SLIDES} slides.`);
    }

    const slides = [];
    for (const slideFile of slideFiles) {
        slides.push(
            extractSlideDescriptor(
                await zip.file(slideFile).async("string"),
                getSlideNumber(slideFile)
            )
        );
    }

    const slideSizeEmu = sizeMatch ? { width: Number(sizeMatch[1]), height: Number(sizeMatch[2]) } : null;
    for (const slide of slides) {
        await enrichPictureRelationships(zip, slide);
        slide.fingerprint = buildSlideFingerprint(slide, slideSizeEmu);
    }

    return {
        slideSizeEmu,
        slideCount: slides.length,
        slides,
        slideFamilies: clusterSlideFamilies({ slideSizeEmu, slides }),
    };
}

function slideReviewDescription(role, config, staticSlide) {
    if (role === "cover") return "Opening cover slide preserved before generated content.";
    if (role === "group-divider") {
        return `Divider slide repeated for each group using ${config.grouping.field}.`;
    }
    if (role === "media-record") return "Media record slide repeated for each data record.";
    if (role === "static-closing") return "Static thank-you or closing slide preserved after generated content.";
    if (staticSlide?.placement === "before-content") return "Static introduction slide preserved before generated content.";
    return "This slide is not selected for the generated presentation.";
}

function legacyRecordToLayout(record = {}, id = "default") {
    const imageShape = record.imageShape === null || record.imageShape === undefined
        ? null
        : safeText(record.imageShape).trim();
    return {
        id,
        representativeSlide: Number(record.slideNumber),
        memberSlides: [Number(record.slideNumber)],
        kind: "media-record",
        isDefault: true,
        conditions: {},
        textBindings: Array.isArray(record.textBindings) ? record.textBindings : [],
        imageBindings: imageShape
            ? [{
                shapeName: imageShape,
                shapeNameIdx: Number.isInteger(Number(record.imageShapeIndex)) ? Number(record.imageShapeIndex) : 0,
                sourceIndex: 0,
                fit: record.imageFit === "contain" ? "contain" : "cover",
            }]
            : [],
        markerShapes: Array.isArray(record.markerShapes) ? record.markerShapes : [],
        groupDividerSlide: null,
    };
}

function normalizeRecordLayout(layout, index = 0) {
    const imageBindings = Array.isArray(layout?.imageBindings)
        ? layout.imageBindings.map((binding) => ({
            shapeName: safeText(binding?.shapeName).trim(),
            shapeNameIdx: Number.isInteger(Number(binding?.shapeNameIdx)) ? Number(binding.shapeNameIdx) : 0,
            sourceIndex: Number.isInteger(Number(binding?.sourceIndex)) ? Number(binding.sourceIndex) : 0,
            fit: binding?.fit === "contain" ? "contain" : "cover",
        })).filter((binding) => binding.shapeName)
        : [];
    const representativeSlide = Number(layout?.representativeSlide ?? layout?.slideNumber);
    return {
        id: safeText(layout?.id).trim() || `layout-${index + 1}`,
        representativeSlide,
        memberSlides: [...new Set((Array.isArray(layout?.memberSlides) ? layout.memberSlides : [representativeSlide])
            .map(Number).filter(Number.isInteger))],
        kind: safeText(layout?.kind).trim() || "media-record",
        isDefault: Boolean(layout?.isDefault),
        conditions: layout?.conditions && typeof layout.conditions === "object" ? { ...layout.conditions } : {},
        textBindings: Array.isArray(layout?.textBindings) ? layout.textBindings : [],
        imageBindings,
        markerShapes: Array.isArray(layout?.markerShapes) ? layout.markerShapes : [],
        groupDividerSlide: Number.isInteger(Number(layout?.groupDividerSlide))
            ? Number(layout.groupDividerSlide)
            : null,
    };
}

function upgradeTemplateConfig(input = {}) {
    const config = input && typeof input === "object" ? input : {};
    const legacyRecord = config.record || {};
    const sourceLayouts = Array.isArray(config.recordLayouts) && config.recordLayouts.length
        ? config.recordLayouts
        : [legacyRecordToLayout(legacyRecord)];
    const recordLayouts = sourceLayouts
        .map(normalizeRecordLayout)
        .filter((layout) => Number.isInteger(layout.representativeSlide));
    if (!recordLayouts.length) {
        throw new Error("TEMPLATE_CONFIG_INVALID: no record layouts were configured.");
    }
    if (!recordLayouts.some((layout) => layout.isDefault)) recordLayouts[0].isDefault = true;
    const defaultLayout = recordLayouts.find((layout) => layout.isDefault) || recordLayouts[0];
    const groupingLevels = Array.isArray(config.groupingLevels) && config.groupingLevels.length
        ? config.groupingLevels
        : config.grouping?.enabled
            ? [{
                id: "default",
                field: config.grouping.field,
                representativeSlide: Number(config.grouping.dividerSlide),
                titleShape: config.grouping.titleShape,
                fallback: config.grouping.fallback,
            }]
            : [];
    const record = {
        ...legacyRecord,
        slideNumber: defaultLayout.representativeSlide,
        textBindings: defaultLayout.textBindings,
        imageShape: defaultLayout.imageBindings[0]?.shapeName || null,
        imageShapeIndex: defaultLayout.imageBindings[0]?.shapeNameIdx || 0,
        imageMode: "first",
        imageFit: defaultLayout.imageBindings[0]?.fit || "cover",
        markerShapes: defaultLayout.markerShapes,
    };
    return {
        ...config,
        version: 4,
        record,
        recordLayouts,
        groupingLevels,
    };
}

function getRecordLayouts(config) {
    return upgradeTemplateConfig(config).recordLayouts;
}

export function buildTemplateSlideMap(descriptor, config) {
    config = upgradeTemplateConfig(config);
    const slides = Array.isArray(descriptor?.slides) ? descriptor.slides : [];
    const staticSlides = new Map(
        (Array.isArray(config?.staticSlides) ? config.staticSlides : [])
            .map((item) => [Number(item.slideNumber), item])
    );
    const roleBySlide = new Map();
    if (config?.cover?.enabled && Number.isInteger(Number(config.cover.slideNumber))) {
        roleBySlide.set(Number(config.cover.slideNumber), "cover");
    }
    if (config?.grouping?.enabled && Number.isInteger(Number(config.grouping.dividerSlide))) {
        roleBySlide.set(Number(config.grouping.dividerSlide), "group-divider");
    }
    for (const level of config.groupingLevels || []) {
        if (Number.isInteger(Number(level.representativeSlide))) {
            roleBySlide.set(Number(level.representativeSlide), "group-divider");
        }
    }
    if (Number.isInteger(Number(config?.record?.slideNumber))) {
        roleBySlide.set(Number(config.record.slideNumber), "media-record");
    }
    for (const layout of config.recordLayouts || []) {
        if (Number.isInteger(Number(layout.representativeSlide))) {
            roleBySlide.set(Number(layout.representativeSlide), "media-record");
        }
    }
    for (const [slideNumber, staticSlide] of staticSlides) {
        if (roleBySlide.has(slideNumber)) continue;
        roleBySlide.set(
            slideNumber,
            staticSlide.placement === "after-content" ? "static-closing" : "static-introduction"
        );
    }

    const slideReview = slides.map((slide) => {
        const slideNumber = Number(slide.slideNumber);
        const role = roleBySlide.get(slideNumber) || "unmapped";
        const staticSlide = staticSlides.get(slideNumber) || null;
        const includedInTemplate = role !== "unmapped";
        const label = role === "cover"
            ? "Cover slide"
            : role === "group-divider"
                ? `Group by ${config.grouping.field}`
                : role === "media-record"
                    ? "Media slide"
                    : role === "static-closing"
                        ? "Thank-you / closing slide"
                        : role === "static-introduction"
                            ? "Introduction / static slide"
                            : "Unmapped slide";
        return {
            slideNumber,
            role,
            label,
            description: slideReviewDescription(role, config, staticSlide),
            includedInTemplate,
            placement: staticSlide?.placement || null,
            textPreview: safeText(slide.text).trim().slice(0, 180),
            pictureCount: Array.isArray(slide.pictures) ? slide.pictures.length : 0,
            textShapeNames: (slide.textShapes || []).map((shape) => shape.shapeName).filter(Boolean),
        };
    });

    return {
        templateSlideCount: Number(descriptor?.slideCount || slideReview.length),
        includedSlideNumbers: slideReview
            .filter((slide) => slide.includedInTemplate)
            .map((slide) => slide.slideNumber),
        slides: slideReview,
        roles: {
            cover: config?.cover?.enabled ? {
                slideNumber: Number(config.cover.slideNumber),
                label: "Cover slide",
            } : null,
            grouping: config?.grouping?.enabled ? {
                slideNumber: Number(config.grouping.dividerSlide),
                field: config.grouping.field,
                label: `Group by ${config.grouping.field}`,
            } : null,
            record: {
                slideNumber: Number(config?.record?.slideNumber),
                label: "Media slide",
            },
            recordLayouts: (config.recordLayouts || []).map((layout) => ({
                id: layout.id,
                representativeSlide: layout.representativeSlide,
                memberSlides: layout.memberSlides || [],
                conditions: layout.conditions || {},
                label: "Media slide layout",
            })),
            groupingLevels: (config.groupingLevels || []).map((level) => ({
                id: level.id,
                field: level.field,
                representativeSlide: level.representativeSlide,
                label: `Group by ${level.field || "field"}`,
            })),
            static: [...staticSlides.entries()].map(([slideNumber, staticSlide]) => ({
                slideNumber,
                placement: staticSlide.placement,
                label: staticSlide.placement === "after-content"
                    ? "Thank-you / closing slide"
                    : "Introduction / static slide",
            })),
        },
    };
}

function extractResponseText(responseData) {
    if (typeof responseData?.output_text === "string") return responseData.output_text;
    return (responseData?.output || [])
        .flatMap((item) => item.content || [])
        .filter((content) => content.type === "output_text")
        .map((content) => content.text || "")
        .join("\n")
        .trim();
}

const templateAnalysisSchema = {
    type: "object",
    additionalProperties: false,
    properties: {
        cover: {
            type: "object",
            additionalProperties: false,
            properties: {
                enabled: { type: "boolean" },
                slideNumber: { anyOf: [{ type: "integer" }, { type: "null" }] },
                confidence: { type: "number" },
                evidenceCodes: { type: "array", items: { type: "string" } },
            },
            required: ["enabled", "slideNumber", "confidence", "evidenceCodes"],
        },
        grouping: {
            type: "object",
            additionalProperties: false,
            properties: {
                enabled: { type: "boolean" },
                field: { anyOf: [{ type: "string" }, { type: "null" }] },
                dividerSlide: { anyOf: [{ type: "integer" }, { type: "null" }] },
                titleShape: { anyOf: [{ type: "string" }, { type: "null" }] },
                fallback: { type: "string" },
                confidence: { type: "number" },
                evidenceCodes: { type: "array", items: { type: "string" } },
            },
            required: [
                "enabled",
                "field",
                "dividerSlide",
                "titleShape",
                "fallback",
                "confidence",
                "evidenceCodes",
            ],
        },
        staticSlides: {
            type: "array",
            items: {
                type: "object",
                additionalProperties: false,
                properties: {
                    slideNumber: { type: "integer" },
                    placement: { type: "string", enum: ["before-content", "after-content"] },
                },
                required: ["slideNumber", "placement"],
            },
            description: "Static vendor slides to preserve, such as multiple opening/introduction slides and a final thank-you or closing slide.",
        },
        record: {
            type: "object",
            additionalProperties: false,
            properties: {
                slideNumber: { type: "integer" },
                textBindings: {
                    type: "array",
                    items: {
                        type: "object",
                        additionalProperties: false,
                        properties: {
                            shapeName: { type: "string" },
                            template: { type: "string" },
                        },
                        required: ["shapeName", "template"],
                    },
                },
                imageShape: { anyOf: [{ type: "string" }, { type: "null" }] },
                imageMode: { type: "string", enum: ["first"] },
                imageFit: { type: "string", enum: ["cover", "contain"] },
                markerShapes: {
                    type: "array",
                    items: { type: "string" },
                    description: "Names of empty drawing or annotation shapes that mark a media position and must be removed from generated record slides.",
                },
            },
            required: ["slideNumber", "textBindings", "imageShape", "imageMode", "imageFit", "markerShapes"],
        },
        review: {
            type: "object",
            additionalProperties: false,
            properties: {
                needsReview: { type: "boolean" },
                reasons: { type: "array", items: { type: "string" } },
            },
            required: ["needsReview", "reasons"],
        },
    },
    required: ["cover", "grouping", "staticSlides", "record", "review"],
};

function normalizeComparableText(value) {
    return safeText(value)
        .toLowerCase()
        .replace(/&amp;/g, "&")
        .replace(/[^a-z0-9]+/g, " ")
        .replace(/\s+/g, " ")
        .trim();
}

function clampConfidence(value, fallback = 0) {
    const number = Number(value);
    if (!Number.isFinite(number)) return fallback;
    return Math.max(0, Math.min(1, number));
}

export function buildTemplateDataContext(records = []) {
    const fields = {};
    for (const field of TEMPLATE_GROUP_FIELDS) {
        const values = (Array.isArray(records) ? records : [])
            .map((record) => getNestedValue(record, field))
            .map((value) => safeText(value).trim())
            .filter(Boolean);
        const distinctValues = [...new Map(
            values.map((value) => [normalizeComparableText(value), value])
        ).values()];
        fields[field] = {
            nonEmptyCount: values.length,
            distinctCount: distinctValues.length,
            distinctValues: distinctValues.slice(0, 100),
        };
    }
    return {
        recordCount: Array.isArray(records) ? records.length : 0,
        fields,
        recordSamples: (Array.isArray(records) ? records : []).slice(0, 10).map((record) =>
            Object.fromEntries(Object.entries(record || {})
                .filter(([, value]) => value === null || ["string", "number", "boolean"].includes(typeof value))
                .slice(0, 80))
        ),
    };
}

function inferDividerField(titleText, fileName, dataContext, rawGrouping = {}) {
    const title = normalizeComparableText(titleText);
    const fields = dataContext?.fields || {};
    for (const field of TEMPLATE_GROUP_FIELDS) {
        const values = fields[field]?.distinctValues || [];
        if (values.some((value) => normalizeComparableText(value) === title)) return field;
    }

    const fileStem = normalizeComparableText(
        path.basename(safeText(fileName), path.extname(safeText(fileName)))
    );
    const fileNameMatchesTitle = Boolean(title && fileStem && fileStem.includes(title));
    if (fileNameMatchesTitle && fields.city?.distinctCount) return "city";

    const requestedField = safeText(rawGrouping.field).trim();
    if (TEMPLATE_GROUP_FIELDS.includes(requestedField)) return requestedField;
    if (fileNameMatchesTitle) return "city";
    return null;
}

function findSingleTextDividerCandidate(descriptor, raw, fileName, dataContext) {
    const recordSlideNumber = Number(raw?.record?.slideNumber);
    const bindingNames = new Set(
        (Array.isArray(raw?.record?.textBindings) ? raw.record.textBindings : [])
            .map((binding) => safeText(binding?.shapeName).trim())
            .filter(Boolean)
    );
    const mediaSlides = descriptor.slides.filter((slide) =>
        slide.pictures?.length &&
        (slide.slideNumber === recordSlideNumber ||
            slide.textShapes?.some((shape) => bindingNames.has(shape.shapeName)))
    );
    if (mediaSlides.length < 2) return null;

    const firstMediaSlide = Math.min(...mediaSlides.map((slide) => slide.slideNumber));
    const preContentSlides = descriptor.slides.filter((slide) => slide.slideNumber < firstMediaSlide);
    const candidates = preContentSlides
        .filter((slide) => !slide.pictures?.length)
        .map((slide) => ({
            slide,
            textShapes: (slide.textShapes || []).filter((shape) => safeText(shape.text).trim()),
        }))
        .filter((item) => item.textShapes.length === 1);
    if (candidates.length !== 1) return null;

    const candidate = candidates[0];
    const titleShape = candidate.textShapes[0];
    const slideWidth = Number(descriptor.slideSizeEmu?.width || 0);
    const slideHeight = Number(descriptor.slideSizeEmu?.height || 0);
    const position = titleShape.position || {};
    const wideTitle = slideWidth > 0 && Number(position.cx || 0) >= slideWidth * 0.7;
    const verticallyCentered = slideHeight > 0 &&
        Number(position.y || 0) >= slideHeight * 0.25 &&
        Number(position.y || 0) <= slideHeight * 0.65;
    const titleText = safeText(titleShape.text).trim();
    const normalizedTitle = normalizeComparableText(titleText);
    const fileStem = normalizeComparableText(
        path.basename(safeText(fileName), path.extname(safeText(fileName)))
    );
    const fileNameMatchesTitle = Boolean(normalizedTitle && fileStem && fileStem.includes(normalizedTitle));
    const matchingDataField = inferDividerField(titleText, fileName, dataContext, raw?.grouping);
    const immediateBeforeRecords = candidate.slide.slideNumber === firstMediaSlide - 1;
    const evidenceCodes = [
        "TEXT_ONLY",
        "SINGLE_TITLE_SHAPE",
        ...(immediateBeforeRecords ? ["BEFORE_REPEATED_RECORDS"] : []),
        ...(wideTitle ? ["WIDE_TITLE_LAYOUT"] : []),
        ...(verticallyCentered ? ["CENTERED_TITLE_LAYOUT"] : []),
        ...(fileNameMatchesTitle ? ["TITLE_MATCHES_TEMPLATE_FILENAME"] : []),
    ];
    const strong = immediateBeforeRecords && wideTitle &&
        (fileNameMatchesTitle || Boolean(matchingDataField));
    return {
        slideNumber: candidate.slide.slideNumber,
        titleShape: titleShape.shapeName,
        field: matchingDataField || "city",
        confidence: strong ? 0.97 : 0.65,
        strong,
        evidenceCodes,
    };
}

function normalizeSectionLabel(value) {
    const normalized = normalizeComparableText(value);
    return normalized.endsWith("s") ? normalized.slice(0, -1) : normalized;
}

function sectionLabelsMatch(first, second) {
    const left = normalizeSectionLabel(first);
    const right = normalizeSectionLabel(second);
    return Boolean(left && right && (left === right || left.includes(right) || right.includes(left)));
}

function findDataMatchedSection(descriptor, config, dataContext) {
    const field = safeText(config?.grouping?.field).trim();
    const value = dataContext?.fields?.[field]?.distinctValues?.[0];
    if (!config?.grouping?.enabled || !field || !value) return null;

    const slides = Array.isArray(descriptor?.slides) ? descriptor.slides : [];
    const dividerCandidates = slides.filter((slide) => {
        const textShapes = (slide.textShapes || []).filter((shape) => safeText(shape.text).trim());
        return !slide.pictures?.length && textShapes.length === 1 &&
            sectionLabelsMatch(textShapes[0].text, value);
    });
    if (!dividerCandidates.length) return null;

    const divider = dividerCandidates[0];
    const dividerIndex = slides.findIndex((slide) => slide.slideNumber === divider.slideNumber);
    const nextDividerIndex = dividerCandidates
        .map((candidate) => slides.findIndex((slide) => slide.slideNumber === candidate.slideNumber))
        .filter((index) => index > dividerIndex)
        .sort((first, second) => first - second)[0] ?? slides.length;
    const recordSlide = slides
        .slice(dividerIndex + 1, nextDividerIndex)
        .find((slide) => slide.pictures?.length && slide.textShapes?.some((shape) => safeText(shape.text).trim()));
    if (!recordSlide) return null;

    return {
        dividerSlide: divider,
        recordSlide,
    };
}

function remapShapeNameByPosition(sourceShapes, targetShapes, sourceName, fallback = null) {
    const source = (sourceShapes || []).find((shape) => shape.shapeName === sourceName);
    if (!source) return fallback;
    const samePosition = (targetShapes || []).find((shape) =>
        positionKey(shape.position) === positionKey(source.position)
    );
    return samePosition?.shapeName || fallback;
}

function remapRecordToSection(rawRecord, sourceSlide, targetSlide) {
    if (!sourceSlide || !targetSlide || sourceSlide.slideNumber === targetSlide.slideNumber) {
        return rawRecord;
    }

    const sourceTextShapes = sourceSlide.textShapes || [];
    const targetTextShapes = targetSlide.textShapes || [];
    const textBindings = (rawRecord.textBindings || []).map((binding) => ({
        ...binding,
        shapeName: remapShapeNameByPosition(
            sourceTextShapes,
            targetTextShapes,
            binding.shapeName,
            targetTextShapes.find((shape) => safeText(shape.text).trim())?.shapeName || binding.shapeName
        ),
    }));

    const targetPictures = [...(targetSlide.pictures || [])].sort((first, second) =>
        (Number(second.position?.cx || 0) * Number(second.position?.cy || 0)) -
        (Number(first.position?.cx || 0) * Number(first.position?.cy || 0))
    );
    const imageShape = targetPictures[0]?.shapeName || rawRecord.imageShape;
    const imageShapeIndex = imageShape
        ? Math.max(0, (targetSlide.pictures || []).findIndex((picture) => picture === targetPictures[0]))
        : 0;
    const targetMarkerShapes = (targetSlide.drawingShapes || [])
        .filter((shape) => !safeText(shape.text).trim() && shape.position)
        .map((shape) => shape.shapeName);

    return {
        ...rawRecord,
        slideNumber: targetSlide.slideNumber,
        textBindings,
        imageShape,
        imageShapeIndex,
        markerShapes: targetMarkerShapes.length ? targetMarkerShapes : rawRecord.markerShapes,
    };
}

function pictureIndexOnSlide(slide, picture) {
    return (slide?.pictures || []).filter((item) => item.shapeName === picture.shapeName)
        .findIndex((item) => item === picture);
}

function buildSectionImageBindings(section, fit = "cover", slideSizeEmu = null) {
    const representative = section.recordSlide;
    const pictures = representative?.pictures || [];
    if (!pictures.length) return [];
    const changing = pictures.filter((picture) => {
        const normalized = normalizedPosition(picture.position, slideSizeEmu);
        // Tiny repeated pictures are usually logos or vendor artwork, even
        // when different source slides happen to carry different logo files.
        if (normalized.width * normalized.height < 0.02) return false;
        const hashes = section.memberSlides.map((slide) => {
            const match = (slide.pictures || []).find((candidate) =>
                approximatelyEqualGeometry(
                    normalizedPosition(candidate.position, slideSizeEmu),
                    normalized,
                    0.01
                )
            );
            return match?.mediaHash || null;
        }).filter(Boolean);
        return hashes.length > 1 && new Set(hashes).size > 1;
    });
    const selected = changing.length ? changing : [
        [...pictures].sort((first, second) =>
            (Number(second.position?.cx || 0) * Number(second.position?.cy || 0)) -
            (Number(first.position?.cx || 0) * Number(first.position?.cy || 0))
        )[0],
    ].filter(Boolean);
    return selected.map((picture, index) => ({
        shapeName: picture.shapeName,
        shapeNameIdx: Math.max(0, pictureIndexOnSlide(representative, picture)),
        sourceIndex: index,
        fit,
    }));
}

function reconcileDataMatchedSection(raw, descriptor, dataContext) {
    const section = findDataMatchedSection(descriptor, raw, dataContext);
    if (!section) return raw;

    const sourceRecordSlide = descriptor.slides.find((slide) =>
        slide.slideNumber === Number(raw?.record?.slideNumber)
    );
    return {
        ...raw,
        grouping: {
            ...(raw.grouping || {}),
            enabled: true,
            dividerSlide: section.dividerSlide.slideNumber,
            titleShape: section.dividerSlide.textShapes.find((shape) => safeText(shape.text).trim())?.shapeName
                || raw.grouping?.titleShape,
        },
        record: remapRecordToSection(raw.record || {}, sourceRecordSlide, section.recordSlide),
    };
}

function findDividerSections(descriptor) {
    const slides = Array.isArray(descriptor?.slides) ? descriptor.slides : [];
    const dividerIndexes = slides.map((slide, index) => ({
        slide,
        index,
        titleShape: (slide.textShapes || []).find((shape) => safeText(shape.text).trim()),
    })).filter((item) =>
        item.titleShape &&
        (slideHasPictures(item.slide) === false) &&
        (item.slide.textShapes || []).filter((shape) => safeText(shape.text).trim()).length === 1
    );
    return dividerIndexes.map((divider, dividerIndex) => {
        const nextDivider = dividerIndexes[dividerIndex + 1]?.index ?? slides.length;
        const memberSlides = slides
            .slice(divider.index + 1, nextDivider)
            .filter((slide) => slideHasPictures(slide) && slide.textShapes?.some((shape) => safeText(shape.text).trim()));
        return {
            dividerSlide: divider.slide,
            recordSlide: memberSlides[0] || null,
            memberSlides,
        };
    }).filter((section) => section.recordSlide);
}

function slideHasPictures(slide) {
    return Boolean(slide?.pictures?.length);
}

function recordLayoutFromSection(section, primaryRecord, primarySlide, groupingField, slideSizeEmu) {
    const remapped = remapRecordToSection(primaryRecord, primarySlide, section.recordSlide);
    const title = section.dividerSlide.textShapes.find((shape) => safeText(shape.text).trim())?.text || "";
    const layoutId = `layout-${section.recordSlide.slideNumber}`;
    const imageBindings = buildSectionImageBindings(
        section,
        primaryRecord.imageFit === "contain" ? "contain" : "cover",
        slideSizeEmu
    );
    return {
        id: layoutId,
        representativeSlide: section.recordSlide.slideNumber,
        memberSlides: section.memberSlides.map((slide) => slide.slideNumber),
        kind: "media-record",
        isDefault: section.recordSlide.slideNumber === Number(primaryRecord.slideNumber),
        conditions: groupingField ? { [groupingField]: normalizeSectionLabel(title), groupTitle: title } : { groupTitle: title },
        textBindings: remapped.textBindings || primaryRecord.textBindings || [],
        imageBindings: imageBindings.length ? imageBindings : (remapped.imageShape
            ? [{
                shapeName: remapped.imageShape,
                shapeNameIdx: remapped.imageShapeIndex || 0,
                sourceIndex: 0,
                fit: primaryRecord.imageFit === "contain" ? "contain" : "cover",
            }]
            : []),
        markerShapes: remapped.markerShapes || [],
        groupDividerSlide: section.dividerSlide.slideNumber,
    };
}

function buildAdaptiveRecordLayouts(descriptor, primaryRecord, grouping, dataContext) {
    const sections = findDividerSections(descriptor);
    const primarySlide = descriptor.slides.find((slide) =>
        slide.slideNumber === Number(primaryRecord.slideNumber)
    );
    if (!sections.length || !primarySlide) {
        return [legacyRecordToLayout(primaryRecord)];
    }
    const layouts = sections.map((section) =>
        recordLayoutFromSection(
            section,
            primaryRecord,
            primarySlide,
            safeText(grouping?.field).trim(),
            descriptor.slideSizeEmu
        )
    );
    if (!layouts.some((layout) => layout.isDefault)) {
        const fallback = layouts.find((layout) => layout.representativeSlide === Number(primaryRecord.slideNumber));
        (fallback || layouts[0]).isDefault = true;
    }
    return layouts;
}

function validateRecordLayouts(descriptor, layouts) {
    for (const layout of layouts || []) {
        const slide = descriptor.slides.find((item) => item.slideNumber === Number(layout.representativeSlide));
        if (!slide) {
            throw new Error(`TEMPLATE_CONFIG_INVALID: record layout "${layout.id}" points to a missing slide.`);
        }
        const shapeNames = new Set([
            ...(slide.textShapes || []).map((shape) => shape.shapeName),
            ...(slide.pictures || []).map((shape) => shape.shapeName),
            ...(slide.drawingShapes || []).map((shape) => shape.shapeName),
        ]);
        for (const binding of layout.textBindings || []) {
            if (!shapeNames.has(binding.shapeName)) {
                throw new Error(`TEMPLATE_CONFIG_INVALID: text shape "${binding.shapeName}" was not found on record layout "${layout.id}".`);
            }
        }
        const textBindingShapes = (layout.textBindings || []).map((binding) => binding.shapeName);
        if (new Set(textBindingShapes).size !== textBindingShapes.length) {
            throw new Error(`TEMPLATE_CONFIG_INVALID: record layout "${layout.id}" has duplicate text bindings for the same shape.`);
        }
        for (const binding of layout.imageBindings || []) {
            if (!(slide.pictures || []).some((picture) => picture.shapeName === binding.shapeName)) {
                throw new Error(`TEMPLATE_CONFIG_INVALID: image shape "${binding.shapeName}" was not found on record layout "${layout.id}".`);
            }
        }
        for (const markerShape of layout.markerShapes || []) {
            if (!shapeNames.has(markerShape)) {
                throw new Error(`TEMPLATE_CONFIG_INVALID: marker shape "${markerShape}" was not found on record layout "${layout.id}".`);
            }
        }
    }
}

function reconcileTemplateRoles(raw, descriptor, fileName, dataContext) {
    const result = {
        ...raw,
        cover: { ...(raw?.cover || {}) },
        grouping: { ...(raw?.grouping || {}) },
        review: { ...(raw?.review || {}) },
    };
    const candidate = findSingleTextDividerCandidate(descriptor, raw, fileName, dataContext);
    if (!candidate?.strong) return result;

    const coverSlide = result.cover.slideNumber === null ? null : Number(result.cover.slideNumber);
    const groupingSlide = result.grouping.dividerSlide === null ? null : Number(result.grouping.dividerSlide);
    const candidateIsCover = coverSlide === candidate.slideNumber;
    const candidateIsExistingDivider = groupingSlide === candidate.slideNumber;
    if (!candidateIsCover && !candidateIsExistingDivider && result.grouping.enabled) return result;

    // A single text-only location slide immediately before repeated media slides
    // is a reusable divider, even when the source file contains it only once.
    result.cover = {
        ...result.cover,
        enabled: false,
        slideNumber: null,
        confidence: 0.98,
        evidenceCodes: ["NO_SEPARATE_COVER", ...candidate.evidenceCodes],
    };
    result.grouping = {
        ...result.grouping,
        enabled: true,
        field: TEMPLATE_GROUP_FIELDS.includes(safeText(result.grouping.field).trim())
            ? safeText(result.grouping.field).trim()
            : candidate.field,
        dividerSlide: candidate.slideNumber,
        titleShape: candidate.titleShape,
        fallback: ["", "none", "null"].includes(safeText(result.grouping.fallback).trim().toLowerCase())
            ? "Other"
            : safeText(result.grouping.fallback).trim(),
        confidence: Math.max(clampConfidence(result.grouping.confidence), candidate.confidence),
        evidenceCodes: ["DETERMINISTIC_DIVIDER_GUARDRAIL", ...candidate.evidenceCodes],
    };
    result.review = {
        needsReview: Boolean(result.review.needsReview),
        reasons: [
            ...(Array.isArray(result.review.reasons) ? result.review.reasons : []),
            ...(result.review.needsReview && candidate.strong
                ? ["AI requested review; deterministic divider evidence does not override that request."]
                : []),
        ],
    };
    return result;
}

function isFullSlideImageOnly(slide, slideSizeEmu) {
    const readableText = (slide?.textShapes || []).some((shape) => safeText(shape.text).trim());
    if (readableText) return false;
    return (slide?.pictures || []).some((picture) => {
        const position = normalizedPosition(picture.position, slideSizeEmu);
        return position.width >= 0.75 && position.height >= 0.75 &&
            position.width * position.height >= 0.6;
    });
}

function reconcileKnownReviewReasons(raw, descriptor, fileName, dataContext) {
    const result = {
        ...raw,
        cover: { ...(raw?.cover || {}) },
        grouping: { ...(raw?.grouping || {}) },
        staticSlides: Array.isArray(raw?.staticSlides) ? [...raw.staticSlides] : [],
        review: { ...(raw?.review || {}) },
    };
    const recordSlideNumber = Number(result.record?.slideNumber);
    const recordIndex = descriptor.slides.findIndex((slide) => slide.slideNumber === recordSlideNumber);
    const fullImageSlides = descriptor.slides.filter((slide) =>
        isFullSlideImageOnly(slide, descriptor.slideSizeEmu)
    );
    const openingSlide = recordIndex > 0
        ? fullImageSlides.filter((slide) => slide.slideNumber < recordSlideNumber).sort((first, second) => first.slideNumber - second.slideNumber)[0]
        : null;
    const closingSlide = recordIndex >= 0
        ? fullImageSlides.filter((slide) => slide.slideNumber > recordSlideNumber).sort((first, second) => second.slideNumber - first.slideNumber)[0]
        : null;

    // A full-slide image before the repeated records is a valid cover even if
    // it contains no text. The matching image after the records is a valid
    // closing slide. This removes the need for meaningless placeholder text.
    if (openingSlide && openingSlide.slideNumber !== Number(result.grouping?.dividerSlide)) {
        result.cover = {
            ...result.cover,
            enabled: true,
            slideNumber: openingSlide.slideNumber,
            confidence: Math.max(clampConfidence(result.cover.confidence), 0.9),
            evidenceCodes: [...new Set([
                ...(Array.isArray(result.cover.evidenceCodes) ? result.cover.evidenceCodes : []),
                "FULL_SLIDE_IMAGE_BEFORE_RECORDS",
            ])],
        };
    }
    if (closingSlide && closingSlide.slideNumber !== recordSlideNumber &&
        closingSlide.slideNumber !== Number(result.grouping?.dividerSlide)) {
        result.staticSlides = [
            ...result.staticSlides.filter((item) => Number(item?.slideNumber) !== closingSlide.slideNumber),
            { slideNumber: closingSlide.slideNumber, placement: "after-content" },
        ];
    }

    const dividerSlide = descriptor.slides.find((slide) =>
        slide.slideNumber === Number(result.grouping?.dividerSlide)
    );
    const dividerTextShapes = (dividerSlide?.textShapes || [])
        .filter((shape) => safeText(shape.text).trim());
    const dynamicDivider = Boolean(
        result.grouping?.enabled &&
        TEMPLATE_GROUP_FIELDS.includes(safeText(result.grouping.field).trim()) &&
        dividerSlide &&
        !dividerSlide.pictures?.length &&
        dividerTextShapes.length === 1
    );
    const imageRolesResolved = fullImageSlides.length === 0 || Boolean(
        openingSlide && closingSlide &&
        Number(result.cover?.slideNumber) === openingSlide.slideNumber &&
        result.staticSlides.some((item) => Number(item?.slideNumber) === closingSlide.slideNumber && item.placement === "after-content")
    );
    const originalReasons = Array.isArray(result.review?.reasons)
        ? result.review.reasons.filter(Boolean)
        : [];
    const reasons = originalReasons.filter((reason) => {
        const normalized = normalizeComparableText(reason);
        const isDividerValueMismatch = dynamicDivider &&
            normalized.includes("divider title") &&
            normalized.includes("normalized records");
        const isImageRoleAmbiguity = imageRolesResolved &&
            normalized.includes("full slide") &&
            normalized.includes("readable text");
        const isDeterministicFollowUp = (dynamicDivider || imageRolesResolved) &&
            normalized.includes("ai requested review") &&
            normalized.includes("deterministic");
        return !(isDividerValueMismatch || isImageRoleAmbiguity || isDeterministicFollowUp);
    });
    result.review = {
        ...result.review,
        needsReview: Boolean(result.review?.needsReview && reasons.length),
        reasons,
    };
    return result;
}

function analysisInstructions(dataContext = null) {
    const dataEvidence = dataContext
        ? `\nAvailable normalized data evidence (use only for choosing the grouping field):\n${JSON.stringify(dataContext)}`
        : "\nNo normalized data was supplied. Do not invent a grouping field from missing data.";
    return `You analyze a vendor PowerPoint template for an outdoor-media presentation engine.

Choose existing slides and shapes. Use the supplied structural fingerprints and slide-family evidence when available; do not invent slide numbers or shape names.

- cover: a presentation-opening or branding slide, if one exists. A cover is optional.
- Do not classify a slide as cover merely because it is slide 1 or contains one large title.
- staticSlides: preserve every other static vendor slide that is not the cover, grouping divider, or repeated media slide. Include multiple opening/introduction slides with placement "before-content" and final thank-you/closing/terms slides with placement "after-content". Do not omit a final thank-you slide just because it has little or no text; inspect its visual layout/images as well.
- grouping: enable when the template contains a reusable section-heading/divider slide for a data field. The divider may occur only once in the uploaded source template; it will be duplicated by the generator. The field must be one of state, district, city, mediaType, or genre.
- A text-only slide with a single location/category heading immediately before repeated media record slides is normally a group-divider, especially when there is no separate branding or introduction slide. It is not a cover just because its title is a city name.
- Cover and group-divider are mutually exclusive. If the evidence is insufficient, set review.needsReview to true and explain the ambiguity in review.reasons; do not silently guess.
- Example: one centered slide containing only "BAHRAICH", followed by repeated media slides, with no logo or introduction slide => group-divider, field city, not cover.
- Example: a slide containing company branding or campaign introduction before the media slides => cover or static before-content, not group-divider.
- Example: a final thank-you, terms, or closing slide after the media slides => static after-content.
- record: the repeated media detail slide family. Select its representative text shape(s) and picture shape(s). Different structurally similar media families may use different layouts; deterministic validation will preserve alternate representatives.
- markerShapes: inspect all repeated media detail slides for empty drawing/annotation objects placed over the media image to mark a billboard/poster position. These may be rectangles, lines, arrows, freeform shapes, connectors, or other drawn objects. Compare exact x/y/width/height positions across the media slides: if the same drawing geometry is in the exact same position on every media slide, it is a design element and must be preserved; if its position changes or it appears only on some media slides, it is a location marker and must be removed. Return the marker shape names on the selected record slide. Do not include the media picture, text, logos, borders, or intentional fixed design elements. Return [] when there is no variable-position marker.
- Record text templates may use the backward-compatible aliases {{SITE_NAME}}, {{ADDRESS}}, {{DIMENSION}}, {{MEDIA_TYPE}}, {{CITY}}, {{STATE}}, {{DISTRICT}}, {{LIT}}, plus safe generic paths such as {{status}}, {{availability}}, {{spotDuration}}, {{timing}}, {{area}}, or {{sourceData.someField}} when the field is present in the normalized data evidence.
- Use the existing text shape containing the site/location and dimensions. Keep the template concise, normally "{{SITE_NAME}} {{DIMENSION}}". Preserve useful status/date/availability text when it is clearly part of the record layout.
- A missing image must be removable without changing the rest of the slide.
- Preserve the original design. This is a mapping task, not a redesign task.
- Return confidence from 0 to 1 and short evidenceCodes for cover and grouping decisions.

Return only the requested JSON. Evidence from the template follows:${dataEvidence}`;
}

function validateSlideNumber(value, descriptor, label, nullable = false) {
    if (nullable && value === null) return;
    if (!Number.isInteger(value) || !descriptor.slides.some((slide) => slide.slideNumber === value)) {
        throw new Error(`TEMPLATE_CONFIG_INVALID: ${label} points to a missing slide.`);
    }
}

const PRIMARY_RECORD_TEXT_TOKENS = new Set([
    "SITE_NAME",
    "ADDRESS",
    "DIMENSION",
    "MEDIA_TYPE",
    "CITY",
    "STATE",
    "DISTRICT",
]);

const STATUS_RECORD_TEXT_TOKENS = new Set([
    "AVAILABILITY",
    "STOCKAVAILABILITY",
    "STATUS",
    "INVENTORYSTATUS",
    "SPOTDURATION",
    "TIMING",
]);

function templateTokens(template) {
    return [...safeText(template).matchAll(/\{\{?\s*([^{}]+?)\s*\}\}?/g)]
        .map((match) => safeText(match[1]).trim().replace(/\s+/g, "_").toUpperCase())
        .filter(Boolean);
}

function isPrimaryRecordTextBinding(binding) {
    return templateTokens(binding?.template).some((token) => PRIMARY_RECORD_TEXT_TOKENS.has(token));
}

function isStatusRecordTextBinding(binding) {
    return templateTokens(binding?.template).some((token) => STATUS_RECORD_TEXT_TOKENS.has(token));
}

function repairRecordTextBindings(bindings, slide, markerShapes = []) {
    const normalizedBindings = (Array.isArray(bindings) ? bindings : [])
        .map((binding) => ({
            shapeName: safeText(binding?.shapeName).trim(),
            template: safeText(binding?.template).trim(),
        }))
        .filter((binding) => binding.shapeName && binding.template);
    if (!slide || normalizedBindings.length < 2) return normalizedBindings;

    const titleBinding = normalizedBindings.find((binding) => isPrimaryRecordTextBinding(binding));
    const titleShape = titleBinding?.shapeName || null;
    const markerNames = new Set((markerShapes || []).map((name) => safeText(name).trim()).filter(Boolean));
    const textShapes = Array.isArray(slide.textShapes) ? slide.textShapes : [];
    const candidateShapes = textShapes
        .filter((shape) => shape?.shapeName && shape.shapeName !== titleShape && !markerNames.has(shape.shapeName))
        .sort((first, second) => {
            const firstHasText = safeText(first.text).trim() ? 1 : 0;
            const secondHasText = safeText(second.text).trim() ? 1 : 0;
            return secondHasText - firstHasText;
        });
    const usedShapes = new Set();
    const repaired = [];

    for (const binding of normalizedBindings) {
        let shapeName = binding.shapeName;
        const duplicateShape = usedShapes.has(shapeName);
        const statusOnTitle = isStatusRecordTextBinding(binding) && shapeName === titleShape;
        if ((duplicateShape || statusOnTitle) && candidateShapes.length) {
            const replacement = candidateShapes.find((shape) => !usedShapes.has(shape.shapeName));
            if (replacement) shapeName = replacement.shapeName;
        }

        if (usedShapes.has(shapeName)) {
            throw new Error(
                `TEMPLATE_CONFIG_INVALID: multiple text bindings target shape "${shapeName}" on record slide ${slide.slideNumber}.`
            );
        }
        usedShapes.add(shapeName);
        repaired.push({ ...binding, shapeName });
    }

    return repaired;
}

function normalizeAnalysis(raw, descriptor, templateId, { fileName = "", dataContext = null } = {}) {
    const reconciled = reconcileKnownReviewReasons(
        reconcileDataMatchedSection(
            reconcileTemplateRoles(raw, descriptor, fileName, dataContext),
            descriptor,
            dataContext
        ),
        descriptor,
        fileName,
        dataContext
    );
    // A review request is a valid intermediate result, not an analysis
    // failure. Keep building and validating the best mapping so the route can
    // persist the preview, prepared records, and confirm URL. The user can
    // review the mapped template and confirm it through the existing review
    // flow. Truly invalid mappings still fail through the validations below.
    const cover = reconciled?.cover || {};
    const grouping = reconciled?.grouping || {};
    const rawStaticSlides = Array.isArray(reconciled?.staticSlides) ? reconciled.staticSlides : [];
    const record = reconciled?.record || {};
    const slideByNumber = (number) => descriptor.slides.find((slide) => slide.slideNumber === number);
    const recordSlide = slideByNumber(Number(record.slideNumber));

    validateSlideNumber(cover.slideNumber, descriptor, "cover.slideNumber", true);
    validateSlideNumber(grouping.dividerSlide, descriptor, "grouping.dividerSlide", true);
    validateSlideNumber(Number(record.slideNumber), descriptor, "record.slideNumber");

    if (!recordSlide) throw new Error("TEMPLATE_CONFIG_INVALID: record slide is missing.");

    const recordShapeNames = new Set(recordSlide.textShapes.map((shape) => shape.shapeName));
    const recordTextShapeNames = new Set(
        recordSlide.textShapes.filter((shape) => shape.text).map((shape) => shape.shapeName)
    );
    const pictureNames = new Set(recordSlide.pictures.map((picture) => picture.shapeName));
    const drawingNames = new Set((recordSlide.drawingShapes || []).map((shape) => shape.shapeName));
    const requestedMarkerShapes = [...new Set((Array.isArray(record.markerShapes) ? record.markerShapes : [])
        .map((shapeName) => safeText(shapeName).trim())
        .filter(Boolean))];
    const textBindings = repairRecordTextBindings((Array.isArray(record.textBindings) ? record.textBindings : []), recordSlide, requestedMarkerShapes)
        .map((binding) => ({
            shapeName: safeText(binding.shapeName).trim(),
            template: safeText(binding.template).trim(),
        }))
        .filter((binding) => binding.shapeName && binding.template);

    if (textBindings.length === 0) {
        throw new Error("TEMPLATE_CONFIG_INVALID: record.textBindings is empty.");
    }
    for (const binding of textBindings) {
        if (!recordShapeNames.has(binding.shapeName)) {
            throw new Error(`TEMPLATE_CONFIG_INVALID: text shape "${binding.shapeName}" was not found on the record slide.`);
        }
    }

    const imageShape = record.imageShape === null ? null : safeText(record.imageShape).trim();
    if (imageShape && !pictureNames.has(imageShape)) {
        throw new Error(`TEMPLATE_CONFIG_INVALID: image shape "${imageShape}" was not found on the record slide.`);
    }
    const imageShapeIndex = imageShape
        ? Math.max(0, Number.isInteger(Number(record.imageShapeIndex)) ? Number(record.imageShapeIndex) : 0)
        : 0;

    const positionalMarkerShapes = detectVariableMarkerShapeNames(descriptor, {
        cover: {
            enabled: Boolean(cover.enabled && cover.slideNumber !== null),
            slideNumber: cover.slideNumber,
        },
        grouping: {
            enabled: Boolean(grouping.enabled && grouping.dividerSlide !== null),
            dividerSlide: grouping.dividerSlide,
        },
        record: {
            slideNumber: record.slideNumber,
            textBindings,
        },
    });
    // When there are enough comparable media slides, the positional rule is
    // authoritative. AI output remains a fallback for unusual templates that
    // do not provide comparable repeated media slides.
    const markerShapes = positionalMarkerShapes.length ? positionalMarkerShapes : requestedMarkerShapes;

    const roleSlideNumbers = new Set([
        cover.slideNumber === null ? null : Number(cover.slideNumber),
        grouping.dividerSlide === null ? null : Number(grouping.dividerSlide),
        Number(record.slideNumber),
    ].filter((slideNumber) => Number.isInteger(slideNumber)));
    const staticSlides = [...new Map(rawStaticSlides
        .map((item) => ({
            slideNumber: Number(item?.slideNumber),
            placement: item?.placement === "after-content" ? "after-content" : "before-content",
        }))
        .filter((item) => Number.isInteger(item.slideNumber) && !roleSlideNumbers.has(item.slideNumber))
        .map((item) => [item.slideNumber, item])).values()]
        .sort((first, second) => first.slideNumber - second.slideNumber);
    for (const item of staticSlides) {
        validateSlideNumber(item.slideNumber, descriptor, `staticSlides[${item.slideNumber}].slideNumber`);
    }
    for (const shapeName of markerShapes) {
        if (!drawingNames.has(shapeName)) {
            throw new Error(`TEMPLATE_CONFIG_INVALID: marker shape "${shapeName}" was not found on the record slide.`);
        }
        if (recordTextShapeNames.has(shapeName) || pictureNames.has(shapeName)) {
            throw new Error(`TEMPLATE_CONFIG_INVALID: marker shape "${shapeName}" overlaps a text or picture shape.`);
        }
    }

    const groupingEnabled = Boolean(grouping.enabled);
    if (groupingEnabled && !safeText(grouping.field).trim()) {
        throw new Error("TEMPLATE_CONFIG_INVALID: grouping.field is required when grouping is enabled.");
    }
    if (groupingEnabled && grouping.dividerSlide === null) {
        throw new Error("TEMPLATE_CONFIG_INVALID: grouping.dividerSlide is required when grouping is enabled.");
    }
    if (groupingEnabled && !safeText(grouping.titleShape).trim()) {
        throw new Error("TEMPLATE_CONFIG_INVALID: grouping.titleShape is required when grouping is enabled.");
    }
    if (groupingEnabled) {
        const divider = slideByNumber(grouping.dividerSlide);
        if (!divider?.textShapes.some((shape) => shape.shapeName === grouping.titleShape)) {
            throw new Error("TEMPLATE_CONFIG_INVALID: grouping.titleShape was not found on the divider slide.");
        }
    }

    const normalizedRecord = {
        slideNumber: Number(record.slideNumber),
        textBindings,
        imageShape,
        imageShapeIndex,
        imageMode: "first",
        imageFit: record.imageFit === "contain" ? "contain" : "cover",
        markerShapes,
    };
    const recordLayouts = buildAdaptiveRecordLayouts(
        descriptor,
        normalizedRecord,
        grouping,
        dataContext
    );
    for (const layout of recordLayouts) {
        const layoutSlide = slideByNumber(Number(layout.representativeSlide));
        layout.textBindings = repairRecordTextBindings(
            layout.textBindings,
            layoutSlide,
            layout.markerShapes || markerShapes
        );
    }
    validateRecordLayouts(descriptor, recordLayouts);
    const groupingLevels = recordLayouts
        .filter((layout) => Number.isInteger(Number(layout.groupDividerSlide)))
        .map((layout) => ({
            id: layout.id,
            field: groupingEnabled ? safeText(grouping.field).trim() : null,
            representativeSlide: layout.groupDividerSlide,
            titleShape: layout.groupDividerSlide === Number(grouping.dividerSlide)
                ? safeText(grouping.titleShape).trim()
                : descriptor.slides.find((slide) => slide.slideNumber === layout.groupDividerSlide)
                    ?.textShapes?.find((shape) => safeText(shape.text).trim())?.shapeName || null,
            fallback: grouping.fallback,
        }));
    const confidenceValues = [
        cover.enabled ? clampConfidence(cover.confidence, 0.75) : 0.8,
        groupingEnabled ? clampConfidence(grouping.confidence, 0.75) : 0.8,
        textBindings.length ? 0.85 : 0,
        recordLayouts.length > 1 ? 0.8 : 0.9,
    ].filter((value) => Number.isFinite(value));

    return {
        id: templateId,
        templateFileName: safeText(fileName).trim() || null,
        version: 4,
        analysisMeta: {
            confidence: confidenceValues.reduce((sum, value) => sum + value, 0) / confidenceValues.length,
            coverConfidence: clampConfidence(cover.confidence),
            coverEvidenceCodes: Array.isArray(cover.evidenceCodes) ? cover.evidenceCodes : [],
            groupingConfidence: clampConfidence(grouping.confidence),
            groupingEvidenceCodes: Array.isArray(grouping.evidenceCodes) ? grouping.evidenceCodes : [],
            reviewRequired: Boolean(reconciled?.review?.needsReview),
            reviewReasons: Array.isArray(reconciled?.review?.reasons) ? reconciled.review.reasons : [],
            warnings: [],
        },
        cover: {
            enabled: Boolean(cover.enabled && cover.slideNumber !== null),
            slideNumber: cover.slideNumber === null ? null : Number(cover.slideNumber),
        },
        grouping: {
            enabled: groupingEnabled,
            field: groupingEnabled ? safeText(grouping.field).trim() : null,
            dividerSlide: groupingEnabled ? Number(grouping.dividerSlide) : null,
            titleShape: groupingEnabled ? safeText(grouping.titleShape).trim() : null,
            fallback: ["", "none", "null"].includes(safeText(grouping.fallback).trim().toLowerCase())
                ? "Other"
                : safeText(grouping.fallback).trim(),
        },
        staticSlides,
        groupingLevels,
        record: normalizedRecord,
        recordLayouts,
        slideFamilies: descriptor.slideFamilies || [],
        source: "ai-template-analysis",
        createdAt: new Date().toISOString(),
    };
}

function shapeBlockPattern(shapeName) {
    const escaped = safeText(shapeName).replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
    return new RegExp(
        `<p:sp\\b(?:(?!<p:sp\\b)[\\s\\S])*?<p:cNvPr\\b[^>]*\\bname="${escaped}"(?:(?!<p:sp\\b)[\\s\\S])*?<\\/p:sp>`,
        "i"
    );
}

function removeNamedDrawingElements(xml, shapeNames) {
    const names = new Set((shapeNames || []).map((name) => safeText(name).trim()).filter(Boolean));
    if (!names.size) return xml;

    let result = xml;
    for (const elementName of ["sp", "cxnSp", "graphicFrame"]) {
        const pattern = new RegExp(`<p:${elementName}\\b[\\s\\S]*?<\\/p:${elementName}>`, "gi");
        result = result.replace(pattern, (block) => names.has(getShapeName(block)) ? "" : block);
    }
    return result;
}

async function resolveRecordMarkerShapes(templateBuffer, config) {
    if (Array.isArray(config.record?.markerShapes)) return config.record.markerShapes;
    const descriptor = await inspectTemplateBuffer(templateBuffer);
    return detectVariableMarkerShapeNames(descriptor, config);
}

async function removeRecordMarkersFromTemplate(templateBuffer, config) {
    const layouts = getRecordLayouts(config);
    const markerBySlide = new Map();
    for (const layout of layouts) {
        if (layout.markerShapes?.length) markerBySlide.set(layout.representativeSlide, layout.markerShapes);
    }
    if (!markerBySlide.size) {
        const markerShapes = await resolveRecordMarkerShapes(templateBuffer, config);
        if (markerShapes.length) markerBySlide.set(config.record.slideNumber, markerShapes);
    }
    if (!markerBySlide.size) return templateBuffer;
    const zip = await JSZip.loadAsync(templateBuffer);
    for (const [slideNumber, markerShapes] of markerBySlide) {
        const file = zip.file(`ppt/slides/slide${slideNumber}.xml`);
        if (!file) continue;
        const xml = await file.async("string");
        zip.file(`ppt/slides/slide${slideNumber}.xml`, removeNamedDrawingElements(xml, markerShapes));
    }
    return zip.generateAsync({ type: "nodebuffer" });
}

function moveNamedShapesAfterAnchor(xml, movingNames, anchorName) {
    const names = new Set((movingNames || []).map((name) => safeText(name).trim()).filter(Boolean));
    const anchor = safeText(anchorName).trim();
    if (!names.size || !anchor) return xml;

    const treeMatch = xml.match(/(<p:spTree\b[^>]*>)([\s\S]*?)(<\/p:spTree>)/i);
    if (!treeMatch) return xml;

    const body = treeMatch[2];
    const childPattern = /<p:(sp|pic|cxnSp|graphicFrame|grpSp)\b[\s\S]*?<\/p:\1>/gi;
    const blocks = [...body.matchAll(childPattern)].map((match) => ({
        block: match[0],
        name: getShapeName(match[0]),
        start: match.index,
        end: match.index + match[0].length,
    }));
    const moving = blocks.filter((item) => names.has(item.name));
    const anchorBlock = blocks.find((item) => item.name === anchor);
    if (!moving.length || !anchorBlock) return xml;

    const movingBlocks = new Set(moving.map((item) => item.block));
    const remaining = blocks.filter((item) => !movingBlocks.has(item.block));
    const anchorIndex = remaining.findIndex((item) => item.name === anchor);
    if (anchorIndex < 0) return xml;

    const orderedBlocks = [
        ...remaining.slice(0, anchorIndex + 1),
        ...moving,
        ...remaining.slice(anchorIndex + 1),
    ].map((item) => item.block);

    let rebuiltBody = body;
    for (let index = blocks.length - 1; index >= 0; index -= 1) {
        rebuiltBody = rebuiltBody.slice(0, blocks[index].start) + rebuiltBody.slice(blocks[index].end);
    }
    rebuiltBody = rebuiltBody.replace(/^\s*/, "");
    const indentation = body.match(/\r?\n([ \t]+)<p:/)?.[1] || "";
    const replacement = orderedBlocks.map((block) => indentation + block).join("");
    rebuiltBody = rebuiltBody + replacement;

    return xml.replace(treeMatch[0], treeMatch[1] + rebuiltBody + treeMatch[3]);
}

async function enforceRecordTextAboveImage(filePath, config) {
    const pairs = getRecordLayouts(config)
        .map((layout) => ({
            textShapeNames: (layout.textBindings || [])
                .map((binding) => safeText(binding.shapeName).trim())
                .filter(Boolean),
            imageShapeName: safeText(layout.imageBindings?.[0]?.shapeName).trim(),
        }))
        .filter((pair) => pair.textShapeNames.length && pair.imageShapeName);
    if (!pairs.length) return;

    const zip = await JSZip.loadAsync(fs.readFileSync(filePath));
    let changed = false;
    for (const slidePath of Object.keys(zip.files).filter((name) =>
        /^ppt\/slides\/slide\d+\.xml$/i.test(name)
    )) {
        const file = zip.file(slidePath);
        if (!file) continue;
        const xml = await file.async("string");
        const reordered = pairs.reduce((currentXml, pair) =>
            moveNamedShapesAfterAnchor(currentXml, pair.textShapeNames, pair.imageShapeName), xml
        );
        if (reordered !== xml) {
            zip.file(slidePath, reordered);
            changed = true;
        }
    }
    if (changed) {
        fs.writeFileSync(filePath, await zip.generateAsync({ type: "nodebuffer" }));
    }
}

function replaceShapeText(xml, shapeName, value) {
    const pattern = shapeBlockPattern(shapeName);
    return xml.replace(pattern, (block) => {
        let replaced = false;
        return block.replace(/<a:t\b[^>]*(?:\/>|>[\s\S]*?<\/a:t>)/gi, (textRun) => {
            if (!replaced) {
                replaced = true;
                const open = textRun.match(/^<a:t\b[^>]*\/>/i)?.[0].replace(/\/>$/, ">") ||
                    textRun.match(/^<a:t\b[^>]*>/i)?.[0] ||
                    "<a:t>";
                return `${open}${xmlEscape(value)}</a:t>`;
            }
            const open = textRun.match(/^<a:t\b[^>]*\/>/i)?.[0].replace(/\/>$/, ">") ||
                textRun.match(/^<a:t\b[^>]*>/i)?.[0] ||
                "<a:t>";
            return `${open}</a:t>`;
        });
    });
}

async function applyGeneratedTextBindings(filePath, slidePlan, dimensionFormat = "") {
    const zip = await JSZip.loadAsync(fs.readFileSync(filePath));
    let changed = false;
    const slideFiles = Object.keys(zip.files)
        .filter((name) => /^ppt\/slides\/slide\d+\.xml$/i.test(name))
        .sort((first, second) => getSlideNumber(first) - getSlideNumber(second));
    const usedSlides = new Set();

    for (const item of slidePlan) {
        if (item.type !== "record") continue;
        const bindingNames = (item.layout?.textBindings || [])
            .map((binding) => safeText(binding.shapeName).trim())
            .filter(Boolean);
        let slidePath = null;
        for (const possibleSlidePath of slideFiles) {
            if (usedSlides.has(possibleSlidePath)) continue;
            const possibleFile = zip.file(possibleSlidePath);
            if (!possibleFile) continue;
            const possibleXml = await possibleFile.async("string");
            if (bindingNames.some((shapeName) => shapeBlockPattern(shapeName).test(possibleXml))) {
                slidePath = possibleSlidePath;
                break;
            }
        }
        if (!slidePath) continue;
        usedSlides.add(slidePath);
        const file = zip.file(slidePath);
        if (!file) continue;
        const originalXml = await file.async("string");
        let xml = originalXml;
        for (const binding of item.layout?.textBindings || []) {
            const resolvedValue = resolveTemplateText(
                binding.template,
                item.record,
                item.title,
                dimensionFormat
            );
            xml = replaceShapeText(
                xml,
                binding.shapeName,
                resolvedValue
            );
        }
        if (xml !== originalXml) {
            zip.file(slidePath, xml);
            changed = true;
        }
    }
    if (changed) fs.writeFileSync(filePath, await zip.generateAsync({ type: "nodebuffer" }));
}

async function materializeTemplate(buffer, config) {
    const zip = await JSZip.loadAsync(buffer);
    const layouts = getRecordLayouts(config);
    const changeSlide = async (slideNumber, bindings) => {
        if (!slideNumber) return;
        const file = zip.file(`ppt/slides/slide${slideNumber}.xml`);
        if (!file) return;
        let xml = await file.async("string");
        const layout = layouts.find((item) => item.representativeSlide === slideNumber);
        if (layout?.markerShapes?.length) {
            xml = removeNamedDrawingElements(xml, layout.markerShapes);
        }
        for (const binding of bindings) {
            xml = replaceShapeText(xml, binding.shapeName, binding.template);
        }
        zip.file(`ppt/slides/slide${slideNumber}.xml`, xml);
    };

    if (config.grouping.enabled) {
        await changeSlide(config.grouping.dividerSlide, [
            { shapeName: config.grouping.titleShape, template: "{{GROUP_TITLE}}" },
        ]);
    }
    for (const level of config.groupingLevels || []) {
        if (level.representativeSlide === config.grouping.dividerSlide) continue;
        if (level.titleShape && level.representativeSlide) {
            await changeSlide(level.representativeSlide, [
                { shapeName: level.titleShape, template: "{{GROUP_TITLE}}" },
            ]);
        }
    }
    for (const layout of layouts) {
        await changeSlide(layout.representativeSlide, layout.textBindings);
    }
    return zip.generateAsync({ type: "nodebuffer" });
}

async function createCleanTemplate(templateBuffer, sourceConfig) {
    const zip = await JSZip.loadAsync(templateBuffer);
    const presentationFile = zip.file("ppt/presentation.xml");
    const relationshipsFile = zip.file("ppt/_rels/presentation.xml.rels");
    if (!presentationFile || !relationshipsFile) throw new Error("TEMPLATE_INVALID: presentation relationships are missing.");

    const presentationXml = await presentationFile.async("string");
    const relationshipsXml = await relationshipsFile.async("string");
    const selectedSlides = new Set();
    if (sourceConfig.cover.enabled) selectedSlides.add(sourceConfig.cover.slideNumber);
    if (sourceConfig.grouping.enabled) selectedSlides.add(sourceConfig.grouping.dividerSlide);
    for (const level of sourceConfig.groupingLevels || []) {
        if (Number.isInteger(Number(level.representativeSlide))) selectedSlides.add(Number(level.representativeSlide));
    }
    for (const staticSlide of sourceConfig.staticSlides || []) {
        selectedSlides.add(staticSlide.slideNumber);
    }
    selectedSlides.add(sourceConfig.record.slideNumber);
    for (const layout of sourceConfig.recordLayouts || []) {
        if (Number.isInteger(Number(layout.representativeSlide))) selectedSlides.add(Number(layout.representativeSlide));
    }

    const relationToSlide = new Map();
    for (const relationship of relationshipsXml.match(/<Relationship\b[^>]*>/g) || []) {
        const id = xmlAttribute(relationship, "Id");
        const target = xmlAttribute(relationship, "Target");
        const slideNumber = target?.match(/(?:^|\/)slide(\d+)\.xml$/i)?.[1];
        if (id && slideNumber) relationToSlide.set(id, Number(slideNumber));
    }

    const slideListMatch = presentationXml.match(/(<p:sldIdLst\b[^>]*>)([\s\S]*?)(<\/p:sldIdLst>)/i);
    if (!slideListMatch) throw new Error("TEMPLATE_INVALID: slide list is missing.");
    const selectedSlideIds = (slideListMatch[2].match(/<p:sldId\b[^>]*\/>/gi) || []).filter((slideId) => {
        const relationId = xmlAttribute(slideId, "r:id");
        return selectedSlides.has(relationToSlide.get(relationId));
    });
    if (selectedSlideIds.length === 0) throw new Error("TEMPLATE_CONFIG_INVALID: no mapped slides were selected.");

    zip.file(
        "ppt/presentation.xml",
        presentationXml.replace(slideListMatch[0], `${slideListMatch[1]}${selectedSlideIds.join("")}${slideListMatch[3]}`)
    );
    return zip.generateAsync({ type: "nodebuffer" });
}

export async function analyzeAndRegisterTemplate({
    buffer,
    fileName,
    templateId,
    apiKey,
    model,
    dataContext = null,
}) {
    if (!buffer?.length) throw new Error("TEMPLATE_REQUIRED: upload a .pptx template.");
    if (!/\.pptx$/i.test(fileName || "")) throw new Error("TEMPLATE_INVALID: only .pptx templates are supported.");
    if (!apiKey) throw new Error("OPENAI_API_KEY_NOT_CONFIGURED: OPENAI_API_KEY is not configured in the environment.");

    const baseId = slugify(templateId || path.basename(fileName, path.extname(fileName)));
    if (!isSafeId(baseId)) throw new Error("TEMPLATE_CONFIG_INVALID: templateId contains unsupported characters.");

    const descriptor = await inspectTemplateBuffer(buffer);
    const analysisInput = {
        descriptor,
        dataContext: dataContext || null,
        templateFileName: safeText(fileName),
    };
    const requestBody = {
        model: model || process.env.OPENAI_MODEL || "gpt-6-luna",
        instructions: analysisInstructions(dataContext),
        input: JSON.stringify(analysisInput),
        max_output_tokens: 5000,
        stream: false,
        text: {
            verbosity: "low",
            format: {
                type: "json_schema",
                name: "ppt_template_analysis",
                strict: true,
                schema: templateAnalysisSchema,
            },
        },
    };

    const response = await axios.post(OPENAI_RESPONSES_URL, requestBody, {
        headers: { Authorization: `Bearer ${apiKey}`, "Content-Type": "application/json" },
        timeout: 120000,
    });
    let rawAnalysis;
    try {
        rawAnalysis = JSON.parse(extractResponseText(response.data));
    } catch {
        throw new Error("TEMPLATE_ANALYSIS_FAILED: OpenAI returned invalid template mapping JSON.");
    }

    const id = getNextTemplateId(baseId);
    if (!isSafeId(id)) throw new Error("TEMPLATE_CONFIG_INVALID: generated templateId contains unsupported characters.");
    if (id !== baseId) {
        console.log(`[TEMPLATE-PPT] Template ID already exists. Registering uploaded template as ${id}.`);
    }
    const sourceConfig = normalizeAnalysis(rawAnalysis, descriptor, id, { fileName, dataContext });
    const directory = path.join(TEMPLATE_REGISTRY_DIR, id);
    ensureDirectory(directory);
    const materializedBuffer = await materializeTemplate(buffer, sourceConfig);
    const cleanTemplateBuffer = await createCleanTemplate(materializedBuffer, sourceConfig);
    // The cleaned package keeps the vendor's physical slide XML numbers so
    // all relationships remain intact. Keep those source slide numbers in
    // config.json while the presentation slide list exposes only the mapped
    // cover/divider/record-layout slides.
    const config = sourceConfig;
    const slideMap = buildTemplateSlideMap(descriptor, config);
    fs.writeFileSync(path.join(directory, "template.pptx"), cleanTemplateBuffer);
    fs.writeFileSync(path.join(directory, "original-template.pptx"), buffer);
    fs.writeFileSync(path.join(directory, "mapped-source-template.pptx"), materializedBuffer);
    fs.writeFileSync(path.join(directory, "config.json"), JSON.stringify(config, null, 2), "utf8");
    fs.writeFileSync(
        path.join(directory, "analysis.json"),
        JSON.stringify({ descriptor, analysis: rawAnalysis, sourceConfig, config, cleanedSlideCount: new Set([
            ...(sourceConfig.cover.enabled ? [sourceConfig.cover.slideNumber] : []),
            ...(sourceConfig.grouping.enabled ? [sourceConfig.grouping.dividerSlide] : []),
            ...(sourceConfig.groupingLevels || []).map((item) => item.representativeSlide),
            ...(sourceConfig.staticSlides || []).map((item) => item.slideNumber),
            sourceConfig.record.slideNumber,
            ...(sourceConfig.recordLayouts || []).map((item) => item.representativeSlide),
        ]).size }, null, 2),
        "utf8"
    );

    return { templateId: id, config, sourceConfig, descriptor, rawAnalysis, cleanTemplateBuffer, slideMap };
}

export async function getTemplateConfig(templateId) {
    if (!isSafeId(templateId)) throw new Error("TEMPLATE_CONFIG_INVALID: invalid templateId.");
    const directory = path.join(TEMPLATE_REGISTRY_DIR, templateId);
    const configPath = path.join(directory, "config.json");
    const templatePath = path.join(directory, "template.pptx");
    if (!fs.existsSync(configPath) || !fs.existsSync(templatePath)) {
        throw new Error(`TEMPLATE_NOT_FOUND: template "${templateId}" is not registered.`);
    }
    let config;
    try {
        config = upgradeTemplateConfig(JSON.parse(fs.readFileSync(configPath, "utf8")));
    } catch {
        throw new Error("TEMPLATE_CONFIG_INVALID: config.json is not valid JSON.");
    }
    return { directory, config, templatePath };
}

export function listRegisteredTemplates() {
    if (!fs.existsSync(TEMPLATE_REGISTRY_DIR)) return [];
    return fs.readdirSync(TEMPLATE_REGISTRY_DIR, { withFileTypes: true })
        .filter((entry) => entry.isDirectory())
        .map((entry) => entry.name)
        .filter((id) => isSafeId(id));
}

function previewImageMime(mediaTarget) {
    const extension = path.extname(safeText(mediaTarget)).toLowerCase();
    return {
        ".jpg": "image/jpeg",
        ".jpeg": "image/jpeg",
        ".png": "image/png",
        ".gif": "image/gif",
        ".svg": "image/svg+xml",
        ".webp": "image/webp",
    }[extension] || null;
}

function buildPreviewText(shape, slideSizeEmu, previewWidth, previewHeight) {
    const text = safeText(shape?.text).trim();
    const position = shape?.position;
    if (!text || !position) return "";

    const sourceWidth = Number(slideSizeEmu?.width || 0) || 1;
    const sourceHeight = Number(slideSizeEmu?.height || 0) || 1;
    const x = Math.max(0, Math.round((Number(position.x || 0) / sourceWidth) * previewWidth));
    const y = Math.max(12, Math.round(((Number(position.y || 0) + Number(position.cy || 0)) / sourceHeight) * previewHeight));
    const fontSize = Math.max(
        10,
        Math.min(56, Math.round((Number(position.cy || 0) / sourceHeight) * previewHeight * 0.55))
    );
    const lines = text.split(/\r?\n/).slice(0, 6);
    const tspans = lines.map((line, index) =>
        `<tspan x="${x}" dy="${index === 0 ? 0 : fontSize}">${xmlEscape(line)}</tspan>`
    ).join("");

    return `<text x="${x}" y="${y}" font-family="Arial, sans-serif" font-size="${fontSize}" fill="#111111" stroke="#ffffff" stroke-width="${Math.max(0.5, fontSize / 14)}" paint-order="stroke" stroke-linejoin="round">${tspans}</text>`;
}

async function createTemplatePreview(templatePath, previewPath) {
    const templateBuffer = fs.readFileSync(templatePath);
    const zip = await JSZip.loadAsync(templateBuffer);
    const descriptor = await inspectTemplateBuffer(templateBuffer);
    const firstSlide = descriptor.slides?.[0] || null;
    const sourceWidth = Number(descriptor.slideSizeEmu?.width || 0) || 16;
    const sourceHeight = Number(descriptor.slideSizeEmu?.height || 0) || 9;
    const previewWidth = 960;
    const previewHeight = Math.max(540, Math.round(previewWidth * sourceHeight / sourceWidth));
    const imageElements = [];

    for (const picture of firstSlide?.pictures || []) {
        const mediaType = previewImageMime(picture.mediaTarget);
        const mediaFile = picture.mediaTarget ? zip.file(picture.mediaTarget) : null;
        if (!mediaType || !mediaFile || !picture.position) continue;
        const mediaBuffer = await mediaFile.async("nodebuffer");
        const x = Math.round((Number(picture.position.x || 0) / sourceWidth) * previewWidth);
        const y = Math.round((Number(picture.position.y || 0) / sourceHeight) * previewHeight);
        const width = Math.max(1, Math.round((Number(picture.position.cx || 0) / sourceWidth) * previewWidth));
        const height = Math.max(1, Math.round((Number(picture.position.cy || 0) / sourceHeight) * previewHeight));
        imageElements.push(
            `<image href="data:${mediaType};base64,${mediaBuffer.toString("base64")}" x="${x}" y="${y}" width="${width}" height="${height}" preserveAspectRatio="xMidYMid slice"/>`
        );
    }

    const textElements = (firstSlide?.textShapes || [])
        .map((shape) => buildPreviewText(shape, descriptor.slideSizeEmu, previewWidth, previewHeight))
        .filter(Boolean)
        .join("");
    const fallbackText = imageElements.length || textElements
        ? ""
        : `<text x="40" y="80" font-family="Arial, sans-serif" font-size="34" fill="#555555">Template preview</text>`;
    const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="${previewWidth}" height="${previewHeight}" viewBox="0 0 ${previewWidth} ${previewHeight}"><rect width="100%" height="100%" fill="#ffffff"/>${imageElements.join("")}${textElements}${fallbackText}</svg>`;

    await sharp(Buffer.from(svg)).png().toFile(previewPath);
}

export async function getTemplatePreviewPath(templateId) {
    const registered = await getTemplateConfig(templateId);
    const previewPath = path.join(registered.directory, "preview.png");
    const templateStat = fs.statSync(registered.templatePath);
    const previewStat = fs.existsSync(previewPath) ? fs.statSync(previewPath) : null;
    if (!previewStat || previewStat.mtimeMs < templateStat.mtimeMs) {
        const workspace = createRequestTempDirectory("ooh-template-preview-");
        try {
            const stagedPreview = path.join(workspace.directory, "preview.png");
            await createTemplatePreview(registered.templatePath, stagedPreview);
            await fs.promises.rename(stagedPreview, previewPath);
        } catch (error) {
            console.error(`[TEMPLATE-PPT] Preview generation failed for ${templateId}`, error);
            throw error;
        } finally {
            await workspace.cleanup();
        }
    }
    return previewPath;
}

export function getTemplatePptJobDirectory(genId) {
    if (!/^GEN\d{14}(?:-\d{1,4})?$/i.test(safeText(genId))) return null;
    return path.join(TEMPLATE_PPT_JOBS_DIR, genId);
}

export function saveTemplatePptJobArtifacts(genId, { inputBuffer, inputFileName, dataBuffer, dataFileName, result }) {
    const directory = getTemplatePptJobDirectory(genId);
    if (!directory) throw new Error("GENERATION_ID_INVALID: invalid GENID.");
    const inputDirectory = path.join(directory, "input");
    const outputDirectory = path.join(directory, "output");
    ensureDirectory(inputDirectory);
    ensureDirectory(outputDirectory);

    if (inputBuffer) {
        fs.writeFileSync(path.join(inputDirectory, safeFileName(inputFileName, "vendor-template.pptx")), inputBuffer);
    }
    if (dataBuffer) {
        fs.writeFileSync(path.join(inputDirectory, safeFileName(dataFileName, "data.json")), dataBuffer);
    }
    if (result?.config) {
        fs.writeFileSync(path.join(outputDirectory, "config.json"), JSON.stringify(result.config, null, 2), "utf8");
    }
    if (result?.rawAnalysis || result?.descriptor) {
        fs.writeFileSync(
            path.join(outputDirectory, "analysis.json"),
            JSON.stringify({ descriptor: result.descriptor, analysis: result.rawAnalysis, sourceConfig: result.sourceConfig, config: result.config }, null, 2),
            "utf8"
        );
    }
    if (result?.slideMap) {
        fs.writeFileSync(
            path.join(outputDirectory, "template-review.json"),
            JSON.stringify(result.slideMap, null, 2),
            "utf8"
        );
    }
    if (result?.templateId) {
        const registeredTemplate = path.join(TEMPLATE_REGISTRY_DIR, result.templateId, "template.pptx");
        if (fs.existsSync(registeredTemplate)) fs.copyFileSync(registeredTemplate, path.join(outputDirectory, "mapped-template.pptx"));
    }
    return { directory, inputDirectory, outputDirectory };
}

function getNestedValue(record, key) {
    return safeText(key).split(".").reduce((value, part) => {
        if (value === null || value === undefined) return undefined;
        const arrayMatch = part.match(/^(\w+)\[(\d+)\]$/);
        if (arrayMatch) return value[arrayMatch[1]]?.[Number(arrayMatch[2])];
        return value[part];
    }, record);
}

function normalizeGroupValue(value, fallback) {
    const display = safeText(value).trim();
    return {
        key: display.toLowerCase().replace(/\s+/g, " ") || fallback.toLowerCase(),
        display: display || fallback,
    };
}

export function hasGroupingData(records, config) {
    if (!config?.grouping?.enabled) return false;
    const field = safeText(config.grouping.field).trim();
    if (!field || !Array.isArray(records)) return false;
    return records.some((record) => safeText(getNestedValue(record, field)).trim() !== "");
}

function buildGroups(records, config) {
    const groups = new Map();
    for (const record of records) {
        const normalized = normalizeGroupValue(getNestedValue(record, config.grouping.field), config.grouping.fallback);
        if (!groups.has(normalized.key)) groups.set(normalized.key, { ...normalized, records: [] });
        groups.get(normalized.key).records.push(record);
    }
    return [...groups.values()];
}

function matchesLayoutCondition(record, groupTitle, conditions = {}) {
    const imageCount = Array.isArray(record?.images) ? record.images.length : 0;
    if (conditions.minImages !== undefined && imageCount < Number(conditions.minImages)) return false;
    if (conditions.maxImages !== undefined && imageCount > Number(conditions.maxImages)) return false;
    if (conditions.groupTitle && groupTitle && !sectionLabelsMatch(conditions.groupTitle, groupTitle)) return false;
    for (const field of TEMPLATE_GROUP_FIELDS) {
        if (conditions[field] !== undefined && conditions[field] !== null &&
            !sectionLabelsMatch(conditions[field], getNestedValue(record, field))) {
            return false;
        }
    }
    return true;
}

function selectRecordLayout(record, config, groupTitle = "") {
    const layouts = getRecordLayouts(config);
    const matching = layouts.filter((layout) => matchesLayoutCondition(record, groupTitle, layout.conditions));
    if (matching.length) {
        return matching.sort((first, second) => {
            const firstSpecificity = Object.keys(first.conditions || {}).length + (first.isDefault ? 0 : 1);
            const secondSpecificity = Object.keys(second.conditions || {}).length + (second.isDefault ? 0 : 1);
            return secondSpecificity - firstSpecificity;
        })[0];
    }
    return layouts.find((layout) => layout.isDefault) || layouts[0];
}

function getGroupingDataWarnings(records, config) {
    if (!config.grouping?.enabled) return [];
    const field = safeText(config.grouping.field).trim();
    const values = records
        .map((record) => safeText(getNestedValue(record, field)).trim())
        .filter(Boolean);
    if (!values.length) {
        return [{
            code: "GROUPING_FIELD_EMPTY",
            field,
            message: `Grouping is enabled for "${field}", but no records contain that field; the group divider slide will be skipped.`,
        }];
    }
    const distinct = new Set(values.map((value) => normalizeComparableText(value)));
    if (distinct.size === 1) {
        return [{
            code: "GROUPING_SINGLE_VALUE",
            field,
            value: values[0],
            message: `Grouping is enabled for "${field}", but all records have the same value "${values[0]}".`,
        }];
    }
    return [];
}

function dimensionNumber(value, decimalPlaces = null) {
    const numeric = numberValue(value);
    if (numeric === null) return safeText(value).trim();
    if (decimalPlaces !== null) return numeric.toFixed(decimalPlaces);
    return String(numeric);
}

function formatRecordDimension(record, format = "") {
    const length = firstRecordValue(record, ["length", "Length"], "");
    const width = firstRecordValue(record, ["width", "Width"], "");
    const quantity = numberValue(firstRecordValue(record, ["quantity", "Quantity", "Qty"], ""));
    if (length === "" || width === "") return "";

    const formatText = safeText(format).trim();
    if (!formatText) {
        const dimensions = `${safeText(length).trim()}x${safeText(width).trim()}`;
        return quantity !== null && quantity > 1 ? `${dimensions}x${quantity}` : dimensions;
    }

    const separatorMatch = formatText.match(/\s*x\s*/i);
    if (!separatorMatch) return `${safeText(length).trim()}x${safeText(width).trim()}`;
    const leftFormat = formatText.slice(0, separatorMatch.index).trim();
    const rightFormat = formatText.slice(separatorMatch.index + separatorMatch[0].length).trim();
    const leftMatch = leftFormat.match(/^(\d+(?:\.\d+)?)(?:\s*([a-zA-Z]+))?$/);
    const rightMatch = rightFormat.match(/^(\d+(?:\.\d+)?)(?:\s*([a-zA-Z]+))?$/);
    if (!leftMatch || !rightMatch) return `${safeText(length).trim()}x${safeText(width).trim()}`;

    const leftDecimals = leftMatch[1].includes(".") ? leftMatch[1].split(".")[1].length : 0;
    const rightDecimals = rightMatch[1].includes(".") ? rightMatch[1].split(".")[1].length : 0;
    const leftUnit = leftMatch[2] || "";
    const rightUnit = rightMatch[2] || "";
    const left = `${dimensionNumber(length, leftDecimals || null)}${leftUnit ? ` ${leftUnit}` : ""}`;
    const right = `${dimensionNumber(width, rightDecimals || null)}${rightUnit ? ` ${rightUnit}` : ""}`;
    const dimensions = `${left}${separatorMatch[0]}${right}`;
    return quantity !== null && quantity > 1
        ? `${dimensions}${separatorMatch[0]}${quantity}`
        : dimensions;
}

function displayRecordValue(record, token, dimensionFormat = "") {
    const availability = firstRecordValue(record, [
        "availability",
        "Availability",
        "stockavailability",
        "StockAvailability",
        "stock_availability",
        "inventoryStatus",
        "InventoryStatus",
        "status",
        "Status",
    ], "");
    const values = {
        SITE_NAME: record.siteName || record.address || "",
        ADDRESS: record.address || "",
        DIMENSION: formatRecordDimension(
            record,
            dimensionFormat || safeText(record.mediaDimensionFormat).trim()
        ),
        MEDIA_TYPE: record.mediaType,
        CITY: record.city,
        STATE: record.state,
        DISTRICT: record.district,
        LIT: record.lit,
        AVAILABILITY: availability,
        STOCKAVAILABILITY: availability,
        STATUS: firstRecordValue(record, ["status", "Status"], availability),
        INVENTORYSTATUS: availability,
    };
    const normalizedToken = safeText(token).trim().replace(/^\{\{?/, "").replace(/\}?\}$/, "").toUpperCase();
    const directValue = values[normalizedToken];
    if (directValue !== undefined) return safeText(directValue);
    const nestedValue = getNestedValue(record, token);
    if (nestedValue !== undefined && nestedValue !== null) return safeText(nestedValue);

    // Template analysis may describe uploaded fields under sourceData even
    // when the normalized record keeps those fields at the top level.
    // Support both shapes so mapped values are not rendered as blank.
    const sourceDataField = safeText(token).trim().match(/^sourceData\.(.+)$/i)?.[1];
    if (sourceDataField) {
        const topLevelValue = getNestedValue(record, sourceDataField);
        if (topLevelValue !== undefined && topLevelValue !== null) return safeText(topLevelValue);
    }

    return safeText(nestedValue);
}

function resolveTemplateText(template, record, groupTitle = "", dimensionFormat = "") {
    return safeText(template).replace(/\{\{?\s*([^{}]+?)\s*\}\}?/g, (_, token) => {
        if (safeText(token).trim().toUpperCase() === "GROUP_TITLE") return groupTitle;
        return displayRecordValue(record, token, dimensionFormat);
    });
}

function getImageShapeSelector(recordConfig) {
    const name = safeText(recordConfig?.imageShape).trim();
    if (!name) return name;
    const nameIdx = Number(recordConfig?.imageShapeIndex);
    return Number.isInteger(nameIdx) && nameIdx > 0
        ? { name, nameIdx }
        : name;
}

function getImageBindingSelector(binding) {
    const name = safeText(binding?.shapeName).trim();
    const nameIdx = Number(binding?.shapeNameIdx);
    return Number.isInteger(nameIdx) && nameIdx > 0 ? { name, nameIdx } : name;
}

function getLayoutImageAspect(descriptor, layout, binding) {
    const slide = descriptor?.slides?.find((item) =>
        item.slideNumber === Number(layout?.representativeSlide)
    );
    if (!slide) return null;
    const matchingPictures = (slide.pictures || []).filter((picture) =>
        picture.shapeName === binding.shapeName
    );
    const picture = matchingPictures[Number(binding.shapeNameIdx) || 0] || matchingPictures[0];
    if (!picture?.position?.cx || !picture?.position?.cy) return null;
    return Number(picture.position.cx) / Number(picture.position.cy);
}

function findStoredImage(importDirectory, imageName) {
    const imagesDirectory = path.join(importDirectory, "images");
    if (!imageName || !fs.existsSync(imagesDirectory)) return null;
    const requested = path.basename(safeText(imageName));
    const names = fs.readdirSync(imagesDirectory);
    const exactName = names.find((name) => name === requested);
    const prefixedName = names.find((name) => name.endsWith(`_${requested}`));
    const extension = path.extname(requested);
    const stem = path.basename(requested, extension);
    const escapeRegex = (value) => value.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
    const slideVariantPattern = stem && extension
        ? new RegExp(
            `(?:^|_)${escapeRegex(stem)}_slide\\d+${escapeRegex(extension)}$`,
            "i"
        )
        : null;
    const slideVariantName = slideVariantPattern
        ? names.find((name) => slideVariantPattern.test(name))
        : null;
    const match = exactName || prefixedName || slideVariantName;
    if (!match) return null;
    const candidate = path.join(imagesDirectory, match);
    return fs.statSync(candidate).size <= MAX_IMAGE_BYTES ? candidate : null;
}

function allowedRemoteImage(url) {
    let parsed;
    try {
        parsed = new URL(url);
    } catch {
        return false;
    }
    if (!/^https?:$/.test(parsed.protocol)) return false;
    const configuredHosts = safeText(process.env.PPT_IMAGE_ALLOWED_HOSTS)
        .split(",")
        .map((host) => host.trim().toLowerCase())
        .filter(Boolean);
    const allowedHosts = configuredHosts.length
        ? configuredHosts
        : [
            "pptooh.inventive.in",
            "betaoohsuite.efoxtechnologies.com",
            "beta.api.weboohsuite.efoxtechnologies.com",
        ];
    return allowedHosts.includes(parsed.hostname.toLowerCase());
}

async function optimizeImage(buffer, { fit = "cover", targetAspect = null } = {}) {
    let width = IMAGE_MAX_WIDTH;
    let height = IMAGE_MAX_HEIGHT;
    if (Number.isFinite(Number(targetAspect)) && Number(targetAspect) > 0) {
        if (Number(targetAspect) >= 1) height = Math.max(1, Math.round(width / Number(targetAspect)));
        else width = Math.max(1, Math.round(height * Number(targetAspect)));
    }
    return sharp(buffer, { failOn: "none" })
        .rotate()
        .resize({
            width,
            height,
            fit: fit === "contain" ? "contain" : "cover",
            withoutEnlargement: false,
            background: "#ffffff",
        })
        .flatten({ background: "#ffffff" })
        .jpeg({ quality: 88, mozjpeg: true, chromaSubsampling: "4:4:4" })
        .toBuffer();
}

async function loadImageBuffer(record, importDirectory, sourceIndex = 0) {
    const imageCandidates = Array.isArray(record.images) ? record.images : [];
    const sourceImportDirectory = isSafeOutputId(record.sourceImportId)
        ? path.join(IMPORTS_DIR, record.sourceImportId)
        : null;
    const sourceDirectories = [...new Set([
        record.__sourceDirectory,
        sourceImportDirectory,
        importDirectory,
    ].filter(Boolean))];
    const candidates = imageCandidates[sourceIndex] ? [imageCandidates[sourceIndex]] : [];
    for (const image of candidates) {
        for (const sourceDirectory of sourceDirectories) {
            const localPath = findStoredImage(sourceDirectory, image.imageName);
            if (localPath) return { buffer: fs.readFileSync(localPath), source: localPath };
        }

        const imageUrl = safeText(image.imageUrl).trim();
        if (!imageUrl || !allowedRemoteImage(imageUrl)) continue;
        try {
            const response = await axios.get(imageUrl, {
                responseType: "arraybuffer",
                timeout: 30000,
                maxContentLength: MAX_IMAGE_BYTES,
                maxBodyLength: MAX_IMAGE_BYTES,
                validateStatus: (status) => status >= 200 && status < 300,
            });
            const contentType = safeText(response.headers["content-type"]).toLowerCase();
            if (contentType && !contentType.startsWith("image/")) continue;
            return { buffer: Buffer.from(response.data), source: imageUrl };
        } catch (error) {
            console.warn("[TEMPLATE-PPT] Image download failed", { imageUrl, message: error.message });
        }
    }
    return null;
}

function getResultRecords(result) {
    if (Array.isArray(result?.records)) return result.records;
    if (Array.isArray(result?.media)) return result.media;
    // Support the API response envelope used by the media-details endpoint.
    // Its records are returned under `Data` rather than `records`/`media`.
    if (Array.isArray(result?.Data)) return result.Data;
    if (Array.isArray(result?.data)) return result.data;
    return [];
}

function firstRecordValue(record, aliases, fallback = null) {
    for (const alias of aliases) {
        if (!Object.prototype.hasOwnProperty.call(record || {}, alias)) continue;
        const value = record[alias];
        if (value !== null && value !== undefined && safeText(value).trim() !== "") return value;
    }
    return fallback;
}

function extractImageUrl(value) {
    const text = safeText(value).trim();
    if (!text) return "";

    // Accept both a normal URL and Markdown links such as [label](https://...).
    const markdownUrl = text.match(/\]\((https?:\/\/[^)\s]+)\)/i)?.[1];
    const plainUrl = text.match(/https?:\/\/[^\s)\]]+/i)?.[0];
    const imageReference = safeText(markdownUrl || plainUrl || text).replace(/[),.;]+$/, "");
    if (/^https?:\/\//i.test(imageReference)) {
        return imageReference.replace(/([^:]\/)\/{2,}/g, "$1");
    }

    // Some media APIs return paths such as /images/MediaImages/file.jpg.
    // Resolve those paths to the configured media-image host before applying
    // the remote-host allowlist.
    const baseUrl = safeText(process.env.PPT_IMAGE_BASE_URL).trim() || DEFAULT_IMAGE_BASE_URL;
    try {
        return new URL(imageReference, `${baseUrl.replace(/\/+$/, "")}/`).toString();
    } catch {
        return imageReference;
    }
}

function normalizeJsonImages(record) {
    let rawImages = firstRecordValue(record, ["images", "Images"], []);
    if (!Array.isArray(rawImages)) rawImages = rawImages ? [rawImages] : [];

    if (!rawImages.length) {
        const legacyImage = firstRecordValue(record, [
            "MediaImage",
            "mediaImage",
            "mediaimage",
            "imageUrl",
            "ImageUrl",
            "Image URL",
            "Image",
            "image",
        ], "");
        if (Array.isArray(legacyImage)) rawImages = legacyImage;
        else if (legacyImage) rawImages = [legacyImage];
    }

    return rawImages
        .map((image) => {
            const imageRecord = image && typeof image === "object" ? image : {};
            const imageUrl = extractImageUrl(
                typeof image === "string"
                    ? image
                    : firstRecordValue(imageRecord, [
                        "imageUrl",
                        "ImageUrl",
                        "Image URL",
                        "url",
                        "MediaImage",
                        "mediaImage",
                        "mediaimage",
                    ], "")
            );
            const imageName = firstRecordValue(imageRecord, ["imageName", "ImageName", "fileName", "FileName"], "")
                || (() => {
                    try {
                        return imageUrl ? path.basename(new URL(imageUrl).pathname) : "";
                    } catch {
                        return "";
                    }
                })();
            return {
                ...imageRecord,
                imageName,
                ...(imageUrl ? { imageUrl } : {}),
            };
        })
        .filter((image) => image.imageName || image.imageUrl);
}

function normalizeJsonRecord(record, index) {
    const source = record && typeof record === "object" ? record : {};
    const normalized = {
        ...source,
        serialNo: firstRecordValue(source, ["serialNo", "SerialNo", "SrNo", "Sr No", "sr_no", "id"], index + 1),
        mediaId: firstRecordValue(source, ["mediaId", "MediaId", "MediaID"], ""),
        code: firstRecordValue(source, ["code", "Code"], ""),
        genre: firstRecordValue(source, ["genre", "Genre"], "Outdoor Media"),
        mediaType: firstRecordValue(source, ["mediaType", "MediaType", "Media Type", "Media"], ""),
        state: firstRecordValue(source, ["state", "State"], ""),
        district: firstRecordValue(source, ["district", "District"], ""),
        city: firstRecordValue(source, ["city", "City"], ""),
        area: firstRecordValue(source, ["area", "Area"], ""),
        address: firstRecordValue(source, ["address", "Address", "landmark", "Landmark"], ""),
        siteName: firstRecordValue(source, ["siteName", "SiteName", "site_name", "sideName", "SideName"], ""),
        latitude: firstRecordValue(source, ["latitude", "Latitude", "lat", "Lat"], null),
        longitude: firstRecordValue(source, ["longitude", "Longitude", "lng", "Long", "Lng"], null),
        lit: firstRecordValue(source, ["lit", "Lit", "lighting", "Lighting"], ""),
        length: firstRecordValue(source, ["length", "Length"], ""),
        width: firstRecordValue(source, ["width", "Width"], ""),
        availability: firstRecordValue(source, [
            "availability",
            "Availability",
            "stockavailability",
            "StockAvailability",
            "stock_availability",
            "inventoryStatus",
            "InventoryStatus",
            "status",
            "Status",
        ], ""),
        status: firstRecordValue(source, ["status", "Status"], firstRecordValue(source, [
            "availability",
            "Availability",
            "stockavailability",
            "StockAvailability",
            "stock_availability",
            "inventoryStatus",
            "InventoryStatus",
        ], "")),
        quantity: firstRecordValue(source, ["quantity", "Quantity"], 1),
        areaSqft: firstRecordValue(source, ["areaSqft", "AreaSqft", "Area_SQFT", "Area SQFT", "Area_Sqft"], ""),
        mediaDimensionFormat: firstRecordValue(source, [
            "mediaDimensionFormat",
            "MediaDimensionFormat",
            "meidaDimensionFormat",
            "MeidaDimensionFormat",
        ], ""),
        images: normalizeJsonImages(source),
    };

    if (!normalized.siteName) normalized.siteName = normalized.address || "";
    if (!normalized.address) normalized.address = normalized.siteName || "";
    return normalized;
}

export function readJsonDataRecords(buffer, fileName = "data.json") {
    if (!buffer?.length) throw new Error("DATA_REQUIRED: JSON data file is empty.");
    if (!/\.json$/i.test(fileName)) throw new Error("DATA_INVALID: only .json data files are supported.");

    let parsed;
    try {
        parsed = JSON.parse(Buffer.from(buffer).toString("utf8"));
    } catch {
        throw new Error("DATA_INVALID: uploaded JSON is not valid JSON.");
    }

    let records = getResultRecords(parsed);
    if (!records.length && Array.isArray(parsed)) records = parsed;
    if (!records.length && parsed && typeof parsed === "object" && !Array.isArray(parsed)) {
        // Also accept a single media object without a records/media wrapper.
        records = [parsed];
    }
    if (!records.length) throw new Error("NO_RECORDS: JSON data file contains no records or media array.");

    return {
        sourceId: safeText(parsed?.importId || parsed?.ImportId).trim() || slugify(path.basename(fileName, path.extname(fileName)), "json-data"),
        records: records.map((record, index) => normalizeJsonRecord(record, index)),
    };
}

export function readImportDataRecords(importIds, ownership = {}) {
    const ids = [...new Set((Array.isArray(importIds) ? importIds : [])
        .map((value) => safeText(value).trim())
        .filter(Boolean))];
    if (!ids.length) throw new Error("IMPORTS_REQUIRED: select at least one completed Import ID.");

    const expectedCompanyId = safeText(ownership.companyId).trim();
    const expectedUserId = safeText(ownership.userId).trim();

    const records = [];
    for (const importId of ids) {
        if (!isSafeOutputId(importId)) {
            throw new Error("IMPORT_INVALID: invalid Import ID \"" + importId + "\".");
        }
        const importDirectory = path.join(IMPORTS_DIR, importId);
        const resultPath = path.join(importDirectory, "result.json");
        if (!fs.existsSync(resultPath)) {
            throw new Error("IMPORT_NOT_FOUND: completed result was not found for \"" + importId + "\".");
        }

        let status = {};
        let request = {};
        let result;
        try {
            const statusPath = path.join(importDirectory, "status.json");
            const requestPath = path.join(importDirectory, "request.json");
            if (fs.existsSync(statusPath)) status = JSON.parse(fs.readFileSync(statusPath, "utf8"));
            if (fs.existsSync(requestPath)) request = JSON.parse(fs.readFileSync(requestPath, "utf8"));
            result = JSON.parse(fs.readFileSync(resultPath, "utf8"));
        } catch {
            throw new Error("IMPORT_INVALID: result.json is not valid for \"" + importId + "\".");
        }
        if (status.status && status.status !== "completed") {
            throw new Error("IMPORT_NOT_COMPLETED: Import \"" + importId + "\" is not completed.");
        }
        const audit = result?.audit || {};
        const requestMetadata = request?.metadata || {};
        const storedCompanyId = safeText(status.companyId || audit.companyId || requestMetadata.companyId).trim();
        const storedUserId = safeText(status.userId || audit.userId || requestMetadata.userId).trim();
        if (expectedCompanyId && storedCompanyId !== expectedCompanyId) {
            throw new Error("IMPORT_FORBIDDEN: Import \"" + importId + "\" does not belong to the selected company.");
        }
        if (expectedUserId && storedUserId !== expectedUserId) {
            throw new Error("IMPORT_FORBIDDEN: Import \"" + importId + "\" was created by another user.");
        }
        const importRecords = getResultRecords(result);
        if (!importRecords.length) {
            throw new Error("NO_RECORDS: No data was found for this presentation.");
        }

        importRecords.forEach((record) => {
            records.push({
                serialNo: record.serialNo ?? record.id ?? records.length + 1,
                ...record,
                siteName: record.siteName || record.address || "",
                images: Array.isArray(record.images) ? record.images : [],
                sourceImportId: importId,
                __sourceDirectory: importDirectory,
            });
        });
    }

    return {
        sourceId: ("combined-" + slugify(ids.join("-"), "imports")).slice(0, 95),
        importIds: ids,
        records,
    };
}

export function findImportIdsByMainVendorImportId(mainVendorImportId, ownership = {}) {
    const mainId = safeText(mainVendorImportId).trim();
    if (!isSafeOutputId(mainId)) {
        throw new Error(`MAIN_VENDOR_IMPORT_INVALID: invalid MainVendorImportID "${mainId}".`);
    }
    if (!fs.existsSync(IMPORTS_DIR)) return [];

    const expectedCompanyId = safeText(ownership.companyId).trim();
    const expectedUserId = safeText(ownership.userId).trim();
    const matches = [];
    for (const entry of fs.readdirSync(IMPORTS_DIR, { withFileTypes: true })) {
        if (!entry.isDirectory() || !isSafeOutputId(entry.name) || entry.name === mainId) continue;
        const directory = path.join(IMPORTS_DIR, entry.name);
        try {
            const status = fs.existsSync(path.join(directory, "status.json"))
                ? JSON.parse(fs.readFileSync(path.join(directory, "status.json"), "utf8"))
                : {};
            const request = fs.existsSync(path.join(directory, "request.json"))
                ? JSON.parse(fs.readFileSync(path.join(directory, "request.json"), "utf8"))
                : {};
            const result = fs.existsSync(path.join(directory, "result.json"))
                ? JSON.parse(fs.readFileSync(path.join(directory, "result.json"), "utf8"))
                : {};
            const audit = result?.audit || {};
            const requestMetadata = request?.metadata || {};
            const storedMainId = safeText(
                status.mainVendorImportId ||
                audit.mainVendorImportId ||
                request.mainVendorImportId ||
                requestMetadata.mainVendorImportId
            ).trim();
            if (storedMainId !== mainId) continue;

            const storedCompanyId = safeText(status.companyId || audit.companyId || requestMetadata.companyId).trim();
            const storedUserId = safeText(status.userId || audit.userId || requestMetadata.userId).trim();
            if (expectedCompanyId && storedCompanyId !== expectedCompanyId) continue;
            if (expectedUserId && storedUserId !== expectedUserId) continue;
            matches.push({
                importId: entry.name,
                status: status.status || null,
                createdAt: status.createdAt || request.createdAt || null,
            });
        } catch {
            // Ignore incomplete or malformed historical import folders.
        }
    }

    return matches
        .sort((first, second) =>
            String(first.createdAt || "").localeCompare(String(second.createdAt || "")) ||
            first.importId.localeCompare(second.importId)
        )
        .map((item) => item.importId);
}

export function readMainVendorImportDataRecords(mainVendorImportId, ownership = {}) {
    const importIds = findImportIdsByMainVendorImportId(mainVendorImportId, ownership);
    if (!importIds.length) {
        throw new Error(`MAIN_VENDOR_IMPORT_NOT_FOUND: no imports were found for MainVendorImportID "${safeText(mainVendorImportId).trim()}".`);
    }
    return readImportDataRecords(importIds, ownership);
}

function excelHeaderValue(row, aliases) {
    const normalized = (value) => safeText(value).toLowerCase().replace(/[^a-z0-9]/g, "");
    const entries = Object.entries(row || {});
    for (const alias of aliases) {
        const match = entries.find(([key, value]) => normalized(key) === normalized(alias) && value !== null && value !== undefined && safeText(value).trim() !== "");
        if (match) return match[1];
    }
    return null;
}

function numberValue(value) {
    if (value === null || value === undefined || value === "") return null;
    const number = Number(String(value).replace(/,/g, "").replace(/[^0-9.+-]/g, ""));
    return Number.isFinite(number) ? number : null;
}

const MEDIA_DIMENSION_FORMAT_PATTERN = /^\s*\d+(?:\.\d+)?\s*[a-zA-Z]*\s*x\s*\d+(?:\.\d+)?\s*[a-zA-Z]*\s*$/i;

/**
 * Validate the dimension display format supplied for generated media slides.
 * The numeric values are format examples; generation replaces them with each
 * record's actual length and width.
 *
 * Keep the value as display text so decimal precision and units supplied by
 * the caller (for example, "20.00 X 30.00" or "20 ft X 30ft") are preserved.
 */
export function normalizeMediaDimensionFormat(value) {
    const text = safeText(value).trim();
    if (!text) return null;
    if (!MEDIA_DIMENSION_FORMAT_PATTERN.test(text)) {
        throw new Error(
            'INVALID_MEDIA_DIMENSION_FORMAT: use two numeric dimensions separated by X, for example "20X20", "20.00 X 30.00", or "20 ft X 30ft".'
        );
    }

    // Keep the caller's numeric precision and spacing around X, while making
    // unit spacing consistent: "20X20" stays "20X20", "20 X 20" stays
    // "20 X 20", and "20 ft X 30ft" becomes "20 ft X 30 ft".
    const separator = text.match(/\s*x\s*(?=\d)/i);
    const formatSide = (side) => side.replace(/(\d)\s*([a-zA-Z]+)/, "$1 $2");
    const left = text.slice(0, separator.index);
    const right = text.slice(separator.index + separator[0].length);
    return `${formatSide(left)}${separator[0]}${formatSide(right)}`;
}

export function readExcelDataRecords(buffer, fileName = "data.xlsx") {
    if (!buffer?.length) throw new Error("DATA_REQUIRED: Excel data file is empty.");
    if (!/\.(xlsx|xls|csv)$/i.test(fileName)) throw new Error("DATA_INVALID: only Excel or CSV data files are supported.");
    const workbook = XLSX.read(buffer, { type: "buffer", cellDates: true, raw: false });
    const records = [];

    for (const sheetName of workbook.SheetNames) {
        const rows = XLSX.utils.sheet_to_json(workbook.Sheets[sheetName], { defval: null, raw: false });
        rows.forEach((row, index) => {
            const siteName = excelHeaderValue(row, ["SiteName", "Site Name", "Location", "Address", "Area", "Site"]);
            const city = excelHeaderValue(row, ["City", "Town", "CITY/TOWN"]);
            const mediaType = excelHeaderValue(row, ["MediaType", "Media Type", "Media", "Category"]);
            if (!siteName && !city && !mediaType) return;
            const lengthValue = excelHeaderValue(row, ["Length"]);
            const widthValue = excelHeaderValue(row, ["Width"]);
            const heightValue = excelHeaderValue(row, ["Height"]);
            records.push({
                serialNo: excelHeaderValue(row, ["Sr.no", "Sr No", "Serial No"]) || records.length + 1,
                siteName: siteName || "",
                address: excelHeaderValue(row, ["Address", "Location", "Area"]) || siteName || "",
                city,
                district: excelHeaderValue(row, ["District"]),
                state: excelHeaderValue(row, ["State"]),
                mediaType,
                lit: excelHeaderValue(row, ["Lit", "Lighting", "Light", "Type"]),
                length: numberValue(lengthValue ?? widthValue),
                width: numberValue(lengthValue ? widthValue ?? heightValue : heightValue ?? widthValue),
                quantity: numberValue(excelHeaderValue(row, ["Quantity", "Qty"])),
                latitude: numberValue(excelHeaderValue(row, ["Latitude", "Lat"])),
                longitude: numberValue(excelHeaderValue(row, ["Longitude", "Long", "Lng"])),
                rentalPerMonth: excelHeaderValue(row, ["Rental Per Month", "Rental/month", "Rate/PM", "Monthly Rent"]),
                status: excelHeaderValue(row, ["Status", "Availability"]),
                images: (() => {
                    const imageUrl = excelHeaderValue(row, ["ImageUrl", "Image URL", "MediaImage", "Image"]);
                    return imageUrl ? [{ imageUrl, type: "UNKNOWN" }] : [];
                })(),
                sourceData: { sheetName, rowNumber: index + 2, row },
            });
        });
    }
    if (!records.length) throw new Error("NO_RECORDS: Excel data file contains no recognizable records.");
    return { sourceId: slugify(path.basename(fileName, path.extname(fileName)), "excel-data"), records };
}

function createBlankRootFromTemplate(templateBuffer, filePath) {
    return (async () => {
        const zip = await JSZip.loadAsync(templateBuffer);
        const presentation = await zip.file("ppt/presentation.xml").async("string");
        const size = presentation.match(/<p:sldSz\b[^>]*cx="(\d+)"[^>]*cy="(\d+)"/i);
        const width = size ? Number(size[1]) / 914400 : 10;
        const height = size ? Number(size[2]) / 914400 : 7.5;
        const pptx = new PptxGenJS();
        pptx.defineLayout({ name: "TEMPLATE_SIZE", width, height });
        pptx.layout = "TEMPLATE_SIZE";
        pptx.addSlide();
        await pptx.writeFile({ fileName: filePath });
    })();
}

async function removeBlankRootSlide(filePath) {
    const zip = await JSZip.loadAsync(fs.readFileSync(filePath));
    const presentationFile = zip.file("ppt/presentation.xml");
    const relationshipsFile = zip.file("ppt/_rels/presentation.xml.rels");
    if (!presentationFile || !relationshipsFile) return;

    const presentationXml = await presentationFile.async("string");
    const relationshipsXml = await relationshipsFile.async("string");
    const slideListMatch = presentationXml.match(/(<p:sldIdLst\b[^>]*>)([\s\S]*?)(<\/p:sldIdLst>)/i);
    if (!slideListMatch) return;

    const visibleRelationIds = new Set(
        [...slideListMatch[2].matchAll(/<p:sldId\b[^>]*\br:id="([^"]+)"/gi)].map((match) => match[1])
    );
    const slideRelationships = (relationshipsXml.match(/<Relationship\b[^>]*\/>/gi) || [])
        .filter((tag) => /\/relationships\/slide$/i.test(xmlAttribute(tag, "Type") || ""));
    const blankSlideRelationshipIds = [];
    const blankSlidePaths = [];

    for (const relationshipTag of slideRelationships) {
        const relationId = xmlAttribute(relationshipTag, "Id");
        const target = xmlAttribute(relationshipTag, "Target");
        if (!relationId || !target) continue;

        const slidePath = target.startsWith("/")
            ? target.slice(1)
            : path.posix.normalize(path.posix.join("ppt", target)).replace(/^\.\//, "");
        const slideFile = zip.file(slidePath);
        if (!slideFile) continue;
        const slideXml = await slideFile.async("string");

        // Automizer's temporary root contains one completely empty slide.
        // Only remove a slide with no visual elements, never a real vendor
        // cover or media slide.
        if (/<p:(?:sp|pic|cxnSp|graphicFrame|grpSp)\b/i.test(slideXml)) continue;
        if (visibleRelationIds.has(relationId) || slidePath.endsWith("/slide1.xml")) {
            blankSlideRelationshipIds.push(relationId);
            blankSlidePaths.push(slidePath);
        }
    }

    if (!blankSlideRelationshipIds.length) return;

    let updatedPresentationXml = presentationXml;
    const slideIdPattern = /<p:sldId\b[^>]*\/>/gi;
    updatedPresentationXml = updatedPresentationXml.replace(slideIdPattern, (slideId) => {
        const relationId = xmlAttribute(slideId, "r:id");
        return blankSlideRelationshipIds.includes(relationId) ? "" : slideId;
    });
    let updatedRelationshipsXml = relationshipsXml;
    updatedRelationshipsXml = updatedRelationshipsXml.replace(/<Relationship\b[^>]*\/>/gi, (tag) => {
        const relationId = xmlAttribute(tag, "Id");
        return blankSlideRelationshipIds.includes(relationId) ? "" : tag;
    });
    zip.file("ppt/presentation.xml", updatedPresentationXml);
    zip.file("ppt/_rels/presentation.xml.rels", updatedRelationshipsXml);

    const contentTypesFile = zip.file("[Content_Types].xml");
    const contentTypesXml = contentTypesFile ? await contentTypesFile.async("string") : null;
    let updatedContentTypesXml = contentTypesXml;
    for (const slidePath of blankSlidePaths) {
        if (updatedContentTypesXml !== null) {
            const escapedPartName = slidePath.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
            updatedContentTypesXml = updatedContentTypesXml.replace(
                new RegExp(`<Override\\b[^>]*\\bPartName="/${escapedPartName}"[^>]*/>`, "i"),
                ""
            );
        }
        zip.remove(slidePath);
        zip.remove(path.posix.join(path.posix.dirname(slidePath), "_rels", `${path.posix.basename(slidePath)}.rels`));
    }
    if (updatedContentTypesXml !== null) zip.file("[Content_Types].xml", updatedContentTypesXml);
    fs.writeFileSync(filePath, await zip.generateAsync({ type: "nodebuffer" }));
}

function relationshipTargetFromPart(partPath, target) {
    if (!target || /^external$/i.test(target)) return null;
    return path.posix.normalize(
        path.posix.join(path.posix.dirname(partPath), target)
    ).replace(/^\.\//, "");
}

async function restoreTemplateMasterRegistrations(outputZip, templateZip) {
    const outputPresentationFile = outputZip.file("ppt/presentation.xml");
    const outputRelationshipsFile = outputZip.file("ppt/_rels/presentation.xml.rels");
    const templatePresentationFile = templateZip.file("ppt/presentation.xml");
    const templateRelationshipsFile = templateZip.file("ppt/_rels/presentation.xml.rels");
    if (!outputPresentationFile || !outputRelationshipsFile ||
        !templatePresentationFile || !templateRelationshipsFile) return;

    let outputPresentationXml = await outputPresentationFile.async("string");
    let outputRelationshipsXml = await outputRelationshipsFile.async("string");
    const templatePresentationXml = await templatePresentationFile.async("string");
    const templateRelationshipsXml = await templateRelationshipsFile.async("string");

    const outputRelationshipTags = outputRelationshipsXml.match(/<Relationship\b[^>]*\/?>(?:<\/Relationship>)?/gi) || [];
    const outputRelationshipsByKey = new Map();
    const usedRelationshipIds = new Set();
    let nextRelationshipNumber = 0;
    for (const relationship of outputRelationshipTags) {
        const id = xmlAttribute(relationship, "Id");
        const type = xmlAttribute(relationship, "Type");
        const target = xmlAttribute(relationship, "Target");
        if (!id) continue;
        usedRelationshipIds.add(id);
        const number = Number(id.match(/^rId(\d+)/i)?.[1] || 0);
        nextRelationshipNumber = Math.max(nextRelationshipNumber, number);
        if (type && target) outputRelationshipsByKey.set(`${type}|${target}`, id);
    }

    const templateMasterRelationships = (templateRelationshipsXml.match(/<Relationship\b[^>]*\/?>(?:<\/Relationship>)?/gi) || [])
        .filter((relationship) => /\/relationships\/slideMaster$/i.test(xmlAttribute(relationship, "Type") || ""));
    const templateMasterRelationshipIds = new Map();
    const addedRelationships = [];

    for (const relationship of templateMasterRelationships) {
        const sourceId = xmlAttribute(relationship, "Id");
        const type = xmlAttribute(relationship, "Type");
        const target = xmlAttribute(relationship, "Target");
        if (!sourceId || !type || !target) continue;

        const key = `${type}|${target}`;
        let outputId = outputRelationshipsByKey.get(key);
        if (!outputId) {
            do {
                nextRelationshipNumber += 1;
                outputId = `rId${nextRelationshipNumber}-template-master`;
            } while (usedRelationshipIds.has(outputId));

            const outputRelationship = replaceXmlAttribute(relationship, "Id", outputId);
            addedRelationships.push(outputRelationship);
            usedRelationshipIds.add(outputId);
            outputRelationshipsByKey.set(key, outputId);
        }
        templateMasterRelationshipIds.set(sourceId, outputId);
    }

    if (addedRelationships.length) {
        outputRelationshipsXml = outputRelationshipsXml.replace(
            /<\/Relationships>/i,
            `${addedRelationships.join("")}</Relationships>`
        );
    }

    const templateMasterIds = templatePresentationXml.match(/<p:sldMasterId\b[^>]*\/?>(?:<\/p:sldMasterId>)?/gi) || [];
    if (templateMasterIds.length) {
        const outputMasterIds = outputPresentationXml.match(/<p:sldMasterId\b[^>]*\/?>(?:<\/p:sldMasterId>)?/gi) || [];
        const registeredRelationshipIds = new Set(
            outputMasterIds.map((masterId) => xmlAttribute(masterId, "r:id")).filter(Boolean)
        );
        const usedMasterIds = new Set(
            outputMasterIds.map((masterId) => Number(xmlAttribute(masterId, "id"))).filter(Number.isFinite)
        );
        let nextMasterId = Math.max(2147483647, ...usedMasterIds);
        const addedMasterIds = [];

        for (const templateMasterId of templateMasterIds) {
            const sourceRelationshipId = xmlAttribute(templateMasterId, "r:id");
            const outputRelationshipId = templateMasterRelationshipIds.get(sourceRelationshipId);
            if (!outputRelationshipId || registeredRelationshipIds.has(outputRelationshipId)) continue;

            let masterId = Number(xmlAttribute(templateMasterId, "id"));
            if (!Number.isFinite(masterId) || usedMasterIds.has(masterId)) {
                do {
                    nextMasterId += 1;
                } while (usedMasterIds.has(nextMasterId));
                masterId = nextMasterId;
            }
            usedMasterIds.add(masterId);
            registeredRelationshipIds.add(outputRelationshipId);
            addedMasterIds.push(
                replaceXmlAttribute(
                    replaceXmlAttribute(templateMasterId, "id", masterId),
                    "r:id",
                    outputRelationshipId
                )
            );
        }

        if (addedMasterIds.length) {
            if (/<p:sldMasterIdLst\b[^>]*>[\s\S]*?<\/p:sldMasterIdLst>/i.test(outputPresentationXml)) {
                outputPresentationXml = outputPresentationXml.replace(
                    /<\/p:sldMasterIdLst>/i,
                    `${addedMasterIds.join("")}</p:sldMasterIdLst>`
                );
            } else {
                outputPresentationXml = outputPresentationXml.replace(
                    /<p:sldIdLst\b/i,
                    `<p:sldMasterIdLst>${addedMasterIds.join("")}</p:sldMasterIdLst><p:sldIdLst`
                );
            }
        }
    }

    outputZip.file("ppt/presentation.xml", outputPresentationXml);
    outputZip.file("ppt/_rels/presentation.xml.rels", outputRelationshipsXml);
}

async function validateTemplateDesignChain(zip) {
    const presentationFile = zip.file("ppt/presentation.xml");
    const relationshipsFile = zip.file("ppt/_rels/presentation.xml.rels");
    if (!presentationFile || !relationshipsFile) {
        throw new Error("TEMPLATE_DESIGN_INVALID: generated presentation manifest is missing.");
    }

    const presentationXml = await presentationFile.async("string");
    const relationshipsXml = await relationshipsFile.async("string");
    const presentationRelationships = new Map();
    for (const relationship of relationshipsXml.match(/<Relationship\b[^>]*\/?>(?:<\/Relationship>)?/gi) || []) {
        const id = xmlAttribute(relationship, "Id");
        const target = xmlAttribute(relationship, "Target");
        if (id && target) presentationRelationships.set(id, target);
    }

    const registeredMasters = new Set(
        (presentationXml.match(/<p:sldMasterId\b[^>]*\/?>(?:<\/p:sldMasterId>)?/gi) || [])
            .map((masterId) => relationshipTargetFromPart("ppt/presentation.xml", presentationRelationships.get(xmlAttribute(masterId, "r:id"))))
            .filter(Boolean)
    );
    if (!registeredMasters.size) {
        throw new Error("TEMPLATE_DESIGN_INVALID: no slide master is registered in the generated presentation.");
    }

    for (const [entryName, entry] of Object.entries(zip.files)) {
        if (entry.dir || !/^ppt\/slides\/_rels\/slide\d+\.xml\.rels$/i.test(entryName)) continue;
        const relationshipXml = await entry.async("string");
        const slidePart = entryName.replace(/^ppt\/slides\/_rels\//i, "ppt/slides/").replace(/\.rels$/i, "");
        const layoutRelationship = (relationshipXml.match(/<Relationship\b[^>]*\/?>(?:<\/Relationship>)?/gi) || [])
            .find((relationship) => /\/relationships\/slideLayout$/i.test(xmlAttribute(relationship, "Type") || ""));
        if (!layoutRelationship) continue;

        const layoutPath = relationshipTargetFromPart(slidePart, xmlAttribute(layoutRelationship, "Target"));
        if (!layoutPath || !zip.file(layoutPath)) {
            throw new Error(`TEMPLATE_DESIGN_INVALID: slide layout is missing for ${slidePart}.`);
        }
        const layoutRelsPath = path.posix.join(path.posix.dirname(layoutPath), "_rels", `${path.posix.basename(layoutPath)}.rels`);
        const layoutRelsFile = zip.file(layoutRelsPath);
        if (!layoutRelsFile) throw new Error(`TEMPLATE_DESIGN_INVALID: layout relationships are missing for ${layoutPath}.`);
        const layoutRelsXml = await layoutRelsFile.async("string");
        const masterRelationship = (layoutRelsXml.match(/<Relationship\b[^>]*\/?>(?:<\/Relationship>)?/gi) || [])
            .find((relationship) => /\/relationships\/slideMaster$/i.test(xmlAttribute(relationship, "Type") || ""));
        const masterPath = relationshipTargetFromPart(layoutPath, xmlAttribute(masterRelationship, "Target"));
        if (!masterPath || !zip.file(masterPath) || !registeredMasters.has(masterPath)) {
            throw new Error(`TEMPLATE_DESIGN_INVALID: ${layoutPath} points to an unregistered slide master.`);
        }
    }
}

async function restoreTemplateDesignParts(filePath, templateBuffer) {
    const outputZip = await JSZip.loadAsync(fs.readFileSync(filePath));
    const templateZip = await JSZip.loadAsync(templateBuffer);
    const designPrefixes = ["ppt/slideLayouts/", "ppt/slideMasters/", "ppt/theme/"];

    // Automizer builds the final deck from a blank root presentation and can
    // replace the vendor's layouts/master/theme with generic defaults. Copy
    // the vendor design package back so every generated slide renders with
    // the same visual system as mapped-template.pptx.
    for (const [entryName, entry] of Object.entries(templateZip.files)) {
        if (entry.dir || !designPrefixes.some((prefix) => entryName.startsWith(prefix))) continue;
        outputZip.file(entryName, await entry.async("nodebuffer"));
    }

    // Copying the master/layout files is not enough: PowerPoint resolves the
    // active masters through presentation.xml and presentation.xml.rels. The
    // blank Automizer root only registers its generic master, so merge the
    // vendor master registrations back into the generated presentation.
    await restoreTemplateMasterRegistrations(outputZip, templateZip);

    // Layout XML can contain vendor artwork through its own relationship
    // files. Automizer copies the slide XML but does not always bring those
    // layout-level media parts into the new package. Copy every media part
    // referenced by a restored layout/master/theme so static slides render
    // exactly like mapped-template.pptx (logos, maps, backgrounds, etc.).
    for (const [entryName, entry] of Object.entries(templateZip.files)) {
        if (entry.dir || !designPrefixes.some((prefix) => entryName.startsWith(prefix))) continue;
        if (!entryName.includes("/_rels/") || !entryName.endsWith(".rels")) continue;

        const relationshipXml = await entry.async("string");
        const ownerPath = entryName.replace(/\/_rels\/([^/]+)\.rels$/i, "/$1");
        for (const relationship of relationshipXml.match(/<Relationship\b[^>]*\/?>/gi) || []) {
            const target = xmlAttribute(relationship, "Target");
            const targetMode = xmlAttribute(relationship, "TargetMode");
            if (!target || /^external$/i.test(targetMode || "") || /^[a-z]+:/i.test(target)) continue;
            const targetPath = path.posix.normalize(
                path.posix.join(path.posix.dirname(ownerPath), target)
            ).replace(/^\.\//, "");
            if (!targetPath.startsWith("ppt/media/")) continue;
            const targetFile = templateZip.file(targetPath);
            if (targetFile) outputZip.file(targetPath, await targetFile.async("nodebuffer"));
        }
    }

    const sourceContentTypes = templateZip.file("[Content_Types].xml");
    const outputContentTypes = outputZip.file("[Content_Types].xml");
    if (sourceContentTypes && outputContentTypes) {
        let contentTypesXml = await outputContentTypes.async("string");
        const sourceXml = await sourceContentTypes.async("string");
        const designOverrides = (sourceXml.match(/<Override\b[^>]*\/>/gi) || [])
            .filter((tag) => designPrefixes.some((prefix) =>
                (xmlAttribute(tag, "PartName") || "").startsWith(`/${prefix}`)
            ));

        for (const sourceOverride of designOverrides) {
            const partName = xmlAttribute(sourceOverride, "PartName");
            if (!partName) continue;
            const escapedPartName = partName.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
            contentTypesXml = contentTypesXml.replace(
                new RegExp(`<Override\\b[^>]*\\bPartName="${escapedPartName}"[^>]*/>`, "i"),
                ""
            );
            contentTypesXml = contentTypesXml.replace(
                /<\/Types>/i,
                `${sourceOverride}</Types>`
            );
        }
        outputZip.file("[Content_Types].xml", contentTypesXml);
    }

    await validateTemplateDesignChain(outputZip);
    fs.writeFileSync(filePath, await outputZip.generateAsync({ type: "nodebuffer" }));
}

async function removeOrphanedImageRelationships(filePath) {
    const zip = await JSZip.loadAsync(fs.readFileSync(filePath));
    let changed = false;
    const entryNames = new Set(Object.keys(zip.files));
    const relationshipFiles = Object.keys(zip.files)
        .filter((name) => /^ppt\/slides\/_rels\/slide\d+\.xml\.rels$/i.test(name));
    const relationshipPattern = /<Relationship\b[^>]*(?:\/>|>[\s\S]*?<\/Relationship>)/gi;

    for (const relationshipPath of relationshipFiles) {
        const slidePath = relationshipPath
            .replace(/\/_rels\//i, "/")
            .replace(/\.rels$/i, "");
        const slideFile = zip.file(slidePath);
        const relationshipFile = zip.file(relationshipPath);
        if (!slideFile || !relationshipFile) continue;

        const slideXml = await slideFile.async("string");
        const relationshipXml = await relationshipFile.async("string");
        const usedRelationshipIds = new Set(
            [...slideXml.matchAll(/(?:r:embed|r:id)="([^"]+)"/gi)].map((match) => match[1])
        );
        const relationshipTags = relationshipXml.match(relationshipPattern) || [];
        if (!relationshipTags.length) continue;

        let relationIndex = 0;
        let removed = false;
        const cleanedXml = relationshipXml.replace(relationshipPattern, () => {
            const relationship = relationshipTags[relationIndex++];
            const type = xmlAttribute(relationship, "Type") || "";
            const id = xmlAttribute(relationship, "Id") || "";
            if (/\/image$/i.test(type) && id && !usedRelationshipIds.has(id)) {
                removed = true;
                return "";
            }
            return relationship;
        });

        if (removed && cleanedXml !== relationshipXml) {
            zip.file(relationshipPath, cleanedXml);
            changed = true;
        }
    }

    if (changed) fs.writeFileSync(filePath, await zip.generateAsync({ type: "nodebuffer" }));
}

async function resolveStaticSlides(templateBuffer, config) {
    if (Array.isArray(config.staticSlides)) return config.staticSlides;

    // Compatibility for templates registered before staticSlides was added.
    // Preserve non-role slides before the first media slide and after the last
    // media slide. This captures intro and thank-you/closing slides without
    // pulling unrelated media variants into the generated deck.
    const descriptor = await inspectTemplateBuffer(templateBuffer);
    const roleSlides = new Set([
        config.cover?.enabled ? Number(config.cover.slideNumber) : null,
        config.grouping?.enabled ? Number(config.grouping.dividerSlide) : null,
    ].filter((slideNumber) => Number.isInteger(slideNumber)));
    const bindingNames = new Set(
        (config.record?.textBindings || []).map((binding) => safeText(binding.shapeName).trim()).filter(Boolean)
    );
    const mediaSlides = descriptor.slides.filter((slide) =>
        !roleSlides.has(slide.slideNumber)
        && slide.pictures?.length
        && slide.textShapes?.some((shape) => bindingNames.has(shape.shapeName))
    );
    if (!mediaSlides.length) return [];

    const firstMediaSlide = Math.min(...mediaSlides.map((slide) => slide.slideNumber));
    const lastMediaSlide = Math.max(...mediaSlides.map((slide) => slide.slideNumber));
    return descriptor.slides
        .filter((slide) =>
            !roleSlides.has(slide.slideNumber)
            && (slide.slideNumber < firstMediaSlide || slide.slideNumber > lastMediaSlide)
        )
        .map((slide) => ({
            slideNumber: slide.slideNumber,
            placement: slide.slideNumber < firstMediaSlide ? "before-content" : "after-content",
        }));
}

function reportGenerationProgress(onProgress, progress, message, details = {}) {
    if (typeof onProgress !== "function") return;
    try {
        onProgress({ progress, message, ...details });
    } catch {
        // Status reporting must never interrupt PPT generation.
    }
}

function buildMediaOrderArtifact(slidePlan, { importId, templateId, generationId }) {
    let finalSlideNumber = 0;
    let mediaOrder = 0;
    let groupOrder = 0;
    let groupRecordOrder = 0;
    let currentGroupTitle = "";
    const items = [];

    for (const item of slidePlan || []) {
        finalSlideNumber += 1;
        if (item.type === "group") {
            groupOrder += 1;
            groupRecordOrder = 0;
            currentGroupTitle = safeText(item.title).trim();
            continue;
        }
        if (item.type !== "record") continue;

        mediaOrder += 1;
        groupRecordOrder += 1;
        const record = item.record || {};
        items.push({
            order: mediaOrder,
            mediaId: safeText(record.mediaId || record.MediaId).trim() || null,
            mediaType: safeText(record.mediaType || record.MediaType).trim() || null,
            groupOrder: groupOrder || null,
            groupTitle: currentGroupTitle || null,
            groupRecordOrder,
            slideNumber: finalSlideNumber,
            templateSlideNumber: Number(item.slideNumber) || null,
        });
    }

    const duplicateMediaIds = [...new Set(
        items
            .map((item) => item.mediaId)
            .filter(Boolean)
            .filter((mediaId, index, values) => values.indexOf(mediaId) !== index)
    )];

    return {
        version: 1,
        importId: safeText(importId).trim() || null,
        templateId: safeText(templateId).trim() || null,
        generationId: safeText(generationId).trim() || null,
        generatedAt: new Date().toISOString(),
        totalMedia: items.length,
        duplicateMediaIds,
        items,
    };
}

export async function generateFromTemplate({
    importId,
    templateId,
    genId,
    records: providedRecords = null,
    sourceDirectory = null,
    templatePathOverride = null,
    templateFileName = "",
    mediaDimensionFormat = null,
    onProgress = null,
}) {
    if (!isSafeOutputId(importId)) throw new Error("IMPORT_NOT_FOUND: invalid data source name.");
    const importDirectory = sourceDirectory || path.join(IMPORTS_DIR, importId);
    let records = providedRecords;
    if (!Array.isArray(records)) {
        const resultPath = path.join(importDirectory, "result.json");
        if (!fs.existsSync(resultPath)) throw new Error("IMPORT_NOT_FOUND: normalized result.json was not found.");

        let result;
        try {
            result = JSON.parse(fs.readFileSync(resultPath, "utf8"));
        } catch {
            throw new Error("IMPORT_INVALID: result.json is not valid JSON.");
        }
        records = getResultRecords(result);
    }
    if (records.length === 0) throw new Error("NO_RECORDS: No data was found for this presentation.");
    // Normalize every generation input, including records loaded from a
    // prepared job. Older jobs may contain only source aliases such as
    // stockavailability, while templates are allowed to bind availability.
    // Keeping this normalization at the generation boundary makes reused
    // templates and already-prepared jobs behave the same as fresh uploads.
    records = records.map((record, index) => normalizeJsonRecord(record, index));
    const dimensionFormat = normalizeMediaDimensionFormat(mediaDimensionFormat);

    const { config: registeredConfig, templatePath } = await getTemplateConfig(templateId);
    // The upload flow stores the AI-cleaned vendor file as mapped-template.pptx
    // inside the same GENID. Use that exact package for data filling so the
    // generation source is identical to the file returned after analysis.
    const sourceTemplatePath = templatePathOverride && fs.existsSync(templatePathOverride)
        ? templatePathOverride
        : templatePath;
    const templateBuffer = fs.readFileSync(sourceTemplatePath);
    const originalTemplatePath = path.join(path.dirname(templatePath), "original-template.pptx");
    const analysisTemplateBuffer = fs.existsSync(originalTemplatePath)
        ? fs.readFileSync(originalTemplatePath)
        : templateBuffer;
    const analysisDescriptor = await inspectTemplateBuffer(analysisTemplateBuffer);
    const dataContext = buildTemplateDataContext(records);
    const effectiveTemplateFileName = registeredConfig.templateFileName ||
        templateFileName ||
        path.basename(originalTemplatePath);
    const repairedRawConfig = reconcileTemplateRoles(
        registeredConfig,
        analysisDescriptor,
        effectiveTemplateFileName,
        dataContext
    );
    const config = normalizeAnalysis(
        repairedRawConfig,
        analysisDescriptor,
        templateId,
        {
            fileName: effectiveTemplateFileName,
            dataContext,
        }
    );
    if (registeredConfig.grouping?.enabled !== config.grouping.enabled ||
        registeredConfig.grouping?.field !== config.grouping.field ||
        registeredConfig.grouping?.dividerSlide !== config.grouping.dividerSlide ||
        registeredConfig.cover?.enabled !== config.cover.enabled) {
        console.warn("[TEMPLATE-PPT] Applied deterministic template-role repair", {
            templateId,
            cover: config.cover,
            grouping: config.grouping,
        });
    }
    const staticSlides = await resolveStaticSlides(templateBuffer, config);
    const groupingDataAvailable = hasGroupingData(records, config);
    const groups = groupingDataAvailable
        ? buildGroups(records, config)
        : [{ display: "", key: "__all__", records }];
    const slidePlan = [];
    const beforeContentSlides = new Map(
        staticSlides
            .filter((item) => item.placement === "before-content")
            .map((item) => [item.slideNumber, item])
    );
    if (config.cover.enabled) {
        beforeContentSlides.set(config.cover.slideNumber, {
            slideNumber: config.cover.slideNumber,
            placement: "before-content",
        });
    }
    for (const item of [...beforeContentSlides.values()].sort((first, second) => first.slideNumber - second.slideNumber)) {
        slidePlan.push({ type: "static", slideNumber: item.slideNumber });
    }
    for (const group of groups) {
        const groupLayout = selectRecordLayout(group.records[0], config, group.display);
        const groupDividerSlide = groupLayout?.groupDividerSlide || config.grouping.dividerSlide;
        if (groupingDataAvailable && groupDividerSlide) {
            slidePlan.push({ type: "group", slideNumber: groupDividerSlide, title: group.display });
        }
        for (const record of group.records) {
            const layout = selectRecordLayout(record, config, group.display);
            slidePlan.push({
                type: "record",
                slideNumber: layout.representativeSlide,
                record,
                title: group.display,
                layout,
            });
        }
    }
    for (const item of staticSlides
        .filter((staticSlide) => staticSlide.placement === "after-content")
        .sort((first, second) => first.slideNumber - second.slideNumber)) {
        slidePlan.push({ type: "static", slideNumber: item.slideNumber });
    }
    if (slidePlan.length > MAX_TEMPLATE_SLIDES) {
        throw new Error(`PPT_GENERATION_FAILED: generated presentation exceeds ${MAX_TEMPLATE_SLIDES} slides.`);
    }

    reportGenerationProgress(onProgress, 78, "We are opening your template.", {
        currentStep: "Opening your template",
        processedMedia: 0,
        totalMedia: records.length,
    });

    // New templates are already cleaned during AI analysis. This second pass
    // also protects generation from older registered configs that predate
    // markerShapes and still contain named rectangle/line annotations.
    const markerCleanTemplateBuffer = await removeRecordMarkersFromTemplate(templateBuffer, config);
    // Registered templates may contain an empty text run after their original
    // sample value was cleared. Materialize the configured placeholders first
    // so the slide writer has a real text run to replace during generation.
    const generationTemplateBuffer = await materializeTemplate(markerCleanTemplateBuffer, config);
    const jobDirectory = getTemplatePptJobDirectory(genId);
    if (!jobDirectory) throw new Error("GENERATION_ID_INVALID: invalid GENID.");
    const outputDirectory = path.join(jobDirectory, "output");
    const imageCache = new Map();
    const mediaNames = [];
    const warnings = [...getGroupingDataWarnings(records, config)];
    const workspace = createRequestTempDirectory("ooh-template-ppt-");

    try {
        const tempDirectory = workspace.directory;
        const mediaDirectory = path.join(tempDirectory, "media");
        ensureDirectory(mediaDirectory);
        ensureDirectory(outputDirectory);
        // Keep the job artifact aligned with the repaired role mapping used for generation.
        fs.writeFileSync(path.join(outputDirectory, "config.json"), JSON.stringify(config, null, 2), "utf8");
        reportGenerationProgress(onProgress, 80, "We are preparing your presentation data.", {
            currentStep: "Preparing your data",
            processedMedia: 0,
            totalMedia: records.length,
        });
        let preparedRecordCount = 0;
        for (let index = 0; index < slidePlan.length; index += 1) {
            const item = slidePlan[index];
            if (item.type !== "record") continue;
            preparedRecordCount += 1;
            reportGenerationProgress(
                onProgress,
                Math.min(90, 80 + Math.round((preparedRecordCount / Math.max(1, records.length)) * 10)),
                `We are preparing image ${preparedRecordCount} of ${records.length}.`,
                {
                    currentStep: "Preparing your images",
                    processedMedia: preparedRecordCount,
                    totalMedia: records.length,
                }
            );
            try {
                item.mediaBindings = [];
                for (const binding of item.layout?.imageBindings || []) {
                    const loaded = await loadImageBuffer(item.record, importDirectory, binding.sourceIndex);
                    if (!loaded) {
                        warnings.push({
                            record: index + 1,
                            code: "IMAGE_DOWNLOAD_FAILED",
                            message: `No usable image was found for image source index ${binding.sourceIndex}.`,
                        });
                        item.mediaBindings.push({ ...binding, mediaName: null });
                        continue;
                    }
                    const targetAspect = getLayoutImageAspect(analysisDescriptor, item.layout, binding);
                    const cacheKey = `${loaded.source}|${binding.fit}|${targetAspect || "auto"}`;
                    let mediaName = imageCache.get(cacheKey);
                    if (!mediaName) {
                        mediaName = `record-${index + 1}-image-${binding.sourceIndex}.jpg`;
                        const optimized = await optimizeImage(loaded.buffer, {
                            fit: binding.fit,
                            targetAspect,
                        });
                        fs.writeFileSync(path.join(mediaDirectory, mediaName), optimized);
                        imageCache.set(cacheKey, mediaName);
                        mediaNames.push(mediaName);
                    }
                    item.mediaBindings.push({ ...binding, mediaName });
                }
            } catch (error) {
                warnings.push({ record: index + 1, code: "IMAGE_DOWNLOAD_FAILED", message: error.message });
                console.warn("[TEMPLATE-PPT] Image preparation failed", { record: index + 1, message: error.message });
            }
        }

        reportGenerationProgress(onProgress, 91, "We are creating your presentation slides.", {
            currentStep: "Creating your slides",
            processedMedia: records.length,
            totalMedia: records.length,
        });
        const rootPath = path.join(tempDirectory, "root.pptx");
        await createBlankRootFromTemplate(generationTemplateBuffer, rootPath);
        const rootBuffer = fs.readFileSync(rootPath);
        const automizer = new Automizer({
            templateDir: tempDirectory,
            mediaDir: mediaDirectory,
            outputDir: tempDirectory,
            removeExistingSlides: true,
            useCreationIds: false,
        });
        const presentation = automizer.loadRoot(rootBuffer).load(generationTemplateBuffer, "template");
        if (mediaNames.length) presentation.loadMedia(mediaNames);

        let renderedSlideCount = 0;
        let renderedMediaCount = 0;
        for (const item of slidePlan) {
            renderedSlideCount += 1;
            const slideProgress = Math.min(
                97,
                91 + Math.round((6 * renderedSlideCount) / Math.max(1, slidePlan.length))
            );
            if (item.type === "static") {
                reportGenerationProgress(
                    onProgress,
                    slideProgress,
                    `We are adding slide ${renderedSlideCount} of ${slidePlan.length}.`,
                    {
                        currentStep: "Creating your slides",
                        processedMedia: renderedMediaCount,
                        totalMedia: records.length,
                    }
                );
                presentation.addSlide("template", item.slideNumber);
                continue;
            }
            if (item.type === "group") {
                reportGenerationProgress(
                    onProgress,
                    slideProgress,
                    `We are adding section ${renderedSlideCount} of ${slidePlan.length}.`,
                    {
                        currentStep: "Creating your slides",
                        processedMedia: renderedMediaCount,
                        totalMedia: records.length,
                    }
                );
                presentation.addSlide("template", item.slideNumber, (slide) => {
                    const level = (config.groupingLevels || []).find((itemLevel) =>
                        itemLevel.representativeSlide === item.slideNumber
                    );
                    slide.modifyElement(level?.titleShape || config.grouping.titleShape, [
                        modify.setText(item.title),
                    ]);
                });
                continue;
            }

            reportGenerationProgress(
                onProgress,
                slideProgress,
                `We are adding content ${renderedSlideCount} of ${slidePlan.length}.`,
                {
                    currentStep: "Creating your slides",
                    processedMedia: Math.min(records.length, renderedMediaCount + 1),
                    totalMedia: records.length,
                }
            );
            presentation.addSlide("template", item.slideNumber, (slide) => {
                for (const binding of item.layout?.textBindings || config.record.textBindings) {
                    slide.modifyElement(binding.shapeName, [
                        modify.setText(
                            resolveTemplateText(
                                binding.template,
                                item.record,
                                item.title,
                                dimensionFormat
                            )
                        ),
                    ]);
                }
                for (const binding of item.layout?.imageBindings || []) {
                    const selector = getImageBindingSelector(binding);
                    const mediaBinding = item.mediaBindings?.find((itemBinding) =>
                        itemBinding.shapeName === binding.shapeName &&
                        itemBinding.sourceIndex === binding.sourceIndex
                    );
                    if (mediaBinding?.mediaName) {
                        slide.modifyElement(selector, [
                            ModifyImageHelper.setRelationTarget(mediaBinding.mediaName),
                        ]);
                    } else {
                        slide.removeElement(selector);
                    }
                }
            });
            renderedMediaCount += 1;
        }

        reportGenerationProgress(onProgress, 98, "We are saving your presentation.", {
            currentStep: "Saving your presentation",
            processedMedia: records.length,
            totalMedia: records.length,
        });
        const fileName = `${safeText(importId)}_${safeText(templateId)}.pptx`;
        await presentation.write(fileName);
        const stagedOutputPath = path.join(tempDirectory, fileName);
        const outputPath = path.join(outputDirectory, fileName);
        reportGenerationProgress(onProgress, 99, "We are finishing your presentation.", {
            currentStep: "Finishing your presentation",
            processedMedia: records.length,
            totalMedia: records.length,
        });
        await enforceRecordTextAboveImage(stagedOutputPath, config);
        await restoreTemplateDesignParts(stagedOutputPath, generationTemplateBuffer);
        await removeBlankRootSlide(stagedOutputPath);
        await applyGeneratedTextBindings(stagedOutputPath, slidePlan, dimensionFormat);
        await removeOrphanedImageRelationships(stagedOutputPath);
        fs.writeFileSync(
            path.join(outputDirectory, "mediaorder.json"),
            JSON.stringify(buildMediaOrderArtifact(slidePlan, {
                importId,
                templateId,
                generationId: genId,
            }), null, 2),
            "utf8"
        );
        await fs.promises.rename(stagedOutputPath, outputPath);
        return {
            success: true,
            importId,
            templateId,
            fileName,
            outputPath,
            generationId: genId,
            totalGroups: groupingDataAvailable ? groups.length : 0,
            totalRecords: records.length,
            totalSlides: slidePlan.length,
            warnings,
        };
    } catch (error) {
        throw new Error(`PPT_GENERATION_FAILED: ${error.message}`);
    } finally {
        await workspace.cleanup();
    }
}

export function getGeneratedPath(genId, importId, templateId) {
    const jobDirectory = getTemplatePptJobDirectory(genId);
    if (!jobDirectory || !isSafeOutputId(importId) || !isSafeId(templateId)) return null;
    const fileName = `${safeText(importId)}_${safeText(templateId)}.pptx`;
    const filePath = path.join(jobDirectory, "output", fileName);
    return fs.existsSync(filePath) ? filePath : null;
}

