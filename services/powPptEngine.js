import axios from "axios";
import fs from "fs";
import JSZip from "jszip";
import path from "path";
import PptxGenJS from "pptxgenjs";
import sharp from "sharp";
import { fileURLToPath } from "url";
import { createRequestTempDirectory, publishUniqueFile } from "./tempDirectory.js";
import {
    Automizer,
    modify,
    ModifyImageHelper,
} from "pptx-automizer";

const ROOT_DIR = path.join(path.dirname(fileURLToPath(import.meta.url)), "..");
const OUTPUT_DIR = path.join(ROOT_DIR, "output", "pow");
const POW_TEMPLATE_PATH = path.join(ROOT_DIR, "proof_of_Work", "powppttemplate.pptx");
const DEFAULT_POW_LOGO_URL = "https://beta.api.weboohsuite.efoxtechnologies.com/OOHlogo.png";
const MAX_IMAGE_BYTES = 20 * 1024 * 1024;
const MAX_SITES = 200;
const MAX_IMAGES = 500;
const SLIDE_WIDTH = 10;
const SLIDE_HEIGHT = 7.5;
// The proof-image placeholder in powppttemplate.pptx is 9144000 x 6381750 EMU.
// Padding every proof image to this exact frame prevents PowerPoint's picture
// placeholder from cropping portrait or unusually wide source images.
const POW_IMAGE_FRAME_ASPECT = 9144000 / 6381750;

const DEFAULT_ALLOWED_HOSTS = [
    "betaoohsuite.efoxtechnologies.com",
    "beta.api.weboohsuite.efoxtechnologies.com",
    "pptooh.inventive.in",
];

const COLORS = {
    navy: "15263D",
    navyLight: "243A59",
    gold: "D8A84E",
    ink: "202A36",
    muted: "657386",
    light: "F3F5F7",
    white: "FFFFFF",
    line: "D8DEE6",
};

function safeText(value) {
    return value === null || value === undefined ? "" : String(value).trim();
}

function numericOrder(value, fallback) {
    const number = Number(value);
    return Number.isFinite(number) ? number : fallback;
}

function slugify(value, fallback = "campaign") {
    const slug = safeText(value)
        .toLowerCase()
        .replace(/[^a-z0-9]+/g, "-")
        .replace(/^-+|-+$/g, "")
        .slice(0, 70);
    return slug || fallback;
}

function allowedHosts() {
    const configured = safeText(process.env.POW_IMAGE_ALLOWED_HOSTS)
        .split(",")
        .map((host) => host.toLowerCase().trim())
        .filter(Boolean);
    return configured.length ? configured : DEFAULT_ALLOWED_HOSTS;
}

function isAllowedRemoteUrl(value) {
    try {
        const parsed = new URL(value);
        return ["http:", "https:"].includes(parsed.protocol) &&
            allowedHosts().includes(parsed.hostname.toLowerCase());
    } catch {
        return false;
    }
}

function imageData(buffer) {
    return `data:image/jpeg;base64,${buffer.toString("base64")}`;
}

function containBox(width, height, x, y, boxWidth, boxHeight) {
    const sourceAspect = width / height;
    const boxAspect = boxWidth / boxHeight;
    if (sourceAspect >= boxAspect) {
        const outputWidth = boxWidth;
        const outputHeight = boxWidth / sourceAspect;
        return {
            x,
            y: y + (boxHeight - outputHeight) / 2,
            w: outputWidth,
            h: outputHeight,
        };
    }

    const outputHeight = boxHeight;
    const outputWidth = boxHeight * sourceAspect;
    return {
        x: x + (boxWidth - outputWidth) / 2,
        y,
        w: outputWidth,
        h: outputHeight,
    };
}

async function downloadAndPrepareImage(
    url,
    { fit = "inside", withoutEnlargement = true } = {}
) {
    if (!isAllowedRemoteUrl(url)) {
        throw new Error("Image URL host is not approved.");
    }

    const response = await axios.get(url, {
        responseType: "arraybuffer",
        timeout: 30000,
        maxContentLength: MAX_IMAGE_BYTES,
        maxBodyLength: MAX_IMAGE_BYTES,
        validateStatus: (status) => status >= 200 && status < 300,
    });
    const contentType = safeText(response.headers["content-type"]).toLowerCase();
    if (contentType && !contentType.startsWith("image/")) {
        throw new Error("Remote response is not an image.");
    }

    const sourceBuffer = Buffer.from(response.data);
    if (!sourceBuffer.length || sourceBuffer.length > MAX_IMAGE_BYTES) {
        throw new Error("Image is empty or exceeds the size limit.");
    }

    const metadata = await sharp(sourceBuffer, { failOn: "none" }).metadata();
    if (!metadata.width || !metadata.height) {
        throw new Error("Image dimensions could not be read.");
    }

    const preparedBuffer = await sharp(sourceBuffer, { failOn: "none" })
        .rotate()
        .resize({
            width: 1920,
            height: 1080,
            fit: fit === "contain" ? "contain" : "inside",
            withoutEnlargement,
            background: "#ffffff",
        })
        .flatten({ background: "#ffffff" })
        .jpeg({ quality: 90, mozjpeg: true, chromaSubsampling: "4:4:4" })
        .toBuffer();
    const preparedMetadata = await sharp(preparedBuffer).metadata();

    return {
        buffer: preparedBuffer,
        width: Number(preparedMetadata.width || metadata.width),
        height: Number(preparedMetadata.height || metadata.height),
    };
}

async function frameProofImage(image) {
    const width = 1920;
    const height = Math.round(width / POW_IMAGE_FRAME_ASPECT);
    const buffer = await sharp(image.buffer, { failOn: "none" })
        .resize({
            width,
            height,
            fit: "contain",
            withoutEnlargement: true,
            background: "#ffffff",
        })
        .flatten({ background: "#ffffff" })
        .jpeg({ quality: 92, mozjpeg: true, chromaSubsampling: "4:4:4" })
        .toBuffer();
    return { buffer, width, height };
}

function normalizePayload(input) {
    const envelope = input?.data && typeof input.data === "object" && !Array.isArray(input.data)
        ? input.data
        : input;
    const campaign = envelope?.campaign && typeof envelope.campaign === "object"
        ? envelope.campaign
        : {};
    const presentation = envelope?.presentation && typeof envelope.presentation === "object"
        ? envelope.presentation
        : {};
    const sourceSites = Array.isArray(envelope?.sites) ? envelope.sites : [];

    if (!sourceSites.length) throw new Error("POW_SITES_REQUIRED: data.sites must contain at least one site.");
    if (sourceSites.length > MAX_SITES) throw new Error(`POW_SITES_LIMIT: maximum ${MAX_SITES} sites are allowed.`);

    const sites = sourceSites.map((site, siteIndex) => {
        const location = site?.location && typeof site.location === "object" ? site.location : {};
        const media = site?.media && typeof site.media === "object" ? site.media : {};
        const images = Array.isArray(site?.pow_images) ? site.pow_images : [];
        return {
            ...site,
            location,
            media,
            originalIndex: siteIndex,
            displayOrder: numericOrder(site?.display_order, siteIndex + 1),
            powImages: images.map((image, imageIndex) => ({
                ...(image && typeof image === "object" ? image : {}),
                originalIndex: imageIndex,
                sequence: numericOrder(image?.sequence, imageIndex + 1),
                url: safeText(image?.url),
            })).sort((first, second) => first.sequence - second.sequence || first.originalIndex - second.originalIndex),
        };
    }).sort((first, second) => first.displayOrder - second.displayOrder || first.originalIndex - second.originalIndex);

    return {
        campaign,
        presentation,
        sites,
        logoUrl: safeText(
            presentation.logo_url ||
            presentation.logoUrl ||
            envelope.CompanyLogo ||
            envelope.companyLogo ||
            campaign.companyLogo ||
            campaign.CompanyLogo ||
            DEFAULT_POW_LOGO_URL
        ),
        campaignName: safeText(campaign.name) || "Proof of Work",
        photoStartDate: safeText(presentation.photo_start_date || presentation.photoStartDate),
    };
}

function addFooter(slide, pageNumber) {
    slide.addShape("line", {
        x: 0.45,
        y: 7.08,
        w: 9.1,
        h: 0,
        line: { color: COLORS.line, width: 0.7 },
    });
    slide.addText(`PROOF OF WORK  |  ${String(pageNumber).padStart(2, "0")}`, {
        x: 0.5,
        y: 7.13,
        w: 9,
        h: 0.16,
        fontFace: "Aptos",
        fontSize: 7,
        color: COLORS.muted,
        margin: 0,
        align: "right",
        breakLine: false,
    });
}

function addCoverSlide(pptx, data, logo) {
    const slide = pptx.addSlide();
    slide.background = { color: COLORS.navy };
    slide.addShape("rect", {
        x: 0,
        y: 0,
        w: 10,
        h: 0.24,
        line: { color: COLORS.gold, transparency: 100 },
        fill: { color: COLORS.gold },
    });
    slide.addShape("rect", {
        x: 0.65,
        y: 1.02,
        w: 0.12,
        h: 4.75,
        line: { color: COLORS.gold, transparency: 100 },
        fill: { color: COLORS.gold },
    });

    if (logo) {
        slide.addImage({
            data: imageData(logo.buffer),
            ...containBox(logo.width, logo.height, 1.05, 0.72, 2.2, 0.9),
        });
    }

    slide.addText("PROOF OF WORK", {
        x: 1.05,
        y: 2.15,
        w: 7.9,
        h: 0.35,
        fontFace: "Aptos",
        bold: true,
        fontSize: 17,
        charSpacing: 2,
        color: COLORS.gold,
        margin: 0,
    });
    slide.addText(data.campaignName, {
        x: 1.02,
        y: 2.67,
        w: 8.2,
        h: 0.95,
        fontFace: "Aptos Display",
        bold: true,
        fontSize: 31,
        color: COLORS.white,
        margin: 0,
        fit: "shrink",
    });

    const client = safeText(data.campaign.client);
    const proposal = safeText(data.campaign.proposal_code);
    const duration = data.campaign.duration || {};
    const dateLine = data.photoStartDate
        ? `Start Dated Photos: ${data.photoStartDate}`
        : duration.start
            ? `Campaign Start: ${duration.start}`
            : "Proof of Work Presentation";
    slide.addText(dateLine, {
        x: 1.05,
        y: 4.23,
        w: 7.7,
        h: 0.32,
        fontFace: "Aptos",
        fontSize: 14,
        color: COLORS.white,
        margin: 0,
    });
    if (client || proposal) {
        slide.addText([client, proposal].filter(Boolean).join("  |  "), {
            x: 1.05,
            y: 4.72,
            w: 7.8,
            h: 0.25,
            fontFace: "Aptos",
            fontSize: 10,
            color: "D8E0EA",
            margin: 0,
        });
    }
    slide.addText("Outdoor Media Documentation", {
        x: 1.05,
        y: 6.47,
        w: 7.5,
        h: 0.2,
        fontFace: "Aptos",
        fontSize: 9,
        color: "B9C7D8",
        margin: 0,
    });
    return slide;
}

function addSiteHeadingSlide(pptx, site, pageNumber) {
    const slide = pptx.addSlide();
    slide.background = { color: COLORS.light };
    slide.addShape("rect", {
        x: 0,
        y: 0,
        w: 10,
        h: 1.18,
        line: { color: COLORS.navy, transparency: 100 },
        fill: { color: COLORS.navy },
    });
    slide.addText("MEDIA LOCATION", {
        x: 0.65,
        y: 0.31,
        w: 3.3,
        h: 0.22,
        fontFace: "Aptos",
        bold: true,
        fontSize: 10,
        charSpacing: 1.2,
        color: COLORS.gold,
        margin: 0,
    });

    const location = site.location || {};
    const media = site.media || {};
    const city = safeText(location.city) || "Location unavailable";
    const address = safeText(location.address || location.area);
    const state = safeText(location.state);
    const size = safeText(media.size);
    const heading = [city, address, size ? `Size: ${size}` : ""].filter(Boolean).join("  |  ");
    slide.addText(heading, {
        x: 0.65,
        y: 1.7,
        w: 8.7,
        h: 0.8,
        fontFace: "Aptos Display",
        bold: true,
        fontSize: 24,
        color: COLORS.ink,
        margin: 0,
        fit: "shrink",
    });
    if (state) {
        slide.addText(state, {
            x: 0.68,
            y: 2.7,
            w: 8,
            h: 0.25,
            fontFace: "Aptos",
            fontSize: 12,
            color: COLORS.muted,
            margin: 0,
        });
    }

    const details = [
        ["Media type", safeText(media.sub_type || media.type)],
        ["Illumination", safeText(media.illumination)],
        ["Site code", safeText(site.code)],
        ["Media ID", safeText(site.mediaId)],
    ].filter(([, value]) => value);
    const startY = 3.55;
    details.forEach(([label, value], index) => {
        const column = index % 2;
        const row = Math.floor(index / 2);
        const x = 0.7 + column * 4.65;
        const y = startY + row * 0.85;
        slide.addText(label.toUpperCase(), {
            x,
            y,
            w: 3.8,
            h: 0.17,
            fontFace: "Aptos",
            bold: true,
            fontSize: 8,
            charSpacing: 0.8,
            color: COLORS.muted,
            margin: 0,
        });
        slide.addText(value, {
            x,
            y: y + 0.2,
            w: 3.9,
            h: 0.25,
            fontFace: "Aptos",
            fontSize: 13,
            color: COLORS.ink,
            margin: 0,
            fit: "shrink",
        });
    });

    if (!site.powImages.length) {
        slide.addText("No proof images were supplied for this media location.", {
            x: 0.7,
            y: 6.03,
            w: 8.6,
            h: 0.3,
            fontFace: "Aptos",
            italic: true,
            fontSize: 11,
            color: COLORS.muted,
            margin: 0,
        });
    }
    addFooter(slide, pageNumber);
    return slide;
}

function addImageSlide(pptx, site, image, imageNumber, pageNumber) {
    const slide = pptx.addSlide();
    slide.background = { color: COLORS.white };
    slide.addShape("rect", {
        x: 0,
        y: 0,
        w: 10,
        h: 0.58,
        line: { color: COLORS.navy, transparency: 100 },
        fill: { color: COLORS.navy },
    });
    const location = site.location || {};
    const label = [safeText(location.city), safeText(location.address || location.area)]
        .filter(Boolean)
        .join("  |  ") || "Media proof";
    slide.addText(label, {
        x: 0.45,
        y: 0.19,
        w: 8.5,
        h: 0.18,
        fontFace: "Aptos",
        fontSize: 9,
        color: COLORS.white,
        margin: 0,
        fit: "shrink",
    });
    const box = containBox(image.width, image.height, 0.45, 0.82, 9.1, 5.86);
    slide.addImage({ data: imageData(image.buffer), ...box });

    const title = safeText(image.source.title || image.source.caption);
    if (title) {
        slide.addText(title, {
            x: 0.55,
            y: 6.78,
            w: 8.8,
            h: 0.2,
            fontFace: "Aptos",
            fontSize: 8,
            color: COLORS.muted,
            margin: 0,
            align: "center",
            fit: "shrink",
        });
    }
    addFooter(slide, pageNumber);
    return slide;
}

function addThankYouSlide(pptx, campaignName) {
    const slide = pptx.addSlide();
    slide.background = { color: COLORS.navy };
    slide.addShape("rect", {
        x: 0,
        y: 7.26,
        w: 10,
        h: 0.24,
        line: { color: COLORS.gold, transparency: 100 },
        fill: { color: COLORS.gold },
    });
    slide.addText("THANK YOU", {
        x: 0.8,
        y: 2.55,
        w: 8.4,
        h: 0.75,
        fontFace: "Aptos Display",
        bold: true,
        fontSize: 38,
        color: COLORS.white,
        align: "center",
        margin: 0,
    });
    slide.addText(campaignName, {
        x: 1.2,
        y: 3.55,
        w: 7.6,
        h: 0.3,
        fontFace: "Aptos",
        fontSize: 13,
        color: "D8E0EA",
        align: "center",
        margin: 0,
        fit: "shrink",
    });
    return slide;
}

function powHeadingText(site) {
    const location = site.location || {};
    const media = site.media || {};
    const city = safeText(location.city);
    const address = safeText(location.address || location.area);
    const size = safeText(media.size);
    const locationText = [city, address].filter(Boolean).join(" - ");
    return [locationText, size].filter(Boolean).join(" ");
}

async function createPowRootTemplate(tempDirectory) {
    const rootPath = path.join(tempDirectory, "root.pptx");
    const root = new PptxGenJS();
    root.defineLayout({ name: "POW_CLASSIC_4X3", width: SLIDE_WIDTH, height: SLIDE_HEIGHT });
    root.layout = "POW_CLASSIC_4X3";
    root.addSlide();
    await root.writeFile({ fileName: rootPath });
    return fs.readFileSync(rootPath);
}

function xmlAttribute(tag, name) {
    const match = tag.match(new RegExp(`${name}="([^"]*)"`));
    return match?.[1] || null;
}

function xmlEscape(value) {
    return safeText(value)
        .replace(/&/g, "&amp;")
        .replace(/</g, "&lt;")
        .replace(/>/g, "&gt;")
        .replace(/"/g, "&quot;")
        .replace(/'/g, "&apos;");
}

async function updatePowCoverText(filePath, campaignName, dateLine) {
    const zip = await JSZip.loadAsync(fs.readFileSync(filePath));
    const values = [campaignName, dateLine];
    for (const slidePath of Object.keys(zip.files).filter((name) => /^ppt\/slides\/slide\d+\.xml$/.test(name))) {
        const slideFile = zip.file(slidePath);
        if (!slideFile) continue;
        const slideXml = await slideFile.async("string");
        let changed = false;
        const updatedXml = slideXml.replace(/<p:sp\b[\s\S]*?<\/p:sp>/gi, (shapeXml) => {
            if (!/<p:cNvPr\b[^>]*name="Rectangle 7"/i.test(shapeXml)) return shapeXml;
            let textIndex = 0;
            const updatedShape = shapeXml.replace(/(<a:t\b[^>]*>)[\s\S]*?(<\/a:t>)/gi, (match, start, end) => {
                if (textIndex >= values.length) return match;
                changed = true;
                return `${start}${xmlEscape(values[textIndex++])}${end}`;
            });
            return updatedShape;
        });
        if (changed) zip.file(slidePath, updatedXml);
    }
    fs.writeFileSync(filePath, await zip.generateAsync({ type: "nodebuffer" }));
}

async function removePowBlankRootSlide(filePath) {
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
    const blankRelationIds = [];
    const blankSlidePaths = [];
    for (const relationTag of relationshipsXml.match(/<Relationship\b[^>]*\/>/gi) || []) {
        if (!/\/relationships\/slide$/i.test(xmlAttribute(relationTag, "Type") || "")) continue;
        const relationId = xmlAttribute(relationTag, "Id");
        const target = xmlAttribute(relationTag, "Target");
        if (!relationId || !target) continue;
        const slidePath = target.startsWith("/")
            ? target.slice(1)
            : path.posix.normalize(path.posix.join("ppt", target)).replace(/^\.\//, "");
        const slideFile = zip.file(slidePath);
        if (!slideFile) continue;
        const slideXml = await slideFile.async("string");
        if (/<p:(?:sp|pic|cxnSp|graphicFrame|grpSp)\b/i.test(slideXml)) continue;
        if (visibleRelationIds.has(relationId) || slidePath.endsWith("/slide1.xml")) {
            blankRelationIds.push(relationId);
            blankSlidePaths.push(slidePath);
        }
    }
    if (!blankRelationIds.length) return;

    const updatedPresentationXml = presentationXml.replace(/<p:sldId\b[^>]*\/>/gi, (tag) =>
        blankRelationIds.includes(xmlAttribute(tag, "r:id")) ? "" : tag
    );
    const updatedRelationshipsXml = relationshipsXml.replace(/<Relationship\b[^>]*\/>/gi, (tag) =>
        blankRelationIds.includes(xmlAttribute(tag, "Id")) ? "" : tag
    );
    zip.file("ppt/presentation.xml", updatedPresentationXml);
    zip.file("ppt/_rels/presentation.xml.rels", updatedRelationshipsXml);
    for (const slidePath of blankSlidePaths) {
        zip.remove(slidePath);
        zip.remove(path.posix.join(path.posix.dirname(slidePath), "_rels", `${path.posix.basename(slidePath)}.rels`));
    }
    fs.writeFileSync(filePath, await zip.generateAsync({ type: "nodebuffer" }));
}

async function preparePowMedia(data, warnings) {
    let logo = null;
    if (data.logoUrl) {
        try {
            logo = await downloadAndPrepareImage(data.logoUrl, {
                fit: "contain",
                withoutEnlargement: false,
            });
        } catch (error) {
            warnings.push({ code: "LOGO_SKIPPED", message: error.message });
            if (data.logoUrl !== DEFAULT_POW_LOGO_URL) {
                try {
                    logo = await downloadAndPrepareImage(DEFAULT_POW_LOGO_URL, {
                        fit: "contain",
                        withoutEnlargement: false,
                    });
                } catch (fallbackError) {
                    warnings.push({ code: "DEFAULT_LOGO_SKIPPED", message: fallbackError.message });
                }
            }
        }
    }

    let totalRequestedImages = 0;
    let totalImages = 0;
    const preparedSites = [];
    for (const [siteIndex, site] of data.sites.entries()) {
        const preparedImages = [];
        totalRequestedImages += site.powImages.length;
        if (totalRequestedImages > MAX_IMAGES) {
            throw new Error(`POW_IMAGES_LIMIT: maximum ${MAX_IMAGES} images are allowed.`);
        }
        for (const [imageIndex, image] of site.powImages.entries()) {
            if (!image.url) {
                warnings.push({
                    code: "IMAGE_SKIPPED",
                    site: siteIndex + 1,
                    image: imageIndex + 1,
                    message: "Image URL is empty.",
                });
                continue;
            }
            try {
                const prepared = await downloadAndPrepareImage(image.url);
                const framed = await frameProofImage(prepared);
                preparedImages.push({ ...framed, source: image });
                totalImages += 1;
            } catch (error) {
                warnings.push({
                    code: "IMAGE_SKIPPED",
                    site: siteIndex + 1,
                    image: imageIndex + 1,
                    url: image.url,
                    message: error.message,
                });
            }
        }
        preparedSites.push({ ...site, preparedImages });
    }

    return { logo, preparedSites, totalRequestedImages, totalImages };
}

export async function generatePowPpt(input) {
    const data = normalizePayload(input);
    if (!fs.existsSync(POW_TEMPLATE_PATH)) {
        throw new Error("POW_TEMPLATE_NOT_FOUND: proof_of_Work/powppttemplate.pptx is missing.");
    }

    const workspace = createRequestTempDirectory("ooh-pow-ppt-");
    try {
        const tempDirectory = workspace.directory;
        const mediaDirectory = path.join(tempDirectory, "media");
        fs.mkdirSync(mediaDirectory, { recursive: true });
        fs.mkdirSync(OUTPUT_DIR, { recursive: true });

        const warnings = [];
        const { logo, preparedSites, totalRequestedImages, totalImages } = await preparePowMedia(data, warnings);
        const preferredFileName = `POW_${slugify(data.campaignName)}_${Date.now()}.pptx`;
        const stagedFilePath = path.join(tempDirectory, preferredFileName);
        const mediaNames = [];
        let logoName = null;
        if (logo) {
            logoName = "company-logo.jpg";
            fs.writeFileSync(path.join(mediaDirectory, logoName), logo.buffer);
            mediaNames.push(logoName);
        }

        for (const [siteIndex, site] of preparedSites.entries()) {
            for (const [imageIndex, image] of site.preparedImages.entries()) {
                const mediaName = `site-${siteIndex + 1}-proof-${imageIndex + 1}.jpg`;
                fs.writeFileSync(path.join(mediaDirectory, mediaName), image.buffer);
                image.mediaName = mediaName;
                mediaNames.push(mediaName);
            }
        }

        const templateBuffer = fs.readFileSync(POW_TEMPLATE_PATH);
        const rootBuffer = await createPowRootTemplate(tempDirectory);
        const automizer = new Automizer({
            templateDir: tempDirectory,
            mediaDir: mediaDirectory,
            outputDir: tempDirectory,
            removeExistingSlides: true,
            useCreationIds: false,
        });
        const presentation = automizer
            .loadRoot(rootBuffer)
            .load(templateBuffer, "pow-template");
        if (mediaNames.length) presentation.loadMedia(mediaNames);

        const duration = data.campaign.duration || {};
        const dateLine = data.photoStartDate
            ? `Start Dated Photos: ${data.photoStartDate}`
            : duration.start
                ? `Start Dated Photos: ${duration.start}`
                : "Proof of Work";

        presentation.addSlide("pow-template", 1, (slide) => {
            if (logoName) {
                slide.modifyElement("Picture 1", [
                    ModifyImageHelper.setRelationTarget(logoName),
                ]);
            }
        });

        for (const site of preparedSites) {
            const heading = powHeadingText(site) || "Proof of Work";
            presentation.addSlide("pow-template", 2, (slide) => {
                slide.modifyElement("Title 1", [modify.setText(heading)]);
            });
            for (const image of site.preparedImages) {
                presentation.addSlide("pow-template", 3, (slide) => {
                    slide.modifyElement("Title 1", [modify.setText(heading)]);
                    slide.modifyElement("Picture Placeholder 2", [
                        ModifyImageHelper.setRelationTarget(image.mediaName),
                    ]);
                });
            }
        }

        presentation.addSlide("pow-template", 18);
        await presentation.write(preferredFileName);
        await updatePowCoverText(stagedFilePath, data.campaignName, dateLine);
        await removePowBlankRootSlide(stagedFilePath);
        const fileName = await publishUniqueFile(stagedFilePath, OUTPUT_DIR, preferredFileName);

        return {
            fileName,
            filePath: path.join(OUTPUT_DIR, fileName),
            totalSlides: 2 + preparedSites.length + totalImages,
            sitesProcessed: preparedSites.length,
            imagesRequested: totalRequestedImages,
            imagesProcessed: totalImages,
            warnings,
        };
    } catch (error) {
        console.error("[POW-PPT] Generation failed", error);
        throw error;
    } finally {
        await workspace.cleanup();
    }
}

