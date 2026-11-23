import { Router } from "express";
import { generatePowPpt } from "../services/powPptEngine.js";

const router = Router();

function publicBaseUrl(req) {
    return String(process.env.APP_BASE_URL || `${req.protocol}://${req.get("host")}`).replace(/\/$/, "");
}

router.post("/generate", async (req, res) => {
    try {
        const result = await generatePowPpt(req.body);
        const relativeUrl = `/output/pow/${encodeURIComponent(result.fileName)}`;
        const fileUrl = `${publicBaseUrl(req)}${relativeUrl}`;
        return res.status(201).json({
            success: true,
            message: "Proof of Work PPT generated successfully.",
            fileName: result.fileName,
            fileUrl,
            downloadUrl: fileUrl,
            totalSlides: result.totalSlides,
            sitesProcessed: result.sitesProcessed,
            imagesRequested: result.imagesRequested,
            imagesProcessed: result.imagesProcessed,
            warnings: result.warnings,
        });
    } catch (error) {
        const [code, ...messageParts] = String(error?.message || "POW PPT generation failed").split(":");
        const knownCode = /^[A-Z][A-Z0-9_]+$/.test(code) ? code : "POW_PPT_GENERATION_FAILED";
        const message = messageParts.length ? messageParts.join(":").trim() : code;
        return res.status(400).json({
            success: false,
            error: { code: knownCode, message },
        });
    }
});

export default router;

