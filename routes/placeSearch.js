import axios from "axios";
import { randomUUID } from "node:crypto";
import { Router } from "express";

const router = Router();

const GOOGLE_AUTOCOMPLETE_URL = "https://places.googleapis.com/v1/places:autocomplete";
const GOOGLE_PLACE_DETAILS_URL = "https://places.googleapis.com/v1/places";

function getGoogleApiKey() {
    return process.env.GOOGLE_MAPS_API_KEY || process.env.VITE_GOOGLE_MAP_API;
}

function httpError(statusCode, message, code = "PLACE_SEARCH_ERROR") {
    const error = new Error(message);
    error.statusCode = statusCode;
    error.code = code;
    return error;
}

function getSessionToken(value) {
    const token = typeof value === "string" ? value.trim() : "";
    return token || randomUUID();
}

function normalizeLocationBias(value) {
    if (!value) return undefined;

    const latitude = Number(value.latitude);
    const longitude = Number(value.longitude);
    const radiusMeters = Number(value.radiusMeters ?? 50000);

    if (!Number.isFinite(latitude) || !Number.isFinite(longitude)) {
        throw httpError(400, "locationBias requires valid latitude and longitude.", "INVALID_LOCATION_BIAS");
    }

    if (!Number.isFinite(radiusMeters) || radiusMeters < 0 || radiusMeters > 50000) {
        throw httpError(400, "locationBias radiusMeters must be between 0 and 50000.", "INVALID_LOCATION_BIAS");
    }

    return {
        circle: {
            center: { latitude, longitude },
            radius: radiusMeters,
        },
    };
}

function normalizeSuggestions(data) {
    return (data?.suggestions || []).map((suggestion) => {
        const place = suggestion.placePrediction;
        const query = suggestion.queryPrediction;
        const prediction = place || query;
        const isPlace = Boolean(place);

        return {
            kind: isPlace ? "place" : "query",
            placeId: place?.placeId || null,
            text: prediction?.text?.text || null,
            mainText: prediction?.structuredFormat?.mainText?.text || null,
            secondaryText: prediction?.structuredFormat?.secondaryText?.text || null,
            types: place?.types || [],
            distanceMeters: place?.distanceMeters ?? null,
        };
    }).filter((suggestion) => suggestion.text);
}

function normalizePlaceDetails(place) {
    return {
        id: place?.id || null,
        name: place?.displayName?.text || null,
        address: place?.formattedAddress || place?.shortFormattedAddress || null,
        coordinates: place?.location
            ? {
                latitude: Number(place.location.latitude),
                longitude: Number(place.location.longitude),
            }
            : null,
        viewport: place?.viewport || null,
        googleMapsUri: place?.googleMapsUri || null,
        types: place?.types || [],
        primaryType: place?.primaryType || null,
        primaryTypeDisplayName: place?.primaryTypeDisplayName?.text || null,
        businessStatus: place?.businessStatus || null,
        phone: place?.internationalPhoneNumber || place?.nationalPhoneNumber || null,
        websiteUri: place?.websiteUri || null,
        rating: place?.rating ?? null,
        userRatingCount: place?.userRatingCount ?? null,
        openingHours: place?.currentOpeningHours || null,
        regularOpeningHours: place?.regularOpeningHours || null,
        editorialSummary: place?.editorialSummary?.text || null,
        addressComponents: place?.addressComponents || [],
        plusCode: place?.plusCode || null,
        photos: (place?.photos || []).map((photo) => ({
            name: photo.name || null,
            widthPx: photo.widthPx || null,
            heightPx: photo.heightPx || null,
            authorAttributions: photo.authorAttributions || [],
        })),
        source: "Google Places API (New)",
    };
}

router.post("/autocomplete", async (req, res) => {
    const input = typeof req.body?.input === "string" ? req.body.input.trim() : "";
    const sessionToken = getSessionToken(req.body?.sessionToken);

    if (input.length < 2) {
        return res.json({ success: true, sessionToken, suggestions: [] });
    }

    const apiKey = getGoogleApiKey();
    if (!apiKey) {
        return res.status(500).json({
            success: false,
            message: "VITE_GOOGLE_MAP_API or GOOGLE_MAPS_API_KEY is not configured in the environment.",
        });
    }

    try {
        const requestBody = {
            input,
            sessionToken,
            includeQueryPredictions: Boolean(req.body?.includeQueryPredictions),
        };

        const locationBias = normalizeLocationBias(req.body?.locationBias);
        if (locationBias) requestBody.locationBias = locationBias;

        const includedRegionCodes = Array.isArray(req.body?.includedRegionCodes)
            ? req.body.includedRegionCodes
                .map((code) => String(code).trim().toLowerCase())
                .filter((code) => /^[a-z]{2}$/.test(code))
                .slice(0, 15)
            : [];
        if (includedRegionCodes.length > 0) requestBody.includedRegionCodes = includedRegionCodes;

        const includedPrimaryTypes = Array.isArray(req.body?.includedPrimaryTypes)
            ? req.body.includedPrimaryTypes
                .map((type) => String(type).trim())
                .filter(Boolean)
                .slice(0, 5)
            : [];
        if (includedPrimaryTypes.length > 0) requestBody.includedPrimaryTypes = includedPrimaryTypes;

        const response = await axios.post(GOOGLE_AUTOCOMPLETE_URL, requestBody, {
            headers: {
                "Content-Type": "application/json",
                "X-Goog-Api-Key": apiKey,
                "X-Goog-FieldMask": [
                    "suggestions.placePrediction.placeId",
                    "suggestions.placePrediction.text",
                    "suggestions.placePrediction.structuredFormat",
                    "suggestions.placePrediction.types",
                    "suggestions.placePrediction.distanceMeters",
                    "suggestions.queryPrediction.text",
                    "suggestions.queryPrediction.structuredFormat",
                ].join(","),
            },
            timeout: 15000,
        });

        return res.json({
            success: true,
            sessionToken,
            input,
            suggestions: normalizeSuggestions(response.data),
        });
    } catch (error) {
        if (error.statusCode) {
            return res.status(error.statusCode).json({
                success: false,
                code: error.code,
                message: error.message,
            });
        }

        console.error(
            "[PLACE-SEARCH] Autocomplete failed:",
            error.response?.data?.error?.message || error.message
        );
        return res.status(502).json({
            success: false,
            code: "GOOGLE_AUTOCOMPLETE_FAILED",
            message: "Google place suggestions could not be loaded.",
        });
    }
});

router.post("/details", async (req, res) => {
    const placeId = typeof req.body?.placeId === "string" ? req.body.placeId.trim() : "";
    const sessionToken = typeof req.body?.sessionToken === "string"
        ? req.body.sessionToken.trim()
        : "";

    if (!placeId) {
        return res.status(400).json({
            success: false,
            code: "PLACE_ID_REQUIRED",
            message: "placeId is required after the user selects a suggestion.",
        });
    }

    const apiKey = getGoogleApiKey();
    if (!apiKey) {
        return res.status(500).json({
            success: false,
            message: "VITE_GOOGLE_MAP_API or GOOGLE_MAPS_API_KEY is not configured in the environment.",
        });
    }

    try {
        const url = `${GOOGLE_PLACE_DETAILS_URL}/${encodeURIComponent(placeId)}`;
        const response = await axios.get(url, {
            params: sessionToken ? { sessionToken } : undefined,
            headers: {
                "Content-Type": "application/json",
                "X-Goog-Api-Key": apiKey,
                "X-Goog-FieldMask": [
                    "id",
                    "displayName",
                    "formattedAddress",
                    "shortFormattedAddress",
                    "location",
                    "viewport",
                    "googleMapsUri",
                    "types",
                    "primaryType",
                    "primaryTypeDisplayName",
                    "businessStatus",
                    "nationalPhoneNumber",
                    "internationalPhoneNumber",
                    "websiteUri",
                    "rating",
                    "userRatingCount",
                    "currentOpeningHours",
                    "regularOpeningHours",
                    "editorialSummary",
                    "addressComponents",
                    "plusCode",
                    "photos",
                ].join(","),
            },
            timeout: 15000,
        });

        return res.json({
            success: true,
            sessionToken: sessionToken || null,
            place: normalizePlaceDetails(response.data),
        });
    } catch (error) {
        console.error(
            "[PLACE-SEARCH] Place details failed:",
            error.response?.data?.error?.message || error.message
        );
        return res.status(502).json({
            success: false,
            code: "GOOGLE_PLACE_DETAILS_FAILED",
            message: "The selected place details could not be loaded.",
        });
    }
});

export default router;
