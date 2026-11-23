import axios from "axios";
import { Router } from "express";

const router = Router();

const OPENAI_RESPONSES_URL = "https://api.openai.com/v1/responses";
const GOOGLE_GEOCODE_URL = "https://maps.googleapis.com/maps/api/geocode/json";
const GOOGLE_PLACES_SEARCH_URL = "https://places.googleapis.com/v1/places:searchText";
const GOOGLE_ROUTES_URL = "https://routes.googleapis.com/directions/v2:computeRoutes";
const DEFAULT_RADIUS_KM = 25;
const MAX_RADIUS_KM = 50;
const MAX_PLACES_PAGES = 3;
const DEFAULT_TRAFFIC_LOOKUP_LIMIT = 20;

const smartSearchSchema = {
    type: "object",
    additionalProperties: false,
    properties: {
        location: {
            type: "string",
            description: "The place, city, address, or landmark to use as the search center.",
        },
        category: {
            type: "string",
            description: "The place category to search for, such as college or university.",
        },
        searchQuery: {
            type: "string",
            description: "The exact institution name or search phrase to send to Google Places. Preserve specific names such as Jingle Bells School; remove only the location and radius words.",
        },
        radius: {
            type: ["number", "null"],
            description: "The radius requested by the user, or null when no radius was provided.",
        },
        radiusUnit: {
            type: "string",
            enum: ["km", "mi", "m"],
            description: "The unit used for radius.",
        },
    },
    required: ["location", "category", "searchQuery", "radius", "radiusUnit"],
};

function getGoogleApiKey() {
    return process.env.GOOGLE_MAPS_API_KEY || process.env.VITE_GOOGLE_MAP_API;
}

function extractResponseText(responseData) {
    if (typeof responseData?.output_text === "string") {
        return responseData.output_text.trim();
    }

    return (responseData?.output || [])
        .flatMap((item) => item.content || [])
        .filter((content) => content.type === "output_text")
        .map((content) => content.text || "")
        .join("\n")
        .trim();
}

function parseJsonResponse(text) {
    const cleaned = String(text || "")
        .trim()
        .replace(/^```(?:json)?\s*/i, "")
        .replace(/\s*```$/i, "");

    return JSON.parse(cleaned);
}

function createHttpError(statusCode, message, code = "SMART_SEARCH_ERROR") {
    const error = new Error(message);
    error.statusCode = statusCode;
    error.code = code;
    return error;
}

function normalizeSearchParameters(parsed) {
    const location = String(parsed?.location || "").trim();
    const category = String(parsed?.category || "college").trim() || "college";
    const searchQuery = String(parsed?.searchQuery || category).trim() || category;
    const rawRadius = parsed?.radius === null ? null : Number(parsed?.radius);
    const radius = Number.isFinite(rawRadius) && rawRadius > 0 ? rawRadius : null;
    const parsedRadiusUnit = ["km", "mi", "m"].includes(parsed?.radiusUnit)
        ? parsed.radiusUnit
        : "km";
    const radiusProvided = radius !== null;
    const radiusUnit = radiusProvided ? parsedRadiusUnit : "km";

    if (!location) {
        throw createHttpError(
            400,
            "Please include a location, for example: colleges near Bareilly.",
            "LOCATION_REQUIRED"
        );
    }

    const requestedRadius = radius ?? DEFAULT_RADIUS_KM;
    const radiusKm = radiusUnit === "mi"
        ? requestedRadius * 1.609344
        : radiusUnit === "m"
            ? requestedRadius / 1000
            : requestedRadius;

    if (!Number.isFinite(radiusKm) || radiusKm <= 0) {
        throw createHttpError(400, "The search radius must be greater than zero.", "INVALID_RADIUS");
    }

    if (radiusKm > MAX_RADIUS_KM) {
        throw createHttpError(
            400,
            `The search radius cannot exceed ${MAX_RADIUS_KM} km.`,
            "RADIUS_TOO_LARGE"
        );
    }

    return {
        location,
        category,
        searchQuery,
        radiusProvided,
        requestedRadius,
        requestedRadiusUnit: radiusUnit,
        radiusKm,
        radiusMeters: radiusKm * 1000,
    };
}

async function interpretMessage(message) {
    const apiKey = process.env.OPENAI_API_KEY;
    if (!apiKey) {
        throw createHttpError(
            500,
            "OPENAI_API_KEY is not configured in the environment.",
            "OPENAI_API_KEY_MISSING"
        );
    }

    const model = process.env.OPENAI_SMART_SEARCH_MODEL || process.env.OPENAI_MODEL || "gpt-4o-mini";
    const requestBody = {
        model,
        instructions: [
            "Extract a location search request from the user's message.",
            "Return only the requested JSON schema.",
            "Use a concise geocodable location such as 'Bareilly, Uttar Pradesh, India'.",
            "Infer the category from the request; distinguish school, college, university, hospital, shop, or another requested type.",
            "Preserve a specific institution or business name in searchQuery. For example, for 'jingle bells school bareilly', use searchQuery 'Jingle Bells School', category 'school', and location 'Bareilly, Uttar Pradesh, India'.",
            "For a general request such as 'all colleges near Bareilly', use searchQuery 'college' and category 'college'.",
            "Do not replace a specific name with a generic category.",
            "Set radius to null when the user does not specify one.",
            "Convert no units yourself; preserve the unit the user used as km, mi, or m.",
        ].join(" "),
        input: message,
        max_output_tokens: 300,
        stream: false,
        text: {
            format: {
                type: "json_schema",
                name: "smart_search_query",
                strict: true,
                schema: smartSearchSchema,
            },
        },
    };

    try {
        const response = await axios.post(OPENAI_RESPONSES_URL, requestBody, {
            headers: {
                Authorization: `Bearer ${apiKey}`,
                "Content-Type": "application/json",
            },
            timeout: 30000,
            responseType: "json",
        });

        const outputText = extractResponseText(response.data);
        if (!outputText) {
            throw new Error("OpenAI returned an empty interpretation.");
        }

        return normalizeSearchParameters(parseJsonResponse(outputText));
    } catch (error) {
        if (error.statusCode) throw error;

        console.error("[SMART-SEARCH] OpenAI interpretation failed:", error.message);
        throw createHttpError(
            502,
            "The natural-language search could not be interpreted.",
            "OPENAI_INTERPRETATION_FAILED"
        );
    }
}

async function geocodeLocation(location, apiKey) {
    let response;

    try {
        response = await axios.get(GOOGLE_GEOCODE_URL, {
            params: {
                address: location,
                key: apiKey,
                language: "en",
                region: "in",
            },
            timeout: 15000,
        });
    } catch (error) {
        console.error("[SMART-SEARCH] Google geocoding failed:", error.message);
        throw createHttpError(502, "Google could not resolve the requested location.", "GEOCODING_FAILED");
    }

    const firstResult = response.data?.status === "OK" ? response.data.results?.[0] : null;
    const coordinates = firstResult?.geometry?.location;
    if (!firstResult || !Number.isFinite(Number(coordinates?.lat)) || !Number.isFinite(Number(coordinates?.lng))) {
        throw createHttpError(
            400,
            `The location '${location}' could not be found.`,
            "LOCATION_NOT_FOUND"
        );
    }

    return {
        query: location,
        address: firstResult.formatted_address || location,
        latitude: Number(coordinates.lat),
        longitude: Number(coordinates.lng),
        locationType: firstResult.geometry?.location_type || null,
        placeId: firstResult.place_id || null,
        source: "Google Geocoding API",
    };
}

function distanceInMeters(from, to) {
    const earthRadiusMeters = 6371008.8;
    const latitudeDelta = (to.latitude - from.latitude) * Math.PI / 180;
    const longitudeDelta = (to.longitude - from.longitude) * Math.PI / 180;
    const fromLatitude = from.latitude * Math.PI / 180;
    const toLatitude = to.latitude * Math.PI / 180;
    const haversine = Math.sin(latitudeDelta / 2) ** 2
        + Math.cos(fromLatitude) * Math.cos(toLatitude) * Math.sin(longitudeDelta / 2) ** 2;

    return 2 * earthRadiusMeters * Math.asin(Math.sqrt(haversine));
}

function getPlaceId(place) {
    return place?.id || place?.name?.replace(/^places\//, "") || null;
}

function normalizePlace(place, center) {
    const location = place?.location;
    if (!Number.isFinite(Number(location?.latitude)) || !Number.isFinite(Number(location?.longitude))) {
        return null;
    }

    const coordinates = {
        latitude: Number(location.latitude),
        longitude: Number(location.longitude),
    };
    const distanceMeters = distanceInMeters(center, coordinates);
    const placeId = getPlaceId(place);

    return {
        placeId,
        name: place?.displayName?.text || null,
        address: place?.formattedAddress || place?.shortFormattedAddress || null,
        coordinates,
        distanceMeters: Math.round(distanceMeters),
        distanceKm: Math.round((distanceMeters / 1000) * 100) / 100,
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
        editorialSummary: place?.editorialSummary?.text || null,
        photos: (place?.photos || []).map((photo) => ({
            name: photo.name || null,
            widthPx: photo.widthPx || null,
            heightPx: photo.heightPx || null,
            authorAttributions: photo.authorAttributions || [],
        })),
        withinRadius: true,
        source: "Google Places API",
        ...(placeId ? {} : { warning: "Google did not return a place ID for this result." }),
    };
}

async function searchGooglePlaces(parameters, center, apiKey) {
    const fieldMask = [
        "places.id",
        "places.name",
        "places.displayName",
        "places.formattedAddress",
        "places.shortFormattedAddress",
        "places.location",
        "places.googleMapsUri",
        "places.types",
        "places.primaryType",
        "places.primaryTypeDisplayName",
        "places.businessStatus",
        "places.nationalPhoneNumber",
        "places.internationalPhoneNumber",
        "places.websiteUri",
        "places.rating",
        "places.userRatingCount",
        "places.currentOpeningHours",
        "places.editorialSummary",
        "places.photos",
    ].join(",");
    const places = [];
    let pageToken = null;

    try {
        for (let page = 0; page < MAX_PLACES_PAGES; page += 1) {
            const requestBody = {
                textQuery: parameters.searchQuery,
                pageSize: 20,
                rankPreference: "DISTANCE",
                languageCode: "en",
                locationBias: {
                    circle: {
                        center: {
                            latitude: center.latitude,
                            longitude: center.longitude,
                        },
                        radius: parameters.radiusMeters,
                    },
                },
            };

            if (pageToken) requestBody.pageToken = pageToken;

            const response = await axios.post(GOOGLE_PLACES_SEARCH_URL, requestBody, {
                headers: {
                    "Content-Type": "application/json",
                    "X-Goog-Api-Key": apiKey,
                    "X-Goog-FieldMask": fieldMask,
                },
                timeout: 20000,
            });

            places.push(...(response.data?.places || []));
            pageToken = response.data?.nextPageToken || null;
            if (!pageToken) break;
        }
    } catch (error) {
        const googleMessage = error.response?.data?.error?.message;
        console.error("[SMART-SEARCH] Google Places search failed:", googleMessage || error.message);
        throw createHttpError(
            502,
            "Google could not retrieve places for this search.",
            "PLACES_SEARCH_FAILED"
        );
    }

    const uniquePlaces = new Map();
    for (const place of places) {
        const normalized = normalizePlace(place, center);
        if (!normalized || normalized.distanceMeters > parameters.radiusMeters) continue;

        const key = normalized.placeId || `${normalized.coordinates.latitude},${normalized.coordinates.longitude}`;
        if (!uniquePlaces.has(key)) uniquePlaces.set(key, normalized);
    }

    return [...uniquePlaces.values()].sort((a, b) => a.distanceMeters - b.distanceMeters);
}

function parseGoogleDuration(duration) {
    const seconds = Number.parseFloat(String(duration || "").replace(/s$/, ""));
    return Number.isFinite(seconds) ? seconds : null;
}

function trafficColor(speed) {
    if (speed === "TRAFFIC_JAM" || speed === "TRAFFIC_JAM_HEAVY") return "#D32F2F";
    if (speed === "SLOW") return "#F9A825";
    return "#2E7D32";
}

function trafficLevel(speed) {
    if (speed === "TRAFFIC_JAM" || speed === "TRAFFIC_JAM_HEAVY") return "HIGH";
    if (speed === "SLOW") return "MEDIUM";
    return "LOW";
}

function summarizeTraffic(route) {
    const routeIntervals = route?.travelAdvisory?.speedReadingIntervals || [];
    const legIntervals = (route?.legs || []).flatMap(
        (leg) => leg.travelAdvisory?.speedReadingIntervals || []
    );
    const intervals = routeIntervals.length > 0 ? routeIntervals : legIntervals;
    const trafficDurationSeconds = parseGoogleDuration(route?.duration);
    const normalDurationSeconds = parseGoogleDuration(route?.staticDuration);
    const delaySeconds = trafficDurationSeconds !== null && normalDurationSeconds !== null
        ? Math.max(0, trafficDurationSeconds - normalDurationSeconds)
        : null;
    const delayPercent = delaySeconds !== null && normalDurationSeconds > 0
        ? Math.round((delaySeconds / normalDurationSeconds) * 100)
        : null;

    const highestSpeed = intervals.some((item) => item.speed === "TRAFFIC_JAM_HEAVY")
        ? "TRAFFIC_JAM_HEAVY"
        : intervals.some((item) => item.speed === "TRAFFIC_JAM")
            ? "TRAFFIC_JAM"
            : intervals.some((item) => item.speed === "SLOW")
                ? "SLOW"
                : "NORMAL";

    return {
        available: true,
        level: trafficLevel(highestSpeed),
        condition: highestSpeed,
        color: trafficColor(highestSpeed),
        observedAt: new Date().toISOString(),
        source: "Google Routes API",
        route: {
            distanceMeters: route?.distanceMeters ?? null,
            trafficDurationSeconds,
            normalDurationSeconds,
            delaySeconds,
            delayPercent,
            encodedPolyline: route?.polyline?.encodedPolyline || null,
        },
        segments: intervals.map((interval) => ({
            startPolylinePointIndex: interval.startPolylinePointIndex ?? 0,
            endPolylinePointIndex: interval.endPolylinePointIndex ?? null,
            speed: interval.speed || "NORMAL",
            level: trafficLevel(interval.speed),
            color: trafficColor(interval.speed),
        })),
    };
}

async function getTrafficForPlace(center, place, apiKey) {
    const fieldMask = [
        "routes.distanceMeters",
        "routes.duration",
        "routes.staticDuration",
        "routes.polyline.encodedPolyline",
        "routes.travelAdvisory.speedReadingIntervals",
        "routes.legs.travelAdvisory.speedReadingIntervals",
    ].join(",");

    const requestBody = {
        origin: {
            location: {
                latLng: {
                    latitude: center.latitude,
                    longitude: center.longitude,
                },
            },
        },
        destination: {
            location: {
                latLng: {
                    latitude: place.coordinates.latitude,
                    longitude: place.coordinates.longitude,
                },
            },
        },
        travelMode: "DRIVE",
        routingPreference: "TRAFFIC_AWARE",
        extraComputations: ["TRAFFIC_ON_POLYLINE"],
        polylineQuality: "OVERVIEW",
        languageCode: "en",
        units: "METRIC",
    };

    try {
        const response = await axios.post(GOOGLE_ROUTES_URL, requestBody, {
            headers: {
                "Content-Type": "application/json",
                "X-Goog-Api-Key": apiKey,
                "X-Goog-FieldMask": fieldMask,
            },
            timeout: 20000,
        });
        const route = response.data?.routes?.[0];

        if (!route) {
            return {
                available: false,
                reason: "Google did not return a driving route from the search center.",
                source: "Google Routes API",
            };
        }

        return summarizeTraffic(route);
    } catch (error) {
        const googleMessage = error.response?.data?.error?.message;
        console.warn(
            `[SMART-SEARCH] Traffic lookup failed for ${place.placeId || place.name}:`,
            googleMessage || error.message
        );
        return {
            available: false,
            reason: "Traffic data was not available for this place.",
            source: "Google Routes API",
        };
    }
}

async function addTrafficToPlaces(places, center, apiKey, trafficLookupLimit) {
    return Promise.all(places.map(async (place, index) => {
        if (index >= trafficLookupLimit) {
            return {
                ...place,
                traffic: {
                    available: false,
                    reason: `Traffic lookup limit of ${trafficLookupLimit} places reached.`,
                    source: "Google Routes API",
                },
            };
        }

        return {
            ...place,
            traffic: await getTrafficForPlace(center, place, apiKey),
        };
    }));
}

async function handleSearch(req, res) {
    const message = req.body?.message
        ?? req.body?.question
        ?? req.body?.prompt
        ?? req.query?.message
        ?? req.query?.question;

    if (typeof message !== "string" || !message.trim()) {
        return res.status(400).json({
            success: false,
            message: "Send a natural-language search in the 'message' field.",
            example: "Show me all colleges within 20 km of Bareilly",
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
        const parameters = await interpretMessage(message.trim());
        const center = await geocodeLocation(parameters.location, apiKey);
        const places = await searchGooglePlaces(parameters, center, apiKey);
        const requestedTrafficLimit = Number(
            req.body?.trafficLimit
            ?? req.query?.trafficLimit
            ?? process.env.SMART_SEARCH_TRAFFIC_LIMIT
            ?? DEFAULT_TRAFFIC_LOOKUP_LIMIT
        );
        const trafficLookupLimit = Number.isFinite(requestedTrafficLimit)
            ? Math.min(Math.max(Math.floor(requestedTrafficLimit), 0), places.length)
            : Math.min(DEFAULT_TRAFFIC_LOOKUP_LIMIT, places.length);
        const placesWithTraffic = await addTrafficToPlaces(
            places,
            center,
            apiKey,
            trafficLookupLimit
        );

        return res.json({
            success: true,
            message: "Smart search completed.",
            query: message.trim(),
            interpretation: {
                location: parameters.location,
                category: parameters.category,
                searchQuery: parameters.searchQuery,
                radiusProvided: parameters.radiusProvided,
                requestedRadius: parameters.requestedRadius,
                requestedRadiusUnit: parameters.requestedRadiusUnit,
            },
            center,
            searchArea: {
                shape: "circle",
                radiusKm: Math.round(parameters.radiusKm * 100) / 100,
                radiusMeters: Math.round(parameters.radiusMeters),
                center: {
                    latitude: center.latitude,
                    longitude: center.longitude,
                },
                filtering: "Results are filtered by straight-line distance from the geocoded center.",
            },
            resultCount: placesWithTraffic.length,
            traffic: {
                enabled: true,
                routeFrom: "The geocoded search center",
                lookupCount: trafficLookupLimit,
                lookupLimit: trafficLookupLimit,
                note: "Traffic describes road conditions on the driving route from the center to each place; it is not an indoor people count.",
            },
            places: placesWithTraffic,
            notes: [
                !parameters.radiusProvided
                    ? `No radius was specified, so a default radius of ${DEFAULT_RADIUS_KM} km was applied.`
                    : null,
                "Google may not return every place in an area; results are limited to the places returned by Google Places API.",
                "The frontend can plot center.latitude/longitude and each places[].coordinates on Google Maps.",
                "Traffic-aware route lookups may require the Routes API to be enabled and are billed separately by Google.",
            ].filter(Boolean),
        });
    } catch (error) {
        console.error("[SMART-SEARCH] Search failed:", error.message);
        return res.status(error.statusCode || 500).json({
            success: false,
            code: error.code || "SMART_SEARCH_ERROR",
            message: error.statusCode ? error.message : "Smart search failed.",
        });
    }
}

router.get("/health", (req, res) => {
    res.json({ message: "Smart search is ready to implement" });
});

router.post("/search", handleSearch);
router.get("/search", handleSearch);

export default router;
