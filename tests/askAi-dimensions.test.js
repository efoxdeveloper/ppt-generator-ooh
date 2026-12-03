import test from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import {
    comparePptAndExcelDimensions,
    enrichSourceConflicts,
    extractPptExplicitValues,
} from "../routes/askAi.js";

test("normalizes an unlabeled PPT Width x Length pair against Excel Length/Width", () => {
    const ppt = extractPptExplicitValues("MYSURU : Front-Lit, 80x40");
    const comparison = comparePptAndExcelDimensions(ppt, {
        length: "40",
        width: "80",
    });

    assert.equal(comparison.equivalent, true);
    assert.equal(comparison.orientation, "width-length-normalized");
});

test("keeps a real dimension mismatch as different", () => {
    const ppt = extractPptExplicitValues("MYSURU : Front-Lit, 90x40");
    const comparison = comparePptAndExcelDimensions(ppt, {
        length: "40",
        width: "80",
    });

    assert.equal(comparison.equivalent, false);
    assert.equal(comparison.orientation, "different");
});

test("does not swap explicitly labeled PPT dimensions", () => {
    const ppt = extractPptExplicitValues("Length: 80x40");
    const comparison = comparePptAndExcelDimensions(ppt, {
        length: "40",
        width: "80",
    });

    assert.equal(ppt.dimensionOrder, "labelled");
    assert.equal(comparison.equivalent, false);
});

test("square dimensions remain equivalent", () => {
    const ppt = extractPptExplicitValues("MYSURU : Non-Lit, 25x25");
    const comparison = comparePptAndExcelDimensions(ppt, {
        length: "25",
        width: "25",
    });

    assert.equal(comparison.equivalent, true);
    assert.equal(comparison.orientation, "length-width");
});

test("latest import no longer marks swapped dimensions as conflicts", () => {
    const importDir = "imports/OOH031220261019";
    const result = JSON.parse(fs.readFileSync(`${importDir}/result.json`, "utf8"));
    const excel = JSON.parse(fs.readFileSync(`${importDir}/excel-data.json`, "utf8"));
    const slidesData = JSON.parse(fs.readFileSync(`${importDir}/slides.json`, "utf8"));
    const slides = Array.isArray(slidesData) ? slidesData : slidesData.slides;

    enrichSourceConflicts(result, excel.sheets, slides);

    assert.equal(result.media.length, 81);
    assert.equal(result.media.filter((item) => item.matchStatus === "Conflict").length, 0);
    assert.equal(result.media.filter((item) => item.matchStatus === "Matched").length, 81);
    assert.deepEqual(
        {
            length: result.media[0].length,
            width: result.media[0].width,
        },
        { length: 40, width: 80 }
    );
});
