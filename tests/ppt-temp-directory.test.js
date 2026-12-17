import assert from "node:assert/strict";
import { once } from "node:events";
import fs from "node:fs/promises";
import { createServer, Server } from "node:http";
import path from "node:path";
import test from "node:test";
import { setTimeout } from "node:timers/promises";
import { fileURLToPath, pathToFileURL } from "node:url";
import JSZip from "jszip";
import PptxGenJS from "pptxgenjs";
import sharp from "sharp";
import * as XLSX from "xlsx";
import { createRequestTempDirectory, publishUniqueFile } from "../services/tempDirectory.js";

const projectRoot = fileURLToPath(new URL("../", import.meta.url));
const manualApi = "/api/ppt/generate-proposal";
const templateApi = "/api/template-ppt";

async function waitFor(check, description) {
    const deadline = Date.now() + 15_000;
    do {
        const result = await check();
        if (result) return result;
        await setTimeout(25);
    } while (Date.now() < deadline);
    assert.fail(`Timed out waiting for ${description}`);
}

async function createFixtures(root) {
    const image = await sharp({
        create: { width: 32, height: 24, channels: 3, background: "#336699" },
    }).png().toBuffer();
    const imageData = `data:image/png;base64,${image.toString("base64")}`;
    const template = new PptxGenJS();
    const slide = template.addSlide();
    slide.addText("{siteName}", { objectName: "Site Label", x: 1, y: 1, w: 5, h: 1 });
    slide.addImage({ data: imageData, objectName: "Site Image", x: 1, y: 2, w: 4, h: 3 });
    const templateBuffer = await template.write({ outputType: "nodebuffer" });
    const registry = path.join(root, "TemplatedbasedPPT generate", "templates", "test-template");
    await fs.mkdir(registry, { recursive: true });
    await fs.writeFile(path.join(registry, "template.pptx"), templateBuffer);
    await fs.writeFile(path.join(registry, "config.json"), JSON.stringify({
        templateFileName: "test-template.pptx",
        cover: { enabled: false, slideNumber: null },
        grouping: { enabled: false, dividerSlide: null },
        record: {
            slideNumber: 1,
            textBindings: [{ shapeName: "Site Label", template: "{siteName}" }],
            imageShape: "Site Image",
        },
    }));

    const proofTemplate = new PptxGenJS();
    for (let number = 1; number <= 18; number += 1) {
        const proofSlide = proofTemplate.addSlide();
        proofSlide.addText(`Slide ${number}`, {
            objectName: number === 1 ? "Rectangle 7" : "Title 1", x: 1, y: 1, w: 5, h: 1,
        });
        if (number === 1 || number === 3) {
            proofSlide.addImage({
                data: imageData, objectName: number === 1 ? "Picture 1" : "Picture Placeholder 2",
                x: 1, y: 2, w: 4, h: 3,
            });
        }
    }
    const proofDirectory = path.join(root, "proof_of_Work");
    await fs.mkdir(proofDirectory);
    await proofTemplate.writeFile({ fileName: path.join(proofDirectory, "powppttemplate.pptx") });
    return { image, templateBuffer };
}

async function readJson(response, expectedStatus) {
    const body = await response.json();
    assert.equal(response.status, expectedStatus, JSON.stringify(body));
    return body;
}

async function verifyPptx(response, expectedText) {
    assert.equal(response.status, 200);
    const deck = await JSZip.loadAsync(await response.arrayBuffer(), { checkCRC32: true });
    assert.ok(deck.file("ppt/presentation.xml"));
    const slides = await Promise.all(deck.file(/^ppt\/slides\/slide\d+\.xml$/).map((file) => file.async("string")));
    assert.ok(slides.some((slide) => slide.includes(expectedText)), `Missing slide text ${expectedText}`);
}

test("PPT routes isolate and clean scratch files without a usable system temp directory", { timeout: 60_000 }, async (t) => {
    // Run the real server in a fixture project with no production files or .env.
    const fixture = createRequestTempDirectory("test-ppt-");
    let stopServers;
    t.after(async () => {
        try {
            await stopServers?.();
        } finally {
            await fixture.cleanup();
        }
    });
    const root = path.join(fixture.directory, "app");
    const temp = path.join(root, "temp");
    const unavailableTemp = path.join(fixture.directory, "missing", "system-temp");
    await fs.mkdir(root);
    for (const name of ["package.json", "server.js", "routes", "services"]) {
        await fs.cp(path.join(projectRoot, name), path.join(root, name), { recursive: true });
    }
    await fs.symlink(path.join(projectRoot, "node_modules"), path.join(root, "node_modules"), "junction");
    const { image, templateBuffer } = await createFixtures(root);

    const imageRequests = new Map();
    const assets = createServer((req, res) => {
        if (req.url === "/template.pptx") {
            res.end(templateBuffer);
        } else if (req.url === "/proof.png") {
            res.setHeader("Content-Type", "image/png");
            res.end(image);
        } else {
            imageRequests.set(req.url, res);
        }
    });
    assets.listen(0, "127.0.0.1");
    await once(assets, "listening");
    const assetUrl = `http://127.0.0.1:${assets.address().port}`;

    let server;
    const originalListen = Server.prototype.listen;
    const listenMock = t.mock.method(Server.prototype, "listen", function (...args) {
        server = this;
        return originalListen.call(this, 0, "127.0.0.1", ...args.slice(1));
    });
    const originalCwd = process.cwd();
    const env = {
        TEMP: unavailableTemp,
        TMP: unavailableTemp,
        TMPDIR: unavailableTemp,
        POW_IMAGE_ALLOWED_HOSTS: "127.0.0.1",
        NO_PROXY: "127.0.0.1",
        no_proxy: "127.0.0.1",
    };
    const originalEnv = new Map(Object.keys(env).map((key) => [key, process.env[key]]));
    const fatalEvents = ["uncaughtException", "unhandledRejection"];
    const listeners = new Map(fatalEvents.map((event) => [event, process.listeners(event)]));
    stopServers = async () => {
        await Promise.all([server, assets].filter(Boolean).map((httpServer) => new Promise((resolve) => {
            httpServer.close(resolve);
            httpServer.closeAllConnections();
        })));
        for (const [event, original] of listeners) {
            for (const listener of process.listeners(event)) {
                if (!original.includes(listener)) process.off(event, listener);
            }
        }
        for (const [key, value] of originalEnv) {
            if (value === undefined) delete process.env[key];
            else process.env[key] = value;
        }
    };

    Object.assign(process.env, env);
    process.chdir(fixture.directory);
    try {
        await import(pathToFileURL(path.join(root, "server.js")).href);
    } finally {
        process.chdir(originalCwd);
        listenMock.mock.restore();
    }
    if (!server.listening) await once(server, "listening");
    const base = `http://127.0.0.1:${server.address().port}`;
    const postJson = (url, body) => fetch(base + url, {
        method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify(body),
    });
    const waitForEmptyTemp = () => waitFor(async () => (await fs.readdir(temp)).length === 0, "temp cleanup");
    const manualStatus = (jobId) => waitFor(async () => {
        const response = await fetch(`${base}/api/ppt/job-status/${jobId}`);
        const status = await response.json();
        assert.equal(response.status, status.status === "error" ? 500 : 200, JSON.stringify(status));
        return status.status !== "processing" && status;
    }, `proposal ${jobId} completion`);

    assert.deepEqual(await fs.readdir(temp), []);
    assert.equal(process.env.TMPDIR, temp);
    assert.equal(process.env.TEMP, unavailableTemp);
    assert.equal(process.env.TMP, unavailableTemp);
    await assert.rejects(fs.stat(unavailableTemp), { code: "ENOENT" });
    await fs.rmdir(temp);

    const proposals = await Promise.all(["first", "fail", "second"].map(async (name) => readJson(await postJson(manualApi, {
        baseUrl: assetUrl, TemplatePath: "/template.pptx", DynamicSlideNo: 1,
        rows: [{ SiteName: name, State: "Test", MediaImage: `${assetUrl}/${name}.png` }],
    }), 202)));
    assert.equal(new Set(proposals.map((job) => job.jobId)).size, proposals.length);
    await waitFor(() => imageRequests.size === proposals.length, "three simultaneous image downloads");
    const workspaces = await fs.readdir(temp);
    assert.equal(workspaces.length, proposals.length);
    const activeDir = workspaces[0];
    const files = await fs.readdir(path.join(temp, activeDir, "templates"));
    const privateFile = `temp/${activeDir}/templates/${files[0]}`;
    assert.equal((await fetch(`${base}/${privateFile}`)).status, 404);
    assert.equal((await fetch(`${base}/output/..%2f${privateFile}`)).status, 404);

    imageRequests.get("/fail.png").writeHead(500).end();
    const failed = await manualStatus(proposals[1].jobId);
    assert.equal(failed.status, "error", JSON.stringify(failed));
    await waitFor(async () => (await fs.readdir(temp)).length === 2, "only the failed workspace to be cleaned");
    for (const name of ["first", "second"]) imageRequests.get(`/${name}.png`).end(image);
    const completed = await Promise.all([proposals[0], proposals[2]].map(({ jobId }) => manualStatus(jobId)));
    assert.notEqual(completed[0].fileName, completed[1].fileName);
    for (const [index, name] of ["first", "second"].entries()) {
        const { status, fileUrl } = completed[index];
        assert.equal(status, "success", JSON.stringify(completed[index]));
        await verifyPptx(await fetch(base + new URL(fileUrl).pathname), name);
    }
    await waitForEmptyTemp();

    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, XLSX.utils.json_to_sheet([{ "Site Name": "Excel site" }]), "Media");
    const form = new FormData();
    form.set("templateId", "test-template");
    form.set("excel", new Blob([XLSX.write(workbook, { type: "buffer", bookType: "xlsx" })]), "data.xlsx");
    const templateJob = await readJson(await fetch(base + templateApi + "/process", { method: "POST", body: form }), 202);
    const templateResult = await waitFor(async () => {
        const status = await readJson(await fetch(base + templateJob.statusUrl), 200);
        return ["completed", "failed"].includes(status.status) && status;
    }, "Excel template generation");
    assert.equal(templateResult.status, "completed", JSON.stringify(templateResult));
    await verifyPptx(await fetch(base + templateResult.downloadUrl), "Excel site");
    const preview = await fetch(`${base}${templateApi}/templates/test-template/preview`);
    assert.equal(preview.status, 200);
    assert.equal((await sharp(Buffer.from(await preview.arrayBuffer())).metadata()).format, "png");
    await waitForEmptyTemp();

    const proof = await readJson(await postJson("/api/pow-ppt/generate", {
        campaign: { name: "Test campaign" },
        presentation: { logo_url: `${assetUrl}/proof.png` },
        sites: [{ pow_images: [{ url: `${assetUrl}/proof.png` }] }],
    }), 201);
    assert.equal(proof.imagesProcessed, 1);
    await verifyPptx(await fetch(base + new URL(proof.fileUrl).pathname), "Test campaign");
    await waitForEmptyTemp();

    await fs.rmdir(temp);
    await fs.writeFile(temp, "existing file");
    const blocked = await readJson(await postJson(manualApi, { rows: [{ SiteName: "blocked" }] }), 202);
    assert.equal((await manualStatus(blocked.jobId)).status, "error");
    assert.equal(await fs.readFile(temp, "utf8"), "existing file");
    await verifyPptx(await fetch(base + new URL(completed[0].fileUrl).pathname), "first");
});

test("simultaneous publication preserves outputs with the same preferred name", async (t) => {
    const workspace = createRequestTempDirectory("test-publish-");
    t.after(() => workspace.cleanup());
    const files = [path.join(workspace.directory, "a"), path.join(workspace.directory, "b")];
    await Promise.all(files.map((file) => fs.writeFile(file, path.basename(file))));
    const names = await Promise.all(files.map((file) => publishUniqueFile(file, workspace.directory, "existing.pptx")));
    assert.deepEqual(new Set(names), new Set(["existing.pptx", "existing_2.pptx"]));
    assert.deepEqual(await Promise.all(names.map((name) => fs.readFile(path.join(workspace.directory, name), "utf8"))), ["a", "b"]);
});
