import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";

const TEMP_DIR = fileURLToPath(new URL("../temp", import.meta.url));

function ensureTempDirectory() {
    try {
        fs.mkdirSync(TEMP_DIR, { recursive: true, mode: 0o700 });
        if (!fs.lstatSync(TEMP_DIR).isDirectory()) {
            throw new Error("The project temp path must be a directory, not a symbolic link.");
        }
        return TEMP_DIR;
    } catch (error) {
        console.error(`[TEMP] Cannot prepare project directory ${TEMP_DIR}`, error);
        throw error;
    }
}

export function initializeTempDirectory() {
    const directory = ensureTempDirectory();
    try {
        fs.accessSync(directory, fs.constants.W_OK | fs.constants.X_OK);
    } catch (error) {
        console.error(`[TEMP] Project directory is not writable: ${directory}`, error);
        throw error;
    }
    // libvips (Sharp) uses TMPDIR for native scratch files when it spills to disk.
    process.env.TMPDIR = directory;
}

export function createRequestTempDirectory(prefix) {
    if (!/^[a-z0-9-]+-$/.test(prefix)) {
        throw new TypeError("Invalid request temp directory prefix.");
    }

    const root = ensureTempDirectory();
    let directory;
    try {
        directory = fs.mkdtempSync(path.join(root, prefix));
    } catch (error) {
        console.error(`[TEMP] Cannot create ${prefix} workspace in ${root}`, error);
        throw error;
    }

    return {
        directory,
        async cleanup() {
            try {
                await fs.promises.rm(directory, {
                    recursive: true,
                    force: true,
                    maxRetries: 3,
                    retryDelay: 100,
                });
            } catch (error) {
                console.error(`[TEMP] Cannot remove workspace ${directory}`, error);
            }
        },
    };
}

// Keep the usual public filename unless another job already published it.
export async function publishUniqueFile(source, outputDirectory, preferredName) {
    const { name, ext } = path.parse(preferredName);
    let fileName = preferredName;
    for (let suffix = 2; ; suffix += 1) {
        try {
            await fs.promises.copyFile(source, path.join(outputDirectory, fileName), fs.constants.COPYFILE_EXCL);
            return fileName;
        } catch (error) {
            if (error.code !== "EEXIST") throw error;
            fileName = `${name}_${suffix}${ext}`;
        }
    }
}
