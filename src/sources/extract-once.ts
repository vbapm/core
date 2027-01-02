import { randomBytes } from "crypto";
import { renameSync } from "fs";
import { rm } from "fs/promises";
import { ensureDir } from "../utils/fs";
import { basename, dirname, join } from "../utils/path";
import { unzip, UnzipOptions } from "../utils/zip";

export interface ExtractOptions {
	isExtracted: (dest: string) => Promise<boolean>;
	/** Change the extracted files before they are used. */
	prepare?: (dir: string) => void;
	unzip?: UnzipOptions;
}

/**
 * Extract an archive into a shared cache atomically.
 *
 * Several processes can need the same archive at once (parallel Jest workers each run their own `vba`
 * process). Each caller extracts into a unique temp directory and then atomically renames it into place;
 * a caller that loses the rename race reuses the directory the winner published. This avoids the
 * `ENOENT: utime` crash that happened when two unzips wrote to the same directory.
 */
export async function extractOnce(
	file: string,
	dest: string,
	options: ExtractOptions
): Promise<void> {
	const { isExtracted, prepare } = options;
	if (await isExtracted(dest)) return;

	// A sibling is on the same volume, so that the final rename is atomic
	const suffix = `${process.pid}-${randomBytes(4).toString("hex")}`;
	const tmp = join(dirname(dest), `.${basename(dest)}-tmp-${suffix}`);
	await ensureDir(tmp);

	try {
		await unzip(file, tmp, options.unzip);
		prepare?.(tmp);

		for (let attempt = 1; ; attempt++) {
			try {
				renameSync(tmp, dest);
				break;
			} catch (err: any) {
				// Another process published `dest` first; reuse theirs. If it isn't
				// actually ready, surface the rename error instead.
				if (await isExtracted(dest)) break;

				// On Windows, an antivirus can still be reading the new files
				if (attempt === 5 || !["EACCES", "EBUSY", "EPERM"].includes(err.code)) throw err;
				await new Promise(resolve => setTimeout(resolve, 100 * 2 ** attempt));
			}
		}
	} finally {
		// Best-effort cleanup of our temp dir (no-op after a successful rename).
		await rm(tmp, { recursive: true, force: true }).catch(() => {});
	}
}
