import dedent from "@timhall/dedent";
import { Args } from "mri";
import time from "pretty-hrtime";
import { buildProject } from "../actions/build-project";
import { checkBuild } from "../actions/check-build";
import { openTarget } from "../actions/open-target";
import { updateProject } from "../actions/update-project";
import { resolveBackgroundMode } from "../config";
import { CliError, ErrorCode } from "../errors";

const help = dedent`
  Build project from manifest (after backing up any existing built targets).

  Usage: vbapm build [options]

  Options:
    --target=TYPE   Build target of type TYPE
    --release       Exclude dev-* items from build
    --check         Check the VBA code without building (fails if VBA cannot compile it)
    --vba-only      Update VBA in an existing built target
    --background    Run the build in background mode (hidden Excel instance)
    --open          Keep the built target open after build (opens in visible Excel instance afterward for background builds)`;

export default async function (args: Args) {
	if (args.help) {
		console.log(help);
		return;
	}

	const start = process.hrtime();
	const target = <string | undefined>args.target;
	const addin = <string | undefined>args.addin;
	const release = !!args.release;

	if (args.check) {
		if (args.open || args["vba-only"]) {
			throw new CliError(
				ErrorCode.BuildOptionsConflict,
				"--check does not build anything, so it cannot be used with --open or --vba-only."
			);
		}
		await checkBuild({ target, release });
		console.log(`Done. ${time(process.hrtime(start))}`);
		return;
	}

	const background =
		typeof args.background === "boolean" ? !!args.background : await resolveBackgroundMode();
	const vbaOnly = !!args["vba-only"];

	if (vbaOnly) {
		await updateProject({ target, addin, release, open: !!args.open, background });
		console.log(`Done. ${time(process.hrtime(start))}`);
		return;
	}

	// In a visible (foreground) build, `open` keeps the freshly imported
	// workbook open in the user's existing Excel session. In a background build
	// the hidden instance is torn down, so instead pass no `open` and reopen the
	// built file in a visible Excel afterward.
	const open = !!args.open && !background;

	const path = await buildProject({
		target,
		addin,
		release,
		open,
		background
	});
	console.log(`Done. ${time(process.hrtime(start))}`);

	if (args.open) {
		console.log(`Opening built target: ${path}`);
		if (background) {
			await openTarget(path);
		}
	}
}
