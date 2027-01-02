import dedent from "@timhall/dedent";
import { Args } from "mri";
import { declareLibraries } from "../actions/declare-libraries";
import { env } from "../env";
import { relative } from "../utils/path";

const help = dedent`
  Write the files that describe the referenced libraries for the checks of "vbapm build",
  and list them in the [declarations] of vbaproject.toml (Windows only)

  Usage: vbapm declare [<name>...]

  Options:
    <name>          Name of a library in [references], also the ones of the dependencies.
                    By default, all the libraries without a declaration file

  Examples:
  vbapm declare
  vbapm declare Scripting ADODB
  `;

export default async function (args: Args) {
	if (args.help) {
		console.log(help);
		return;
	}

	const libraries = await declareLibraries(args._.map(String));
	for (const { name, path } of libraries) {
		console.log(`Described ${name} in ${relative(env.cwd, path)}`);
	}
	if (libraries.length === 0) {
		console.log("All the referenced libraries already have a declaration file");
	}
}
