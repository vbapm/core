import dedent from "@timhall/dedent";
import { Args } from "mri";
import { testProject } from "../actions/test-project";
import { resolveBackgroundMode } from "../config";

const help = dedent`
  Run tests for built target.

  Usage: vbapm test [options]

  Options:
    --target=TYPE   Run in pre-built target of type TYPE
    --background    Use a hidden Excel instance (Windows only)

  Notes:
  Currently, vbapm uses the following convention:

  Windows: "vba run Tests.Run CON"
  Mac:     "vba run Tests.Run /dev/stdout"

  For more information, see https://vba-blocks.com/guides/testing`;

export default async function (args: Args) {
	if (args.help) {
		console.log(help);
		return;
	}

	const test_args = args._;
	const target = args.target as string | undefined;
	const background =
		typeof args.background === "boolean" ? args.background : await resolveBackgroundMode();

	await testProject({ target, args: test_args, background });
}
