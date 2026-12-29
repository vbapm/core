import dedent from "@timhall/dedent";
import { Args } from "mri";
import { initProject } from "../actions/init-project";
import { resolveBackgroundMode } from "../config";
import { CliError, ErrorCode } from "../errors";
import { TARGET_TYPES } from "../manifest/target";
import { extname } from "../utils/path";

const OFFICE_EXTENSION = /^\.(xl[a-z]{1,2}|doc[xm]?|dot[xm]?|pp[a-z]{1,2}|accd[a-z]|md[be])$/;

const help = dedent`
  Initialize a new project in the current directory

  Usage: vbapm init [options]

  Options:
    --target=TYPE           Add target of type TYPE to project (e.g. xlsm)
    --from=PATH             Create target and src from workbook/document
    --name=NAME             Set project name (default = --from or directory name)
    --package               Initialize as package
    --background            Use a hidden Excel instance (Windows only)
    --no-git                Skip initializing git repository
    --no-conf               Skip copying .gitignore, .gitattributes, .editorconfig

  Examples:
  vbapm init --target xlsm
  vbapm init --name calculations --package
  `;

export default async function (args: Args) {
	if (args.help) {
		console.log(help);
		return;
	}

	if (args._.length) {
		throw new CliError(ErrorCode.InitUnexpectedArgument, unexpectedArgumentMessage(args));
	}

	const target = <string | undefined>args.target;
	const from = <string | undefined>args.from;
	const name = <string | undefined>args.name;
	const pkg = !!args.package;
	const git = "git" in args ? <boolean>args.git : true;
	const configTemplates = "conf" in args ? <boolean>args.conf : true;
	const background =
		typeof args.background === "boolean" ? args.background : await resolveBackgroundMode();

	await initProject({ target, from, name, pkg, git, configTemplates, background });
}

function unexpectedArgumentMessage(args: Args): string {
	const message = [
		`Positional arguments aren't supported by "vbapm init" (received "${args._.join(" ")}").`
	];
	const suggestion = suggestOption(args);
	if (suggestion) message.push(suggestion);
	message.push('Try "vbapm help init" for more information.');

	return message.join("\n\n");
}

function suggestOption(args: Args): string | undefined {
	// An unquoted path with spaces is split into several arguments, the first of
	// which may have been consumed by --from (e.g. --from My Workbook.xlsm)
	const parts = [...args._];
	if (typeof args.from === "string" && !isOfficeFile(args.from)) parts.unshift(args.from);
	const value = parts.join(" ");

	if (isOfficeFile(value)) {
		const extension = extname(value).slice(1).toLowerCase();
		if (!TARGET_TYPES.includes(extension)) {
			const supported = TARGET_TYPES.map(type => `.${type}`).join(", ");
			return `To initialize from an existing file, use --from with a supported type (${supported}).`;
		}
		return `Did you mean --from "${value}"?`;
	}

	const type = value.replace(/^\./, "").toLowerCase();
	if (!args.target && !args.from && TARGET_TYPES.includes(type)) {
		return `Did you mean --target ${type}?`;
	}
	if (!args.name && !args.from) return `Did you mean --name "${value}"?`;

	return undefined;
}

function isOfficeFile(value: string): boolean {
	return OFFICE_EXTENSION.test(extname(value).toLowerCase());
}
