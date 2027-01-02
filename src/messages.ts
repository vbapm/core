export enum Message {
	UpdateAvailable = "update-available",

	BuildProjectLoading = "build-project-loading",
	BuildTargetBuilding = "build-target-building",
	BuildLockfileWriting = "build-lockfile-writing",
	BuildChecking = "build-checking",
	BuildChecked = "build-checked",

	ExportProjectLoading = "export-project-loading",
	ExportToStaging = "export-to-staging",
	ExportToProject = "export-to-project",

	UpdateProjectLoading = "update-project-loading",
	UpdateTargetUpdating = "update-target-updating",

	ProjectUpdating = "project-updating",
	DependenciesResolving = "dependencies-resolving",
	DependenciesFetching = "dependencies-fetching",
	ExportLoading = "export-loading",
	PatchApplyChanges = "patch-apply-changes",
	PatchAddSrc = "patch-add-src",
	PatchRemoveSrc = "patch-remove-src",
	PatchAddDependency = "patch-add-dependency",
	PatchRemoveDependency = "patch-remove-dependency",
	PatchAddReference = "patch-add-reference",
	PatchRemoveReference = "patch-remove-reference",

	RegistrySourceLocalOnly = "registry-source-local-only",
	RegistrySourceSkipPull = "registry-source-skip-pull",

	EncodingLossWarning = "encoding-loss-warning",
	SourceNameMismatch = "source-name-mismatch",
	MixedLineEndings = "mixed-line-endings",
	SourceEncodingDeclared = "source-encoding-declared",
	SourceEncodingUndetermined = "source-encoding-undetermined",
	SourceEncodingMismatch = "source-encoding-mismatch",
	CodeProblems = "code-problems",
	CodeUnchecked = "code-unchecked",
	DeclarationProblems = "declaration-problems",
	DeclarationsMissing = "declarations-missing",
	DeprecatedSrc = "deprecated-src",
	CodenameIgnored = "codename-ignored"
}
