import { Config } from "../config";
import {
	Dependency,
	isGitDependency,
	isRegistryDependency,
	isSameGitDependency
} from "../manifest/dependency";
import { resolve } from "../sources";
import { Registration, toDependency } from "../sources/registration";
import { DependencyGraph } from "./dependency-graph";

export interface Resolution {
	name: string;
	range: string[];
	preferred?: Registration;
	registered: Registration[];
}
export type ResolutionGraph = Map<string, Resolution>;
export type ResolutionGraphEntry = [string, Resolution];

export class Resolver implements Iterable<ResolutionGraphEntry> {
	config: Config;
	graph: ResolutionGraph;
	loading: Map<string, Promise<Registration[]>>;
	preferred: Map<string, Registration>;

	constructor(config: Config) {
		this.config = config;
		this.graph = new Map();
		this.loading = new Map();
		this.preferred = new Map();
	}

	async get(dependency: Dependency): Promise<Resolution> {
		const { name } = dependency;

		if (this.loading.has(name)) await this.loading.get(name);
		let resolution: Resolution | undefined = this.graph.get(name);

		if (!resolution) {
			const locked = this.getLocked(dependency);
			const loading = locked ? Promise.resolve([locked]) : resolve(this.config.sources, dependency);
			this.loading.set(name, loading);

			const registered = await loading;
			resolution = {
				name,
				range: [],
				registered
			};

			if (this.preferred.has(name)) {
				resolution.preferred = this.preferred.get(name);
			}

			this.loading.delete(name);
			this.graph.set(name, resolution);
		}

		if (isRegistryDependency(dependency)) {
			resolution.range.push(dependency.version);
		}

		return resolution;
	}

	getRegistration(id: string): Registration | undefined {
		const [name, version] = id.split("@", 2);
		if (!this.graph.has(name)) return;
		const { registered } = this.graph.get(name)!;
		return registered.find(registration => registration.version === version);
	}

	/** A branch or a tag can move, so the commit in the lockfile is kept until its dependency changes. */
	private getLocked(dependency: Dependency): Registration | undefined {
		const registration = this.preferred.get(dependency.name);
		if (!registration || !isGitDependency(dependency)) return;

		const locked = toDependency(registration);
		if (isGitDependency(locked) && isSameGitDependency(dependency, locked)) return registration;
	}

	prefer(preferred: DependencyGraph) {
		for (const registration of preferred) {
			this.preferred.set(registration.name, registration);
		}
	}

	[Symbol.iterator]() {
		return this.graph.entries();
	}
}
