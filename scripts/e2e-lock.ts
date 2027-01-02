/**
 * Machine-wide lock for e2e runs, held through a Windows named pipe.
 *
 * Every worktree shares the same Excel, so the lock covers the whole machine.
 * Windows closes the pipe when its process ends, even after a crash, so the
 * lock can't go stale. The holder answers connections with details of its run.
 *
 * The lock follows the holder, not the processes it started. To stop a run, kill
 * its whole process tree, or a build in progress can outlive the lock.
 */
import { connect, createServer, type Server } from "node:net";
import { setTimeout as sleep } from "node:timers/promises";

const DEFAULT_PIPE = "\\\\.\\pipe\\vbapm-e2e";
const POLL_MS = 2_000;
const HELP = "If it looks stuck, see docs/development/e2e.md#getting-unstuck";

export interface LockOptions {
	label: string;
	timeoutMs: number;
	/** Overridden by tests so they never touch the real lock. */
	pipe?: string;
}

export async function acquireE2ELock({
	label,
	timeoutMs,
	pipe = DEFAULT_PIPE
}: LockOptions): Promise<() => void> {
	// Only Windows shares Excel instances between runs through COM.
	if (process.platform !== "win32") return () => {};

	const details = `${label} in ${process.cwd()} (PID ${process.pid}, started ${new Date().toLocaleTimeString()})`;
	const deadline = Date.now() + timeoutMs;
	let announced = false;

	while (true) {
		const server = await tryListen(pipe, details);
		if (server) return () => server.close();

		const holder = (await readHolder(pipe)) ?? "unknown run";
		if (Date.now() >= deadline) {
			throw new Error(`Another e2e run is in progress: ${holder}\n[e2e] ${HELP}`);
		}
		if (!announced) {
			console.log(`[e2e] waiting for another e2e run: ${holder}\n[e2e] ${HELP}`);
			announced = true;
		}
		await sleep(POLL_MS);
	}
}

/** Returns the server when this process gets the pipe, or null when it is taken. */
function tryListen(pipe: string, details: string): Promise<Server | null> {
	return new Promise((resolve, reject) => {
		const server = createServer(socket => {
			socket.on("error", () => {});
			socket.end(details);
		});
		server.once("error", (err: NodeJS.ErrnoException) =>
			err.code === "EADDRINUSE" ? resolve(null) : reject(err)
		);
		server.listen(pipe, () => resolve(server));
	});
}

function readHolder(pipe: string): Promise<string | null> {
	return new Promise(resolve => {
		let text = "";
		const socket = connect(pipe);
		socket.setTimeout(1_000, () => socket.destroy());
		socket.on("data", chunk => (text += chunk));
		socket.on("error", () => {});
		socket.on("close", () => resolve(text || null));
	});
}
