import { acquireE2ELock } from "../e2e-lock";

// The lock does nothing on other systems.
const describeWindows = process.platform === "win32" ? describe : describe.skip;

describeWindows("e2e lock", () => {
	const pipe = `\\\\.\\pipe\\vbapm-e2e-test-${process.pid}`;

	beforeEach(() => {
		jest.spyOn(console, "log").mockImplementation(() => {});
	});

	afterEach(() => {
		jest.restoreAllMocks();
	});

	test("refuses a second run and says who holds the lock", async () => {
		const release = await acquireE2ELock({ label: "first", timeoutMs: 0, pipe });
		try {
			await expect(acquireE2ELock({ label: "second", timeoutMs: 0, pipe })).rejects.toThrow(
				`first in ${process.cwd()} (PID ${process.pid}`
			);
		} finally {
			release();
		}
	});

	test("waits for the first run to release the lock", async () => {
		const release = await acquireE2ELock({ label: "first", timeoutMs: 10_000, pipe });
		let acquired = false;
		const second = acquireE2ELock({ label: "second", timeoutMs: 10_000, pipe }).then(
			releaseSecond => {
				acquired = true;
				return releaseSecond;
			}
		);

		await new Promise(resolve => setTimeout(resolve, 300));
		expect(acquired).toBe(false);

		release();
		(await second)();
		expect(acquired).toBe(true);
	}, 15_000);
});
