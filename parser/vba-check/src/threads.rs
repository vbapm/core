use std::num::NonZeroUsize;
use std::sync::atomic::{AtomicUsize, Ordering};

/// Does something with each number of a list, on several threads. The list has all the numbers from 0
/// to its length, in the order to start them, and the results are in the order of the numbers.
pub(crate) fn map<T: Send>(
	order: &[usize],
	threads: NonZeroUsize,
	work: impl Fn(usize) -> T + Sync,
) -> Vec<T> {
	let threads = threads.get().min(order.len());
	let next = AtomicUsize::new(0);
	let run = || {
		let mut results = Vec::new();
		while let Some(&number) = order.get(next.fetch_add(1, Ordering::Relaxed)) {
			results.push((number, work(number)));
		}
		results
	};
	let mut results = if threads < 2 {
		// Some systems, such as WebAssembly, cannot start a thread
		run()
	} else {
		std::thread::scope(|scope| {
			let others: Vec<_> = (1..threads).map(|_| scope.spawn(run)).collect();
			let mut results = run();
			for other in others {
				match other.join() {
					Ok(more) => results.extend(more),
					Err(panic) => std::panic::resume_unwind(panic),
				}
			}
			results
		})
	};
	results.sort_unstable_by_key(|(number, _)| *number);
	results.into_iter().map(|(_, result)| result).collect()
}
