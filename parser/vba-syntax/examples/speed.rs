//! Measures the tokenizer and the parser on the VBA files of a folder:
//! `cargo run --release --example speed <folder>`

use std::path::Path;
use std::sync::atomic::{AtomicUsize, Ordering};
use std::time::{Duration, Instant};
use std::{fs, hint, io, thread};

use vba_syntax::Lexer;

fn main() -> io::Result<()> {
	let folder = std::env::args().nth(1).expect("the folder is missing");
	let mut files = Vec::new();
	read_folder(Path::new(&folder), &mut files)?;
	// The largest ones first, so that no thread starts a long file at the end
	files.sort_by_key(|file| std::cmp::Reverse(file.len()));
	let size: usize = files.iter().map(String::len).sum();
	println!("{} files, {} kB", files.len(), size / 1024);
	let tokenize = |code: &str| Lexer::new(code).map_or(0, Iterator::count);
	let parse = |code: &str| vba_syntax::parse(code).map_or(0, |tree| tree.nodes().len());
	for threads in [1, 2, 4, 8] {
		println!(
			"{threads} threads: tokenizer {:.1} ms, tokenizer and parser {:.1} ms",
			best(&files, threads, tokenize),
			best(&files, threads, parse)
		);
	}
	Ok(())
}

/// The shortest time in milliseconds.
fn best(files: &[String], threads: usize, read: impl Fn(&str) -> usize + Sync) -> f64 {
	let times = (0..20).map(|_| measure(files, threads, &read));
	times.min().unwrap_or_default().as_secs_f64() * 1000.0
}

fn measure(files: &[String], threads: usize, read: &(impl Fn(&str) -> usize + Sync)) -> Duration {
	let next = AtomicUsize::new(0);
	let start = Instant::now();
	thread::scope(|scope| {
		for _ in 0..threads {
			scope.spawn(|| {
				while let Some(file) = files.get(next.fetch_add(1, Ordering::Relaxed)) {
					hint::black_box(read(file));
				}
			});
		}
	});
	start.elapsed()
}

fn read_folder(folder: &Path, files: &mut Vec<String>) -> io::Result<()> {
	for entry in fs::read_dir(folder)? {
		let path = entry?.path();
		if path.is_dir() {
			read_folder(&path, files)?;
		} else if path.extension().is_some_and(|extension| {
			["bas", "cls", "frm"]
				.iter()
				.any(|vba| extension.eq_ignore_ascii_case(vba))
		}) {
			// The speed does not depend on having the right encoding
			files.push(String::from_utf8_lossy(&fs::read(path)?).into_owned());
		}
	}
	Ok(())
}
