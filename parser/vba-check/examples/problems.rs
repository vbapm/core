//! Lists the mistakes that need more than the syntax, in the VBA files of a folder. All of them are
//! read as one project:
//! `cargo run --release --example problems <folder> [<number of threads>] [<library.d.vba>...]`
//!
//! With the declaration files of the libraries that the project references, in their order, the folder
//! must have all the modules of the project.

use std::path::{Path, PathBuf};
use std::time::Instant;
use std::{fs, io};

use vba_check::{File, Library, ModuleKind, Surroundings, check_project};

fn main() -> io::Result<()> {
	let mut args = std::env::args().skip(1);
	let folder = args.next().expect("the folder is missing");
	let threads = match args.next() {
		Some(number) => number.parse().expect("the number of threads is wrong"),
		None => std::thread::available_parallelism()?,
	};
	let libraries = args.map(fs::read_to_string);
	let libraries = libraries.collect::<io::Result<Vec<_>>>()?;
	let libraries: Vec<_> = libraries
		.iter()
		.map(|code| Library::new(code).expect("a declaration file has a mistake"))
		.collect();
	let libraries: Vec<_> = libraries.iter().map(Some).collect();
	let surroundings = Surroundings {
		libraries: &libraries,
		project_name: Some("VBAProject"),
		has_all_modules: !libraries.is_empty(),
		..Surroundings::default()
	};
	let mut paths = Vec::new();
	find_files(Path::new(&folder), &mut paths)?;
	let codes: Vec<_> = paths
		.iter()
		.map(|path| Ok(String::from_utf8_lossy(&fs::read(path)?).into_owned()))
		.collect::<io::Result<_>>()?;
	let all_code = codes.concat().to_lowercase();
	let files: Vec<_> = (paths.iter().zip(&codes))
		.map(|(path, code)| File {
			name: module_name(path, code),
			code,
			kind: module_kind(path, code, &all_code),
		})
		.collect();
	// The fastest of a few times, because other programs are running too
	let mut times = Vec::new();
	for _ in 0..5 {
		let start = Instant::now();
		check_project(&files, &surroundings, threads);
		times.push(start.elapsed());
	}
	let (mut count, mut wrong_files) = (0, 0);
	let reports = check_project(&files, &surroundings, threads);
	for ((path, code), report) in paths.iter().zip(&codes).zip(reports) {
		count += report.problems.len();
		wrong_files += usize::from(!report.problems.is_empty());
		for problem in report.problems {
			let before = &code[..problem.start as usize];
			let line = before.matches('\n').count() + 1;
			let text = code.lines().nth(line - 1).unwrap_or_default().trim();
			let message = problem.message(code);
			println!("{}:{line}: {message}\n    {text}", path.display());
		}
	}
	println!(
		"{} files, {wrong_files} with {count} problems. {} bytes in {:.1?} with {threads} threads",
		files.len(),
		codes.iter().map(String::len).sum::<usize>(),
		times.iter().min().unwrap(),
	);
	Ok(())
}

/// The name that Excel wrote in the file, or the one of the file.
fn module_name<'a>(path: &'a Path, code: &'a str) -> &'a str {
	let mut lines = code.lines();
	let name = lines.find_map(|line| line.strip_prefix("Attribute VB_Name = \""));
	match name.and_then(|name| name.split('"').next()) {
		Some(name) => name,
		None => path.file_stem().unwrap().to_str().unwrap_or_default(),
	}
}

/// A file does not say whether it is a class or a document. A document always has an object of its
/// own, and `New` cannot create another one.
fn module_kind(path: &Path, code: &str, all_code: &str) -> ModuleKind {
	let has_extension = |other| {
		path.extension()
			.is_some_and(|extension| extension.eq_ignore_ascii_case(other))
	};
	let creation = format!("new {}", module_name(path, code)).to_lowercase();
	if has_extension("bas") {
		ModuleKind::Standard
	} else if has_extension("frm") {
		ModuleKind::Form
	} else if code.contains("Attribute VB_PredeclaredId = True") && !all_code.contains(&creation) {
		ModuleKind::Document
	} else {
		ModuleKind::Class
	}
}

fn find_files(folder: &Path, files: &mut Vec<PathBuf>) -> io::Result<()> {
	for entry in fs::read_dir(folder)? {
		let path = entry?.path();
		if path.is_dir() {
			find_files(&path, files)?;
		} else if path.extension().is_some_and(|extension| {
			["bas", "cls", "frm"]
				.iter()
				.any(|vba| extension.eq_ignore_ascii_case(vba))
		}) {
			files.push(path);
		}
	}
	Ok(())
}
