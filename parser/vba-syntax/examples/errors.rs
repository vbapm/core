//! Lists the mistakes in the VBA files of a folder:
//! `cargo run --release --example errors <folder>`

use std::path::{Path, PathBuf};
use std::{fs, io};

fn main() -> io::Result<()> {
	let folder = std::env::args().nth(1).expect("the folder is missing");
	let mut files = Vec::new();
	find_files(Path::new(&folder), &mut files)?;
	let (mut wrong_files, mut errors) = (0, 0);
	for path in &files {
		let code = String::from_utf8_lossy(&fs::read(path)?).into_owned();
		let Ok(tree) = vba_syntax::parse(&code) else {
			continue;
		};
		wrong_files += usize::from(!tree.errors().is_empty());
		errors += tree.errors().len();
		for error in tree.errors() {
			let before = &code[..error.start as usize];
			let line = before.matches('\n').count() + 1;
			let text = code.lines().nth(line - 1).unwrap_or_default().trim();
			println!("{}:{line}: {}\n    {text}", path.display(), error.kind);
		}
	}
	println!("{} files, {wrong_files} with {errors} errors", files.len());
	Ok(())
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
