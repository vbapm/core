//! The declaration files of vbapm, and the one that is only for the tests.

use std::sync::LazyLock;

use vba_check::Library;

static FILES: LazyLock<Vec<Library>> = LazyLock::new(|| {
	[
		include_str!("../../../../src/vba/libraries/VBA.d.vba"),
		include_str!("../../../../src/vba/libraries/Excel.d.vba"),
		include_str!("../../../../src/vba/libraries/stdole.d.vba"),
		include_str!("../../../../src/vba/libraries/Office.d.vba"),
		include_str!("../../../../src/vba/libraries/MSForms.d.vba"),
		include_str!("../library/Scripting.d.vba"),
	]
	.map(|code| Library::new(code).expect("a declaration file has a mistake"))
	.into()
});

/// The libraries with these names. There is nothing for the ones without a file.
pub fn libraries(names: &[&str]) -> Vec<Option<&'static Library<'static>>> {
	names
		.iter()
		.map(|&name| FILES.iter().find(|library| library.name() == name))
		.collect()
}
