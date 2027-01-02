# Updates the declaration files of vbapm and of the tests from the libraries that are installed on this
# computer. It needs Office, but does not start it: ./read-libraries.ps1
$office = (Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Office\ClickToRun').InstallPath
$shared = "$office\root\VFS\ProgramFilesCommonX64\Microsoft Shared"
$files = [ordered]@{
	VBA = "$shared\VBA\VBA7.1\VBE7.DLL"; Excel = "$office\root\Office16\EXCEL.EXE"; stdole = "$env:SystemRoot\System32\stdole2.tlb"
	Office = "$shared\OFFICE16\MSO.DLL"; MSForms = "$office\root\VFS\System\FM20.DLL"; Scripting = "$env:SystemRoot\System32\scrrun.dll"
	Word = "$office\root\Office16\MSWORD.OLB"; PowerPoint = "$office\root\Office16\MSPPT.OLB"; Access = "$office\root\Office16\MSACC.OLB"
	DAO = "$shared\OFFICE16\ACEDAO.DLL"
}
foreach ($name in $files.Keys) {
	# vbapm does not include this one
	$folder = if ($name -eq "Scripting") { "vba-check/tests/library" } else { "../src/vba/libraries" }
	$output = [IO.Path]::GetFullPath("$PSScriptRoot/$folder/$name.d.vba")
	& "$PSScriptRoot/../run-scripts/declare.ps1" -Output $output -File $files[$name]
	$output
}
