#include <File.au3>
#include <MsgBoxConstants.au3>

#include "..\LibreOfficeWriter.au3"
#include "..\LibreOfficeBasic.au3"

Example()

Func Example()
	Local $oDoc, $oLibContainer
	Local $bModified
	Local $sFilePathName, $sPath

	; Create a New, visible, Blank LibreOffice Document.
	$oDoc = _LOWriter_DocCreate(True, False)
	If @error Then _ERROR($oDoc, $sPath, "Failed to Create a new Writer Document. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	$sFilePathName = _TempFile(@DesktopDir & "\", "TestExportDoc_", ".odt")

	; save The New Blank Doc To Desktop Directory using a unique temporary name.
	$sPath = _LOWriter_DocSaveAs($oDoc, $sFilePathName)
	If @error Then _ERROR($oDoc, $sPath, "Failed to Save the Writer Document. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	$oLibContainer = _LOBasic_MacroLibContainerGetObj($oDoc)
	If @error Then _ERROR($oDoc, $sPath, "Failed to retrieve Library Container Object. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	_LOBasic_MacroLibraryCreate($oLibContainer, "Test")
	If @error Then _ERROR($oDoc, $sPath, "Failed to create a Library. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	$bModified = _LOBasic_MacroLibrariesAreModified($oLibContainer)
	If @error Then _ERROR($oDoc, $sPath, "Failed to retrieve modified status. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	MsgBox($MB_OK + $MB_TOPMOST, Default, "Do the Document Libraries have unsaved changed? True/False: " & $bModified)

	_LOBasic_MacroLibrariesSave($oLibContainer)
	If @error Then _ERROR($oDoc, $sPath, "Failed to save modified libraries. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	$bModified = _LOBasic_MacroLibrariesAreModified($oLibContainer)
	If @error Then _ERROR($oDoc, $sPath, "Failed to retrieve modified status. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	MsgBox($MB_OK + $MB_TOPMOST, Default, "Now does the Document Libraries have unsaved changed? True/False: " & $bModified)

	MsgBox($MB_OK + $MB_TOPMOST, Default, "Press ok to close the document.")

	; Close the document, don't save changes.
	_LOWriter_DocClose($oDoc, False)
	If @error Then _ERROR($oDoc, $sPath, "Failed to close opened L.O. Document. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	; Delete the file.
	FileDelete($sPath)

	; Close the background LibreOffice instance if all Documents are closed.
	_LO_Terminate()
	If @error Then Return _ERROR($oDoc, $sPath, "Failed to Terminate LibreOffice. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)
EndFunc

Func _ERROR($oDoc, $sFilePath, $sErrorText)
	MsgBox($MB_OK + $MB_ICONERROR + $MB_TOPMOST, "Error", $sErrorText)
	If IsObj($oDoc) Then _LOWriter_DocClose($oDoc, False)
	If FileExists($sFilePath) Then FileDelete($sFilePath)
	Exit
EndFunc
