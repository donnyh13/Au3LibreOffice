#include <MsgBoxConstants.au3>

#include "..\LibreOfficeCalc.au3"

Example()

Func Example()
	Local $oDoc

	; Create a New, visible, Blank LibreOffice Document.
	$oDoc = _LOCalc_DocCreate(True, False)
	If @error Then _ERROR($oDoc, "Failed to Create a new Calc Document. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	; Perform the requested Execute command.
	_LOCalc_DocExecuteDispatch($oDoc, "uno:FullScreen")
	If @error Then _ERROR($oDoc, "Failed to execute a dispatch command. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	; Perform the requested Execute command.
	_LOCalc_DocExecuteDispatch($oDoc, "uno:InsertCurrentDate")
	If @error Then _ERROR($oDoc, "Failed to execute a dispatch command. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	; Perform the requested Execute command.
	_LOCalc_DocExecuteDispatch($oDoc, "uno:JumpToNextCell")
	If @error Then _ERROR($oDoc, "Failed to execute a dispatch command. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	; Perform the requested Execute command.
	_LOCalc_DocExecuteDispatch($oDoc, "uno:InsertCurrentTime")
	If @error Then _ERROR($oDoc, "Failed to execute a dispatch command. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	; Perform the requested Execute command.
	_LOCalc_DocExecuteDispatch($oDoc, "uno:JumpToNextUnprotected")
	If @error Then _ERROR($oDoc, "Failed to execute a dispatch command. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	; Perform the requested Execute command.
	_LOCalc_DocExecuteDispatch($oDoc, "uno:FreezePanes")
	If @error Then _ERROR($oDoc, "Failed to execute a dispatch command. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	; Perform the requested Execute command.
	_LOCalc_DocExecuteDispatch($oDoc, "uno:FullScreen")
	If @error Then _ERROR($oDoc, "Failed to execute a dispatch command. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	MsgBox($MB_OK + $MB_TOPMOST, Default, "Press ok to close the document.")

	; Close the document.
	_LOCalc_DocClose($oDoc, False)
	If @error Then _ERROR($oDoc, "Failed to close opened L.O. Document. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	; Close the background LibreOffice instance if all Documents are closed.
	_LO_Terminate()
	If @error Then Return _ERROR($oDoc, "Failed to Terminate LibreOffice. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)
EndFunc

Func _ERROR($oDoc, $sErrorText)
	MsgBox($MB_OK + $MB_ICONERROR + $MB_TOPMOST, "Error", $sErrorText)
	If IsObj($oDoc) Then _LOCalc_DocClose($oDoc, False)
	Exit
EndFunc
