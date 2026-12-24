#include <MsgBoxConstants.au3>

#include "..\LibreOfficeCalc.au3"

Example()

Func Example()
	Local $oDoc, $oSheet, $oCell, $oForm, $oControl
	Local $avPos

	; Create a New, visible, Blank LibreOffice Document.
	$oDoc = _LOCalc_DocCreate(True, False)
	If @error Then _ERROR($oDoc, "Failed to Create a new Calc Document. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	; Retrieve the active Sheet.
	$oSheet = _LOCalc_SheetActive($oDoc)
	If @error Then _ERROR($oDoc, "Failed to retrieve the currently active Sheet Object. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	; Retrieve Cell B2
	$oCell = _LOCalc_RangeGetCellByName($oSheet, "B2")
	If @error Then _ERROR($oDoc, "Failed to retrieve Cell Object. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	; Create a Form in the Sheet.
	$oForm = _LOCalc_FormAdd($oSheet, "AutoIt_Form")
	If @error Then _ERROR($oDoc, "Failed to Create a form in the Sheet. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	; Create a Form Control
	$oControl = _LOCalc_FormConInsert($oForm, $LOC_FORM_CON_TYPE_LIST_BOX, 500, 300, 6000, 2000, "AutoIt_Form_Control")
	If @error Then _ERROR($oDoc, "Failed to insert a form control. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	; Retrieve the current Position settings. Return will be an array of Strings.
	$avPos = _LOCalc_FormConPosition($oControl)
	If @error Then _ERROR($oDoc, "Failed to retrieve Control's current position settings. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	MsgBox($MB_OK + $MB_TOPMOST, Default, "The Control's current position settings are: " & @CRLF & _
			"The Control's X position is: " & $avPos[0] & @CRLF & _
			"The Control's Y Position is: " & $avPos[1] & @CRLF & _
			"The Control's anchor is to the following Cell or Cell Range: " & _LOCalc_RangeGetAddressAsName($avPos[2]) & @CRLF & _
			"Is the Control's size adjusted with the Cell size? True/False: " & $avPos[3] & @CRLF & _
			"Is the Control's Position protected against user changes? True/False: " & $avPos[4])

	; Modify the Control's position settings.
	_LOCalc_FormConPosition($oControl, 2500, 3000, $oCell, True, True)
	If @error Then _ERROR($oDoc, "Failed to set Control's position settings. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	; Retrieve the current Position settings. Return will be an array of Strings.
	$avPos = _LOCalc_FormConPosition($oControl)
	If @error Then _ERROR($oDoc, "Failed to retrieve Control's current position settings. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	MsgBox($MB_OK + $MB_TOPMOST, Default, "The Control's current position settings are: " & @CRLF & _
			"The Control's X position is: " & $avPos[0] & @CRLF & _
			"The Control's Y Position is: " & $avPos[1] & @CRLF & _
			"The Control's anchor is to the following Cell or Cell Range: " & _LOCalc_RangeGetAddressAsName($avPos[2]) & @CRLF & _
			"Is the Control's size adjusted with the Cell size? True/False: " & $avPos[3] & @CRLF & _
			"Is the Control's Position protected against user changes? True/False: " & $avPos[4])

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
