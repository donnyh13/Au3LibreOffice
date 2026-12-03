#include <MsgBoxConstants.au3>

#include "..\LibreOfficeCalc.au3"

Example()

Func Example()
	Local $oDoc, $oSheet, $oForm
	Local $avProps

	; Create a New, visible, Blank LibreOffice Document.
	$oDoc = _LOCalc_DocCreate(True, False)
	If @error Then _ERROR($oDoc, "Failed to Create a new Calc Document. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	; Retrieve the active Sheet.
	$oSheet = _LOCalc_SheetActive($oDoc)
	If @error Then _ERROR($oDoc, "Failed to retrieve the currently active Sheet Object. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	; Create a Form in the Sheet.
	$oForm = _LOCalc_FormAdd($oSheet, "AutoIt_Form")
	If @error Then _ERROR($oDoc, "Failed to Create a form in the Sheet. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	; Modify the Form's General properties.
	_LOCalc_FormPropertiesGeneral($oForm, "New_Form", Null, Null, $LOC_FORM_SUBMIT_ENCODING_TEXT, $LOC_FORM_SUBMIT_METHOD_POST)
	If @error Then _ERROR($oDoc, "Failed to set form general properties. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	; Retrieve the current settings for the Form. Return will be an Array in order of function parameters.
	$avProps = _LOCalc_FormPropertiesGeneral($oForm)
	If @error Then _ERROR($oDoc, "Failed to retrieve Form's property values. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	MsgBox($MB_OK + $MB_TOPMOST, Default, "The Form's current settings are: " & @CRLF & _
			"The Form's name is: " & $avProps[0] & @CRLF & _
			"The URL or Path to open is (if any): " & $avProps[1] & @CRLF & _
			"The Frame to use to open the URL is (See UDF Constants): " & $avProps[2] & @CRLF & _
			"The Form encoding type is (See UDF Constants): " & $avProps[3] & @CRLF & _
			"The Form submit method is (See UDF Constants): " & $avProps[4])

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
