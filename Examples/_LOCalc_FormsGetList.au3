#include <MsgBoxConstants.au3>

#include "..\LibreOfficeCalc.au3"

Example()

Func Example()
	Local $oDoc, $oSheet, $oForm
	Local $avForms, $avProps

	; Create a New, visible, Blank LibreOffice Document.
	$oDoc = _LOCalc_DocCreate(True, False)
	If @error Then _ERROR($oDoc, "Failed to Create a new Calc Document. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	; Retrieve the active Sheet.
	$oSheet = _LOCalc_SheetActive($oDoc)
	If @error Then _ERROR($oDoc, "Failed to retrieve the currently active Sheet Object. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	; Create a Form in the Sheet.
	$oForm = _LOCalc_FormAdd($oSheet, "AutoIt_Form1")
	If @error Then _ERROR($oDoc, "Failed to Create a form in the Sheet. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	; Create a Form in the Sheet.
	_LOCalc_FormAdd($oSheet, "AutoIt_Form2")
	If @error Then _ERROR($oDoc, "Failed to Create a form in the Sheet. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	; Create a sub-Form in the form.
	_LOCalc_FormAdd($oForm, "AutoIt_SubForm")
	If @error Then _ERROR($oDoc, "Failed to Create a form in the Form. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	; Retrieve an array of forms in the Sheet.
	$avForms = _LOCalc_FormsGetList($oSheet)
	If @error Then _ERROR($oDoc, "Failed to retrieve an array of forms in the Sheet. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	For $i = 0 To UBound($avForms) - 1
		; Retrieve the properties for the Form to obtain the name.
		$avProps = _LOCalc_FormPropertiesGeneral($avForms[$i])
		If @error Then _ERROR($oDoc, "Failed to retrieve form Properties. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

		MsgBox($MB_OK + $MB_TOPMOST, Default, "This form's name is: " & $avProps[0])
	Next

	; Retrieve an array of sub-forms in AutoIt_Form.
	$avForms = _LOCalc_FormsGetList($oForm)
	If @error Then _ERROR($oDoc, "Failed to retrieve an array of sub-forms in AutoIt_Form. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	For $i = 0 To UBound($avForms) - 1
		; Retrieve the properties for the Form to obtain the name.
		$avProps = _LOCalc_FormPropertiesGeneral($avForms[$i])
		If @error Then _ERROR($oDoc, "Failed to retrieve form Properties. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

		MsgBox($MB_OK + $MB_TOPMOST, Default, "This sub-form's name is: " & $avProps[0])
	Next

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
