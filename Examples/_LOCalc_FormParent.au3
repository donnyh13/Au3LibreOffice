#include <MsgBoxConstants.au3>

#include "..\LibreOfficeCalc.au3"

Example()

Func Example()
	Local $oDoc, $oSheet, $oForm1, $oForm2, $oSubForm, $oParent
	Local $avProps[0]
	Local $iCount

	; Create a New, visible, Blank LibreOffice Document.
	$oDoc = _LOCalc_DocCreate(True, False)
	If @error Then _ERROR($oDoc, "Failed to Create a new Calc Document. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	; Retrieve the active Sheet.
	$oSheet = _LOCalc_SheetActive($oDoc)
	If @error Then _ERROR($oDoc, "Failed to retrieve the currently active Sheet Object. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	; Create a Form in the Sheet.
	$oForm1 = _LOCalc_FormAdd($oSheet, "AutoIt_Form1")
	If @error Then _ERROR($oDoc, "Failed to Create a form in the Sheet. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	; Create a Form in the Sheet.
	$oForm2 = _LOCalc_FormAdd($oSheet, "AutoIt_Form2")
	If @error Then _ERROR($oDoc, "Failed to Create a form in the Sheet. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	; Create a sub-Form in the form.
	_LOCalc_FormAdd($oForm2, "AutoIt_SubForm")
	If @error Then _ERROR($oDoc, "Failed to Create a form in the Form. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	; Create another sub-Form in the form.
	$oSubForm = _LOCalc_FormAdd($oForm2, "AutoIt_SubForm2")
	If @error Then _ERROR($oDoc, "Failed to Create a form in the Form. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	; Retrieve a count of forms in the Sheet.
	$iCount = _LOCalc_FormsGetCount($oSheet)
	If @error Then _ERROR($oDoc, "Failed to retrieve a count of forms in the Sheet. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	MsgBox($MB_OK + $MB_TOPMOST, Default, "There is currently " & $iCount & " forms in the Sheet. Press ok to move one sub-form to be a main form.")

	; Move one form to be a top-level form.
	_LOCalc_FormParent($oSubForm, $oSheet)
	If @error Then _ERROR($oDoc, "Failed to move form. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	; Retrieve a count of forms in the Sheet.
	$iCount = _LOCalc_FormsGetCount($oSheet)
	If @error Then _ERROR($oDoc, "Failed to retrieve a count of forms in the Sheet. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	MsgBox($MB_OK + $MB_TOPMOST, Default, "There are now " & $iCount & " forms in the Sheet.")

	; Retrieve a count of sub-forms in Form 1.
	$iCount = _LOCalc_FormsGetCount($oForm1)
	If @error Then _ERROR($oDoc, "Failed to retrieve a count of sub-forms in the form. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	MsgBox($MB_OK + $MB_TOPMOST, Default, "There is currently " & $iCount & " sub-forms in the AutoIt_Form. Press ok to move one top-level-form to be a sub-form of AutoIt_Form.")

	; Move one form from being a top-level form to be a sub-form.
	_LOCalc_FormParent($oForm2, $oForm1)
	If @error Then _ERROR($oDoc, "Failed to move form. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	; Retrieve a count of forms in Form 1.
	$iCount = _LOCalc_FormsGetCount($oForm1)
	If @error Then _ERROR($oDoc, "Failed to retrieve a count of sub-forms in the Form. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	MsgBox($MB_OK + $MB_TOPMOST, Default, "There is now " & $iCount & " sub-form in the AutoIt_Form.")

	; Retrieve the parent of AutoIt_Form2
	$oParent = _LOCalc_FormParent($oForm2)
	If @error Then _ERROR($oDoc, "Failed to retrieve Parent Object of Form. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	; I know the parent is a Form, otherwise I would check @extended to see if the parent is a Sheet or a Form.
	; Retrieve the properties for the parent form.
	$avProps = _LOCalc_FormPropertiesGeneral($oParent)
	If @error Then _ERROR($oDoc, "Failed to retrieve Parent Object Form properties. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	MsgBox($MB_OK + $MB_TOPMOST, Default, "The Parent Form's name of the sub-form ""AutoIt_Form2"" is: " & $avProps[0])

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
