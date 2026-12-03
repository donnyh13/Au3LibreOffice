#include <MsgBoxConstants.au3>

#include "..\LibreOfficeCalc.au3"

Example()

Func Example()
	Local $oDoc, $oSheet, $oForm, $oLabel
	Local $mFont
	Local $avControl[0], $avFont[0]

	; Create a New, visible, Blank LibreOffice Document.
	$oDoc = _LOCalc_DocCreate(True, False)
	If @error Then _ERROR($oDoc, "Failed to Create a new Calc Document. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	; Create a Form
	; Retrieve the active Sheet.
	$oSheet = _LOCalc_SheetActive($oDoc)
	If @error Then _ERROR($oDoc, "Failed to retrieve the currently active Sheet Object. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	; Create a Form in the Sheet.
	$oForm = _LOCalc_FormAdd($oSheet, "AutoIt_Form")
	If @error Then _ERROR($oDoc, "Failed to Create a form in the Sheet. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	; Create a Label Form Control
	$oLabel = _LOCalc_FormConInsert($oForm, $LOC_FORM_CON_TYPE_LABEL, 3500, 2300, 10000, 2000, "AutoIt_Form_Label_Control")
	If @error Then _ERROR($oDoc, "Failed to insert a form control. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	; Create a Font Descriptor.
	$mFont = _LOCalc_FontDescCreate("Times New Roman", $LOC_CHAR_WEIGHT_BOLD, $LOC_CHAR_POSTURE_ITALIC, 18, $LO_COLOR_BRICK, $LOC_CHAR_UNDERLINE_BOLD, $LO_COLOR_GREEN, $LOC_CHAR_STRIKEOUT_NONE, True, $LOC_CHAR_RELIEF_NONE)
	If @error Then _ERROR($oDoc, "Failed to create a Font Descriptor. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	; Modify the Control's General properties.
	_LOCalc_FormConLabelGeneral($oLabel, Null, "A Label control inserted by AutoIt!", Null, Null, Null, Null, $mFont)
	If @error Then _ERROR($oDoc, "Failed to modify a Control's properties. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	; Retrieve the properties of the control to modify the font.
	$avControl = _LOCalc_FormConLabelGeneral($oLabel)
	If @error Then _ERROR($oDoc, "Failed to retrieve the Control's properties. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	; Retrieve the Font's current settings. Return will be an Array in order of function parameters.
	$avFont = _LOCalc_FontDescEdit($avControl[6])
	If @error Then _ERROR($oDoc, "Failed to retrieve the Font Descriptor's current values. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	MsgBox($MB_OK + $MB_TOPMOST, Default, "The Font Descriptor's current settings are: " & @CRLF & _
			"The Name of the font used is: " & $avFont[0] & @CRLF & _
			"The Font weight is (See UDF Constants): " & $avFont[1] & @CRLF & _
			"The Font Italic setting is (See UDF Constants): " & $avFont[2] & @CRLF & _
			"The Font size is: " & $avFont[3] & @CRLF & _
			"The Font color is (as a RGB Color Integer): " & $avFont[4] & @CRLF & _
			"The Font underline style is (See UDF Constants): " & $avFont[5] & @CRLF & _
			"The Font Underline color is  (as a RGB Color Integer): " & $avFont[6] & @CRLF & _
			"The Strikeout line style is (See UDF Constants): " & $avFont[7] & @CRLF & _
			"Are individual words underlined? True/False: " & $avFont[8] & @CRLF & _
			"The Relief style is: (See UDF Constants) " & $avFont[9] & @CRLF & @CRLF & _
			"Press ok to modify the Font for this Label control.")

	; Modify the Font Descriptor.
	_LOCalc_FontDescEdit($avControl[6], "Arial", $LOC_CHAR_WEIGHT_NORMAL, $LOC_CHAR_POSTURE_NONE, 16, $LO_COLOR_LIME, $LOC_CHAR_UNDERLINE_DBL_WAVE, $LO_COLOR_PURPLE, Null, False, $LOC_CHAR_RELIEF_ENGRAVED)
	If @error Then _ERROR($oDoc, "Failed to modify the Font Descriptor. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	; Apply the new Font descriptor to the Label.
	_LOCalc_FormConLabelGeneral($oLabel, Null, Null, Null, Null, Null, Null, $avControl[6])
	If @error Then _ERROR($oDoc, "Failed to modify the Label control. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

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
