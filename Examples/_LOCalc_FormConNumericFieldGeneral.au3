#include <MsgBoxConstants.au3>

#include "..\LibreOfficeCalc.au3"

Example()

Func Example()
	Local $oDoc, $oSheet, $oForm, $oControl, $oLabel
	Local $mFont
	Local $avControl

	; Create a New, visible, Blank LibreOffice Document.
	$oDoc = _LOCalc_DocCreate(True, False)
	If @error Then _ERROR($oDoc, "Failed to Create a new Calc Document. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	; Retrieve the active Sheet.
	$oSheet = _LOCalc_SheetActive($oDoc)
	If @error Then _ERROR($oDoc, "Failed to retrieve the currently active Sheet Object. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	; Create a Form in the Sheet.
	$oForm = _LOCalc_FormAdd($oSheet, "AutoIt_Form")
	If @error Then _ERROR($oDoc, "Failed to Create a form in the Sheet. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	; Create a Form Control
	$oControl = _LOCalc_FormConInsert($oForm, $LOC_FORM_CON_TYPE_NUMERIC_FIELD, 500, 300, 6000, 2000, "AutoIt_Form_Control")
	If @error Then _ERROR($oDoc, "Failed to insert a form control. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	; Create a Label Form Control
	$oLabel = _LOCalc_FormConInsert($oForm, $LOC_FORM_CON_TYPE_LABEL, 3500, 2300, 3000, 1000, "AutoIt_Form_Label_Control")
	If @error Then _ERROR($oDoc, "Failed to insert a form control. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	; Create a Font Descriptor.
	$mFont = _LOCalc_FontDescCreate("Times New Roman", $LOC_CHAR_WEIGHT_BOLD, $LOC_CHAR_POSTURE_ITALIC, 16, $LO_COLOR_INDIGO, $LOC_CHAR_UNDERLINE_BOLD, $LO_COLOR_GREEN, $LOC_CHAR_STRIKEOUT_NONE, False, $LOC_CHAR_RELIEF_NONE)
	If @error Then _ERROR($oDoc, "Failed to create a Font Descriptor. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	; Modify the Control's General properties.
	_LOCalc_FormConNumericFieldGeneral($oControl, "Renamed_AutoIt_Control", $oLabel, Null, False, True, True, False, True, $LOC_FORM_CON_MOUSE_SCROLL_ALWAYS, True, 1, 1.25, 50.00, 2, 18.44, 2, False, True, True, 50, $mFont, $LOC_ALIGN_HORI_CENTER, $LOC_ALIGN_VERT_BOTTOM, $LO_COLOR_GOLD, $LOC_FORM_CON_BORDER_3D, $LO_COLOR_BLACK, False, "Some Additional Information", "This is Help Text", "www.HelpURL.fake")
	If @error Then _ERROR($oDoc, "Failed to modify the Control's properties. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	; Retrieve the current settings for the control. Return will be an Array in order of function parameters.
	$avControl = _LOCalc_FormConNumericFieldGeneral($oControl)
	If @error Then _ERROR($oDoc, "Failed to retrieve Control's property values. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	MsgBox($MB_OK + $MB_TOPMOST, Default, "The Control's current settings are: " & @CRLF & _
			"The Control's name is: " & $avControl[0] & @CRLF & _
			"If there is a Label Control set for this control, this will be its Object. I'll just check IsObj: " & IsObj($avControl[1]) & @CRLF & _
			"The Text Direction is: (See UDF Constants) " & $avControl[2] & @CRLF & _
			"Is formatting strict? True/False: " & $avControl[3] & @CRLF & _
			"Is the Control currently enabled? True/False: " & $avControl[4] & @CRLF & _
			"Is the Control currently visible? True/False: " & $avControl[5] & @CRLF & _
			"Is the Control currently Read-Only? True/False: " & $avControl[6] & @CRLF & _
			"Is the Control currently Printable? True/False: " & $avControl[7] & @CRLF & _
			"What happens when the mouse scroll wheel is used over the control (See UDF Constants): " & $avControl[8] & @CRLF & _
			"Is the Control a Tab Stop position? True/False: " & $avControl[9] & @CRLF & _
			"If the Control is a Tab Stop position, what order position is it? " & $avControl[10] & @CRLF & _
			"The minimum value allowed to be entered is: " & $avControl[11] & @CRLF & _
			"The maximum value allowed to be entered is: " & $avControl[12] & @CRLF & _
			"The increment to increase the value is: " & $avControl[13] & @CRLF & _
			"The default value is: " & $avControl[14] & @CRLF & _
			"How many decimal places are there?: " & $avControl[15] & @CRLF & _
			"Is a Thousands separator used? True/False: " & $avControl[16] & @CRLF & _
			"Does the field have a Spin button? True/False: " & $avControl[17] & @CRLF & _
			"If the spin button is clicked and held, does the action repeat? True/False: " & $avControl[18] & @CRLF & _
			"What is the delay, in Milliseconds, that the action repeats?: " & $avControl[19] & @CRLF & _
			"This is the current Font settings. I'll just check if it is a Map. " & IsMap($avControl[20]) & @CRLF & _
			"The Horizontal Alignment is: (See UDF Constants) " & $avControl[21] & @CRLF & _
			"The Vertical Alignment is: (See UDF Constants) " & $avControl[22] & @CRLF & _
			"The background color is (as a RGB Color Integer): " & $avControl[23] & @CRLF & _
			"The Border Style is (See UDF Constants): " & $avControl[24] & @CRLF & _
			"The Border color is (as a RGB Color Integer): " & $avControl[25] & @CRLF & _
			"Are selections hidden when the control loses focus? True/False: " & $avControl[26] & @CRLF & _
			"The Additional Information text is: " & $avControl[27] & @CRLF & _
			"The Help text is: " & $avControl[28] & @CRLF & _
			"The Help URL is: " & $avControl[29])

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
