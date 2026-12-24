#include <MsgBoxConstants.au3>

#include "..\LibreOfficeCalc.au3"

Example()

Func Example()
	Local $oDoc, $oSheet, $oForm, $oControl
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
	$oControl = _LOCalc_FormConInsert($oForm, $LOC_FORM_CON_TYPE_SCROLLBAR, 500, 300, 6000, 10000, "AutoIt_Form_Control")
	If @error Then _ERROR($oDoc, "Failed to insert a form control. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	; Modify the Control's General properties.
	_LOCalc_FormConScrollbarGeneral($oControl, "Renamed_AutoIt_Control", Null, True, True, True, True, 1, 5, 75, 20, 1, 7, 50, 35, $LOC_FORM_CON_SPINSCROLL_ORIENT_VERT, $LO_COLOR_GOLD, $LO_COLOR_WHITE, $LOC_FORM_CON_BORDER_3D, $LO_COLOR_BLACK, "Some Additional Information", "This is Help Text", "www.HelpURL.fake")
	If @error Then _ERROR($oDoc, "Failed to modify the Control's properties. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	; Retrieve the current settings for the control. Return will be an Array in order of function parameters.
	$avControl = _LOCalc_FormConScrollbarGeneral($oControl)
	If @error Then _ERROR($oDoc, "Failed to retrieve Control's property values. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	MsgBox($MB_OK + $MB_TOPMOST, Default, "The Control's current settings are: " & @CRLF & _
			"The Control's name is: " & $avControl[0] & @CRLF & _
			"The Text Direction is: (See UDF Constants) " & $avControl[1] & @CRLF & _
			"Is the Control currently enabled? True/False: " & $avControl[2] & @CRLF & _
			"Is the Control currently visible? True/False: " & $avControl[3] & @CRLF & _
			"Is the Control currently Printable? True/False: " & $avControl[4] & @CRLF & _
			"Is the Control a Tab Stop position? True/False: " & $avControl[5] & @CRLF & _
			"If the Control is a Tab Stop position, what order position is it? " & $avControl[6] & @CRLF & _
			"The minimum value allowed is: " & $avControl[7] & @CRLF & _
			"The maximum value allowed is: " & $avControl[8] & @CRLF & _
			"The default value is: " & $avControl[9] & @CRLF & _
			"The increment to increase the value when clicking the arrow is: " & $avControl[10] & @CRLF & _
			"The increment to increase the value when clicking beside the scrollbar is: " & $avControl[11] & @CRLF & _
			"What is the delay, in Milliseconds, that the action repeats?: " & $avControl[12] & @CRLF & _
			"The visible size is: " & $avControl[13] & @CRLF & _
			"The Orientation of the scrollbar is: (See UDF Constants) " & $avControl[14] & @CRLF & _
			"The background color is (as a RGB Color Integer): " & $avControl[15] & @CRLF & _
			"The symbol color is (as a RGB Color Integer): " & $avControl[16] & @CRLF & _
			"The Border Style is (See UDF Constants): " & $avControl[17] & @CRLF & _
			"The Border color is (as a RGB Color Integer): " & $avControl[18] & @CRLF & _
			"The Additional Information text is: " & $avControl[19] & @CRLF & _
			"The Help text is: " & $avControl[20] & @CRLF & _
			"The Help URL is: " & $avControl[21])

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
