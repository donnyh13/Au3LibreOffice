#include <MsgBoxConstants.au3>

#include "..\LibreOfficeCalc.au3"

Example()

Func Example()
	Local $oDoc, $oSheet, $oForm, $oControl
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
	$oControl = _LOCalc_FormConInsert($oForm, $LOC_FORM_CON_TYPE_PUSH_BUTTON, 500, 300, 6000, 2000, "AutoIt_Form_Control")
	If @error Then _ERROR($oDoc, "Failed to insert a form control. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	; Create a Font Descriptor.
	$mFont = _LOCalc_FontDescCreate("Times New Roman", $LOC_CHAR_WEIGHT_BOLD, $LOC_CHAR_POSTURE_ITALIC, 16, $LO_COLOR_INDIGO, $LOC_CHAR_UNDERLINE_BOLD, $LO_COLOR_GREEN, $LOC_CHAR_STRIKEOUT_NONE, False, $LOC_CHAR_RELIEF_NONE)
	If @error Then _ERROR($oDoc, "Failed to create a Font Descriptor. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	; Modify the Control's General properties.
	_LOCalc_FormConPushButtonGeneral($oControl, "Renamed_AutoIt_Control", "Push Me", Null, True, True, True, True, 1, True, 150, True, False, $LOC_FORM_CON_CHKBX_STATE_NOT_SELECTED, $mFont, $LOC_ALIGN_HORI_CENTER, $LOC_ALIGN_VERT_MIDDLE, $LO_COLOR_GOLD, False, $LOC_FORM_CON_PUSH_CMD_OPEN, "https://www.autoitscript.com/site/autoit/", $LOC_FRAME_TARGET_TOP, True, Null, Null, "Some Additional Information", "This is Help Text", "www.HelpURL.fake")
	If @error Then _ERROR($oDoc, "Failed to modify the Control's properties. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	; Retrieve the current settings for the control. Return will be an Array in order of function parameters.
	$avControl = _LOCalc_FormConPushButtonGeneral($oControl)
	If @error Then _ERROR($oDoc, "Failed to retrieve Control's property values. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	MsgBox($MB_OK + $MB_TOPMOST, Default, "The Control's current settings are: " & @CRLF & _
			"The Control's name is: " & $avControl[0] & @CRLF & _
			"The control's label is: " & $avControl[1] & @CRLF & _
			"The Text Direction is: (See UDF Constants) " & $avControl[2] & @CRLF & _
			"Is the Control currently enabled? True/False: " & $avControl[3] & @CRLF & _
			"Is the Control currently visible? True/False: " & $avControl[4] & @CRLF & _
			"Is the Control currently Printable? True/False: " & $avControl[5] & @CRLF & _
			"Is the Control a Tab Stop position? True/False: " & $avControl[6] & @CRLF & _
			"If the Control is a Tab Stop position, what order position is it? " & $avControl[7] & @CRLF & _
			"If the button is clicked and held, does the action repeat? True/False: " & $avControl[8] & @CRLF & _
			"If the button is clicked and held, how long a delay in milliseconds is there before the action repeats? " & $avControl[9] & @CRLF & _
			"When the button is clicked, does it take focus? True/False: " & $avControl[10] & @CRLF & _
			"When the button is clicked, does it behave as a toggle? True/False: " & $avControl[11] & @CRLF & _
			"The default state of the button is (See UDF constants): " & $avControl[12] & @CRLF & _
			"This is the current Font settings. I'll just check if it is a Map. " & IsMap($avControl[13]) & @CRLF & _
			"The Horizontal Alignment is: (See UDF Constants) " & $avControl[14] & @CRLF & _
			"The Vertical Alignment is: (See UDF Constants) " & $avControl[15] & @CRLF & _
			"The background color is (as a RGB Color Integer): " & $avControl[16] & @CRLF & _
			"Are line breaks allowed? True/False: " & $avControl[17] & @CRLF & _
			"The action that occurs when this button is clicked is (See UDF Constants): " & $avControl[18] & @CRLF & _
			"The URL that will be opened, if applicable is: " & $avControl[19] & @CRLF & _
			"The Frame used when opening the URL is (See UDF Constants): " & $avControl[20] & @CRLF & _
			"Is this button considered the default button? True/False: " & $avControl[21] & @CRLF & _
			"The Graphic used (if any) will be here as an Graphic Object. I'll test if it is an Object: " & IsObj($avControl[22]) & @CRLF & _
			"The Scaling of the Graphic is (See UDF Constants): " & $avControl[23] & @CRLF & _
			"The Additional Information text is: " & $avControl[24] & @CRLF & _
			"The Help text is: " & $avControl[25] & @CRLF & _
			"The Help URL is: " & $avControl[26])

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
