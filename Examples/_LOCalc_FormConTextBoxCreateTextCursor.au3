#include <MsgBoxConstants.au3>

#include "..\LibreOfficeCalc.au3"

Example()

Func Example()
	Local $oDoc, $oSheet, $oForm, $oControl, $oCursor
	Local $mFont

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
	$oControl = _LOCalc_FormConInsert($oForm, $LOC_FORM_CON_TYPE_TEXT_BOX, 500, 300, 6000, 2000, "AutoIt_Form_Control")
	If @error Then _ERROR($oDoc, "Failed to insert a form control. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	; Create a Font Descriptor.
	$mFont = _LOCalc_FontDescCreate("Times New Roman", $LOC_CHAR_WEIGHT_BOLD, $LOC_CHAR_POSTURE_ITALIC, 16, $LO_COLOR_INDIGO, $LOC_CHAR_UNDERLINE_BOLD, $LO_COLOR_GREEN, $LOC_CHAR_STRIKEOUT_NONE, False, $LOC_CHAR_RELIEF_NONE)
	If @error Then _ERROR($oDoc, "Failed to create a Font Descriptor. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	; Modify the Control's General properties.
	_LOCalc_FormConTextBoxGeneral($oControl, "Renamed_AutoIt_Control", Null, Null, 175, True, True, False, True, True, 1, "Please Enter Some Text", $mFont, $LOC_ALIGN_HORI_LEFT, $LOC_ALIGN_VERT_MIDDLE, $LO_COLOR_TEAL, $LOC_FORM_CON_BORDER_FLAT, $LO_COLOR_GOLD, $LOC_FORM_CON_TXT_TYPE_MULTI_LINE_FORMATTED, False, $LOC_FORM_CON_SCROLL_BOTH, Null, True)
	If @error Then _ERROR($oDoc, "Failed to modify the Control's properties. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	MsgBox($MB_OK + $MB_TOPMOST, Default, "Press ok to insert some text in the Text Box.")

	; Create a Text Cursor in the Text Box.
	$oCursor = _LOCalc_FormConTextBoxCreateTextCursor($oControl)
	If @error Then _ERROR($oDoc, "Failed to create a Text Cursor. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	; Move the Text Cursor to the end of the text, selecting it.
	_LOCalc_TextCursorMove($oCursor, $LOC_TEXTCUR_GOTO_END, 1, True)
	If @error Then _ERROR($oDoc, "Failed to move Text Cursor. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	; Insert the some text, overwriting the selected text.
	_LOCalc_TextCursorInsertString($oCursor, "Some text, inserted using AutoIt!", True)
	If @error Then _ERROR($oDoc, "Failed to insert text at the Text Cursor. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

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
