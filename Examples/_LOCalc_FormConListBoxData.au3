#include <MsgBoxConstants.au3>

#include "..\LibreOfficeCalc.au3"

Example()

Func Example()
	Local $oDoc, $oSheet, $oCell, $oCellRange, $oForm, $oControl
	Local $avControl, $avRowData[1]
	Local $aavData[3]
	Local $asValues[3] = ["Test1", "Test2", "Test3"]
	Local $asTables[1] = ["Table_Name"]

	; Create a New, visible, Blank LibreOffice Document.
	$oDoc = _LOCalc_DocCreate(True, False)
	If @error Then _ERROR($oDoc, "Failed to Create a new Calc Document. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	; Retrieve the active Sheet.
	$oSheet = _LOCalc_SheetActive($oDoc)
	If @error Then _ERROR($oDoc, "Failed to retrieve the currently active Sheet Object. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	; Retrieve Cell B2
	$oCell = _LOCalc_RangeGetCellByName($oSheet, "B2")
	If @error Then _ERROR($oDoc, "Failed to retrieve Cell Object. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	; Retrieve Cell range A1 to A3
	$oCellRange = _LOCalc_RangeGetCellByName($oSheet, "A1", "A3")
	If @error Then _ERROR($oDoc, "Failed to retrieve Cell Range Object. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	; Fill my arrays with the desired Number Values I want in Column A.
	$avRowData[0] = 1 ; A1
	$aavData[0] = $avRowData

	$avRowData[0] = 5
	$aavData[1] = $avRowData

	$avRowData[0] = 8
	$aavData[2] = $avRowData

	; Fill the range with Data
	_LOCalc_RangeData($oCellRange, $aavData)
	If @error Then _ERROR($oDoc, "Failed to fill Cell Range. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	; Create a Form in the Sheet.
	$oForm = _LOCalc_FormAdd($oSheet, "AutoIt_Form")
	If @error Then _ERROR($oDoc, "Failed to Create a form in the Sheet. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	; Create a Form Control
	$oControl = _LOCalc_FormConInsert($oForm, $LOC_FORM_CON_TYPE_LIST_BOX, 5500, 300, 6000, 2000, "AutoIt_Form_Control")
	If @error Then _ERROR($oDoc, "Failed to insert a form control. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	; Modify the Control's Data properties.
	_LOCalc_FormConListBoxData($oControl, $oCell, True, $oCellRange, "Datafield1", False, $LOC_FORM_CON_SOURCE_TYPE_VALUE_LIST, $asValues)
	If @error Then _ERROR($oDoc, "Failed to modify the Control's properties. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	; Retrieve the current settings for the control. Return will be an Array in order of function parameters.
	$avControl = _LOCalc_FormConListBoxData($oControl)
	If @error Then _ERROR($oDoc, "Failed to retrieve Control's property values. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	MsgBox($MB_OK + $MB_TOPMOST, Default, "The Control's current settings are: " & @CRLF & _
			"The Linked cell object is here (IsObj result): " & IsObj($avControl[0]) & @CRLF & _
			"Is the Linked Cell value the position of the selected item? True/False: " & $avControl[1] & @CRLF & _
			"The Source cell Range object is here (IsObj result): " & IsObj($avControl[2]) & @CRLF & _
			"The Database datafield or content source name is: " & $avControl[3] & @CRLF & _
			"Is user input required? True/False: " & $avControl[4] & @CRLF & _
			"What type of content is the List box filled with? (See UDF Constants): " & $avControl[5] & @CRLF & _
			"This is an array of entries. I'll just see the size of the array: " & UBound($avControl[6]) & @CRLF & _
			"The bound field value is: " & $avControl[7] & @CRLF & @CRLF & _
			"Press ok to set values for a Table now.")

	; Modify the Control's Data properties.
	_LOCalc_FormConListBoxData($oControl, Default, Null, Default, "Datafield1", False, $LOC_FORM_CON_SOURCE_TYPE_TABLE, $asTables, 4)
	If @error Then _ERROR($oDoc, "Failed to modify the Control's properties. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	; Retrieve the current settings for the control. Return will be an Array in order of function parameters.
	$avControl = _LOCalc_FormConListBoxData($oControl)
	If @error Then _ERROR($oDoc, "Failed to retrieve Control's property values. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	MsgBox($MB_OK + $MB_TOPMOST, Default, "The Control's current settings are: " & @CRLF & _
			"The Linked cell object is here (IsObj result): " & IsObj($avControl[0]) & @CRLF & _
			"Is the Linked Cell value the position of the selected item? True/False: " & $avControl[1] & @CRLF & _
			"The Source cell Range object is here (IsObj result): " & IsObj($avControl[2]) & @CRLF & _
			"The Database datafield or content source name is: " & $avControl[3] & @CRLF & _
			"Is user input required? True/False: " & $avControl[4] & @CRLF & _
			"What type of content is the List box filled with? (See UDF Constants): " & $avControl[5] & @CRLF & _
			"This is an array of entries. I'll just see the size of the array: " & UBound($avControl[6]) & @CRLF & _
			"The bound field value is: " & $avControl[7])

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
