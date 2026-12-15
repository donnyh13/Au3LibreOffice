#include <MsgBoxConstants.au3>

#include "..\LibreOfficeCalc.au3"

Example()

Func Example()
	Local $oDoc, $oSheet, $oShape
	Local $avArray[0]
	Local $iNewX, $iNewY

	; Create a New, visible, Blank LibreOffice Document.
	$oDoc = _LOCalc_DocCreate(True, False)
	If @error Then _ERROR($oDoc, "Failed to Create a new Calc Document. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	; Retrieve the active Sheet.
	$oSheet = _LOCalc_SheetActive($oDoc)
	If @error Then _ERROR($oDoc, "Failed to retrieve the currently active Sheet Object. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	; Insert a Polygon Shape into the Sheet, 5000 Wide by 7000 High.
	$oShape = _LOCalc_ShapeInsert($oSheet, $LOC_SHAPE_TYPE_LINE_POLYGON, 5000, 7000, 1000, 1000)
	If @error Then _ERROR($oDoc, "Failed to create a Shape. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	; Retrieve the Shape's current settings for its third point.
	$avArray = _LOCalc_ShapePointsModify($oShape, 3)
	If @error Then _ERROR($oDoc, "Failed to retrieve Array of settings for a Shape point. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	; I will retrieve the second points current position, and add to its X and Y values to determine my new point's new X and Y values.

	; Minus 1400 Hundredths of a Millimeter (HMM) from the X coordinate
	$iNewX = $avArray[0] - 1400

	; Add 400 Hundredths of a Millimeter (HMM) to the Y coordinate
	$iNewY = $avArray[1] + 400

	MsgBox($MB_OK + $MB_TOPMOST, Default, "Press Ok to modify the Shape's Point.")

	; Apply the modified X and Y coordinates
	_LOCalc_ShapePointsModify($oShape, 3, $iNewX, $iNewY)
	If @error Then _ERROR($oDoc, "Failed to modify Shape point. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	MsgBox($MB_OK + $MB_TOPMOST, Default, "Press Ok to modify the Shape's Third Point type.")

	; Modify the Shape's Third point to be a Symmetrical Point Type
	_LOCalc_ShapePointsModify($oShape, 3, Null, Null, $LOC_SHAPE_POINT_TYPE_SYMMETRIC)
	If @error Then _ERROR($oDoc, "Failed to modify Shape point. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	MsgBox($MB_OK + $MB_TOPMOST, Default, "Press Ok to modify the Shape's Third Point to no longer be a curve.")

	; Modify the Shape's Third point to be a normal point again
	_LOCalc_ShapePointsModify($oShape, 3, Null, Null, Null, False)
	If @error Then _ERROR($oDoc, "Failed to modify Shape point. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	; Retrieve the current settings for the Third Point. Return will be an Array in order of Function parameters.
	$avArray = _LOCalc_ShapePointsModify($oShape, 3)
	If @error Then _ERROR($oDoc, "Failed to retrieve Array of settings for a Shape point. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	MsgBox($MB_OK + $MB_TOPMOST, Default, "The Shape's X Coordinate is, in Hundredths of a Millimeter (HMM): " & $avArray[0] & @CRLF & _
			"The Shape's Y Coordinate is, in Hundredths of a Millimeter (HMM): " & $avArray[1] & @CRLF & _
			"The Shape's Point Type is, (See UDF Constants): " & $avArray[2] & @CRLF & _
			"Is this point a Curve? True/False: " & $avArray[3])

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
