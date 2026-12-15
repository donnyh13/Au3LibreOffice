#include <MsgBoxConstants.au3>

#include "..\LibreOfficeCalc.au3"

Example()

Func Example()
	Local $oDoc, $oSheet, $oShape
	Local $avArray[0]
	Local $iNewX, $iNewY, $iCount = 0

	; Create a New, visible, Blank LibreOffice Document.
	$oDoc = _LOCalc_DocCreate(True, False)
	If @error Then _ERROR($oDoc, "Failed to Create a new Calc Document. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	; Retrieve the active Sheet.
	$oSheet = _LOCalc_SheetActive($oDoc)
	If @error Then _ERROR($oDoc, "Failed to retrieve the currently active Sheet Object. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	; Insert a FreeForm Line Shape into the Sheet, 5000 Wide by 6000 High.
	$oShape = _LOCalc_ShapeInsert($oSheet, $LOC_SHAPE_TYPE_LINE_FREEFORM_LINE, 5000, 6000, 1000, 1000)
	If @error Then _ERROR($oDoc, "Failed to create a Shape. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	; Retrieve the current number of points in the shape.
	$iCount = _LOCalc_ShapePointsGetCount($oShape)
	If @error Then _ERROR($oDoc, "Failed to retrieve a count of Points contained in the shape. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	MsgBox($MB_OK + $MB_TOPMOST, Default, "The number of points in this shape is: " & $iCount)

	; Retrieve the Shape's current settings for its first point.
	$avArray = _LOCalc_ShapePointsModify($oShape, 1)
	If @error Then _ERROR($oDoc, "Failed to retrieve Array of settings for a Shape point. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	; I will retrieve the first point's current position, and add to its X and Y values to determine my new point's new X and Y values.

	; Minus 400 Hundredths of a Millimeter (HMM) from the X coordinate
	$iNewX = $avArray[0] - 400

	; Add 1600 Hundredths of a Millimeter (HMM) to the Y coordinate
	$iNewY = $avArray[1] + 1600

	MsgBox($MB_OK + $MB_TOPMOST, Default, "Press Ok to insert the new Point into the shape.")

	; Add the new Point using the new X and Y coordinates. The new point will be added after the called point (1), The point's type will be Symmetrical.
	_LOCalc_ShapePointsAdd($oShape, 1, $iNewX, $iNewY, $LOC_SHAPE_POINT_TYPE_SYMMETRIC)
	If @error Then _ERROR($oDoc, "Failed to modify Shape point. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	; Retrieve the new number of points in the shape.
	$iCount = _LOCalc_ShapePointsGetCount($oShape)
	If @error Then _ERROR($oDoc, "Failed to retrieve a count of Points contained in the shape. Error:" & @error & " Extended:" & @extended & " On Line: " & @ScriptLineNumber)

	MsgBox($MB_OK + $MB_TOPMOST, Default, "The new number of points in this shape is: " & $iCount)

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
