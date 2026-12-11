#AutoIt3Wrapper_Au3Check_Parameters=-d -w 1 -w 2 -w 3 -w 4 -w 5 -w 6 -w 7

#Tidy_Parameters=/sf /reel /tcl=1
#include-once

; Main LibreOffice Includes
#include "LibreOffice_Constants.au3"
#include "LibreOffice_Helper.au3"
#include "LibreOffice_Internal.au3"

; Common includes for Calc
#include "LibreOfficeCalc_Constants.au3"
#include "LibreOfficeCalc_Internal.au3"

; #INDEX# =======================================================================================================================
; Title .........: LibreOffice UDF
; AutoIt Version : v3.3.16.1
; Description ...: Provides basic functionality through AutoIt for Creating, Modifying, and Inserting shapes in L.O. Calc.
; Author(s) .....: donnyh13, mLipok
; Dll ...........:
;
; ===============================================================================================================================

; #CURRENT# =====================================================================================================================
; _LOCalc_ShapeAreaColor
; _LOCalc_ShapeAreaFillStyle
; _LOCalc_ShapeAreaGradient
; _LOCalc_ShapeAreaGradientMulticolor
; _LOCalc_ShapeAreaTransparency
; _LOCalc_ShapeAreaTransparencyGradient
; _LOCalc_ShapeAreaTransparencyGradientMulti
; _LOCalc_ShapeDelete
; _LOCalc_ShapeExists
; _LOCalc_ShapeGetObjByName
; _LOCalc_ShapeGetType
; _LOCalc_ShapeInsert
; _LOCalc_ShapeLineArrowStyles
; _LOCalc_ShapeLineProperties
; _LOCalc_ShapeName
; _LOCalc_ShapePointsAdd
; _LOCalc_ShapePointsGetCount
; _LOCalc_ShapePointsModify
; _LOCalc_ShapePointsRemove
; _LOCalc_ShapePosition
; _LOCalc_ShapeRotateSlant
; _LOCalc_ShapesGetNames
; _LOCalc_ShapeSize
; _LOCalc_ShapeTextBox
; _LOCalc_ShapeTextColumns
; _LOCalc_ShapeTextSettings
; ===============================================================================================================================

; #FUNCTION# ====================================================================================================================
; Name ..........: _LOCalc_ShapeAreaColor
; Description ...: Set or Retrieve the Fill color settings for a Shape.
; Syntax ........: _LOCalc_ShapeAreaColor(ByRef $oShape[, $iColor = Null])
; Parameters ....: $oShape              - A Shape object returned by a previous _LOCalc_ShapeInsert, or _LOCalc_ShapeGetObjByName function.
;                  $iColor              - [optional] (-1-16777215) Default is Null. The Fill color, as a RGB Color Integer. Can be a custom value, or one of the constants, $LO_COLOR_* as defined in LibreOffice_Constants.au3. Call with $LO_COLOR_OFF(-1) for "None".
; Return values .: Success: 1 or Integer.
;                  @Error: 0, @Extended: 0, Return: 1 = Success. Settings were successfully set.
;                  @Error: 0, @Extended: 1, Return: Integer = Success. All optional parameters were called with Null, returning current Fill color as an Integer.
;                  Failure: 0 and sets @Error and @Extended to non-zero.
;                  --Input Errors--
;                  @Error: 1, @Extended: 1 = $oShape not an Object.
;                  @Error: 1, @Extended: 2 = $iColor not an Integer, less than -1 or greater than 16777215.
;                  --Processing Errors--
;                  @Error: 3, @Extended: 1 = Failed to retrieve current color value.
;                  @Error: 3, @Extended: 2 = Failed to retrieve old Transparency value.
;                  --Property Setting Errors--
;                  @Error: 4, @Extended: ? = Some settings were not successfully set. Use BitAND to test @Extended for the following values:
;                  |                               1 = Error setting $iColor
; Author ........: donnyh13
; Modified ......:
; Remarks .......: To retrieve the current value(s): Omit all optional parameters, or pass Null for each parameter.
; Related .......: _LO_ConvertColorFromLong, _LO_ConvertColorToLong, _LOCalc_ShapeAreaFillStyle, _LOCalc_ShapeAreaGradient
; Link ..........:
; Example .......: Yes
; ===============================================================================================================================
Func _LOCalc_ShapeAreaColor(ByRef $oShape, $iColor = Null)
	Local $oCOM_ErrorHandler = ObjEvent("AutoIt.Error", __LOCalc_InternalComErrorHandler)
	#forceref $oCOM_ErrorHandler

	Local $iError = 0, $iOldTransparency, $iCurColor

	If Not IsObj($oShape) Then Return SetError($__LO_STATUS_INPUT_ERROR, 1, 0)

	If __LO_VarsAreNull($iColor) Then
		If ($oShape.FillStyle() = $LOC_AREA_FILL_STYLE_SOLID) Then ; If FillStyle is set to solid, then return current color value, else return $LO_COLOR_OFF (Probably a Gradient is used or otherwise).
			$iCurColor = __LOCalc_ColorRemoveAlpha($oShape.FillColor())
			If Not IsInt($iCurColor) Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 1, 0)

		Else
			$iCurColor = $LO_COLOR_OFF
		EndIf

		Return SetError($__LO_STATUS_SUCCESS, 1, $iCurColor)
	EndIf

	If Not __LO_IntIsBetween($iColor, $LO_COLOR_OFF, $LO_COLOR_WHITE) Then Return SetError($__LO_STATUS_INPUT_ERROR, 2, 0)

	If ($iColor = $LO_COLOR_OFF) Then
		$oShape.FillStyle = $LOC_AREA_FILL_STYLE_OFF

	Else
		$iOldTransparency = $oShape.FillTransparence()
		If Not IsInt($iOldTransparency) Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 2, 0)

		$oShape.FillStyle = $LOC_AREA_FILL_STYLE_SOLID
		$oShape.FillColor = $iColor
		$iError = ($oShape.FillColor() = $iColor) ? ($iError) : (BitOR($iError, 1))

		$oShape.FillTransparence = $iOldTransparency
	EndIf

	Return ($iError > 0) ? (SetError($__LO_STATUS_PROP_SETTING_ERROR, $iError, 0)) : (SetError($__LO_STATUS_SUCCESS, 0, 1))
EndFunc   ;==>_LOCalc_ShapeAreaColor

; #FUNCTION# ====================================================================================================================
; Name ..........: _LOCalc_ShapeAreaFillStyle
; Description ...: Retrieve what kind of background fill is active, if any.
; Syntax ........: _LOCalc_ShapeAreaFillStyle(ByRef $oShape)
; Parameters ....: $oShape              - A Shape object returned by previous _LOCalc_ShapeInsert, or _LOCalc_ShapeGetObjByName function.
; Return values .: Success: Integer
;                  @Error: 0, @Extended: 0, Return: Integer = Success. Returning current background fill style. Return will be one of the constants $LOC_AREA_FILL_STYLE_* as defined in LibreOfficeCalc_Constants.au3.
;                  Failure: 0 and sets @Error and @Extended to non-zero.
;                  --Input Errors--
;                  @Error: 1, @Extended: 1 = $oShape not an Object.
;                  --Processing Errors--
;                  @Error: 3, @Extended: 1 = Failed to retrieve current Fill Style.
; Author ........: donnyh13
; Modified ......:
; Remarks .......: This function is to help determine if a Gradient background, or a solid color background is currently active.
;                  This is useful because, if a Gradient is active, the solid color value is still present, and thus it would not be possible to determine which function should be used to retrieve the current values for, whether the Color function, or the Gradient function.
; Related .......: _LOCalc_ShapeAreaColor, _LOCalc_ShapeAreaGradient
; Link ..........:
; Example .......: Yes
; ===============================================================================================================================
Func _LOCalc_ShapeAreaFillStyle(ByRef $oShape)
	Local $oCOM_ErrorHandler = ObjEvent("AutoIt.Error", __LOCalc_InternalComErrorHandler)
	#forceref $oCOM_ErrorHandler

	Local $iFillStyle

	If Not IsObj($oShape) Then Return SetError($__LO_STATUS_INPUT_ERROR, 1, 0)

	$iFillStyle = $oShape.FillStyle()
	If Not IsInt($iFillStyle) Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 1, 0)

	Return SetError($__LO_STATUS_SUCCESS, 0, $iFillStyle)
EndFunc   ;==>_LOCalc_ShapeAreaFillStyle

; #FUNCTION# ====================================================================================================================
; Name ..........: _LOCalc_ShapeAreaGradient
; Description ...: Set or Retrieve the settings for Shape Background color Gradient.
; Syntax ........: _LOCalc_ShapeAreaGradient(ByRef $oShape[, $sGradientName = Null[, $iType = Null[, $iIncrement = Null[, $iXCenter = Null[, $iYCenter = Null[, $iAngle = Null[, $iTransitionStart = Null[, $iFromColor = Null[, $iToColor = Null[, $iFromIntense = Null[, $iToIntense = Null]]]]]]]]]]])
; Parameters ....: $oShape              - A Shape object returned by a previous _LOCalc_ShapeInsert, or _LOCalc_ShapeGetObjByName function.
;                  $sGradientName       - [optional] Default is Null. A Preset Gradient Name. See remarks. See constants, $LOC_GRAD_NAME_* as defined in LibreOfficeCalc_Constants.au3.
;                  $iType               - [optional] (-1-5) Default is Null. The gradient type to apply. See Constants, $LOC_GRAD_TYPE_* as defined in LibreOfficeCalc_Constants.au3.
;                  $iIncrement          - [optional] (0, 3-256) Default is Null. The number of steps of color change. 0 = Automatic.
;                  $iXCenter            - [optional] (0-100) Default is Null. The horizontal offset for the gradient, where 0% corresponds to the current horizontal location of the endpoint color in the gradient. The endpoint color is the color that is selected in the "To Color" setting. Set in percentage. $iType must be other than "Linear", or "Axial".
;                  $iYCenter            - [optional] (0-100) Default is Null. The vertical offset for the gradient, where 0% corresponds to the current vertical location of the endpoint color in the gradient. The endpoint color is the color that is selected in the "To Color" Setting. Set in percentage. $iType must be other than "Linear", or "Axial".
;                  $iAngle              - [optional] (0-359) Default is Null. The rotation angle for the gradient. Set in degrees. $iType must be other than "Radial".
;                  $iTransitionStart    - [optional] (0-100) Default is Null. The amount by which to adjust the transparent area of the gradient. Set in percentage.
;                  $iFromColor          - [optional] (0-16777215) Default is Null. A color for the beginning point of the gradient, as a RGB Color Integer. Can be a custom value, or one of the constants, $LO_COLOR_* as defined in LibreOffice_Constants.au3.
;                  $iToColor            - [optional] (0-16777215) Default is Null. A color for the endpoint of the gradient, as a RGB Color Integer. Can be a custom value, or one of the constants, $LO_COLOR_* as defined in LibreOffice_Constants.au3.
;                  $iFromIntense        - [optional] (0-100) Default is Null. Enter the intensity for the color in the "From Color", where 0% corresponds to black, and 100 % to the selected color.
;                  $iToIntense          - [optional] (0-100) Default is Null. Enter the intensity for the color in the "To Color", where 0% corresponds to black, and 100 % to the selected color.
; Return values .: Success: Integer or Array.
;                  @Error: 0, @Extended: 0, Return: 1 = Success. Settings have been successfully set.
;                  @Error: 0, @Extended: 0, Return: 2 = Success. Gradient has been successfully turned off.
;                  @Error: 0, @Extended: 1, Return: Array = Success. All optional parameters were called with Null, returning current settings in a 11 Element Array with values in order of function parameters.
;                  Failure: 0 and sets @Error and @Extended to non-zero.
;                  --Input Errors--
;                  @Error: 1, @Extended: 1 = $oShape not an Object.
;                  @Error: 1, @Extended: 2 = $sGradientName not a String.
;                  @Error: 1, @Extended: 3 = $iType not an Integer, less than -1 or greater than 5. See Constants, $LOC_GRAD_TYPE_* as defined in LibreOfficeCalc_Constants.au3.
;                  @Error: 1, @Extended: 4 = $iIncrement not an Integer, less than 3, but not 0, or greater than 256.
;                  @Error: 1, @Extended: 5 = $iXCenter not an Integer, less than 0 or greater than 100.
;                  @Error: 1, @Extended: 6 = $iYCenter not an Integer, less than 0 or greater than 100.
;                  @Error: 1, @Extended: 7 = $iAngle not an Integer, less than 0 or greater than 359.
;                  @Error: 1, @Extended: 8 = $iTransitionStart not an Integer, less than 0 or greater than 100.
;                  @Error: 1, @Extended: 9 = $iFromColor not an Integer, less than 0 or greater than 16777215.
;                  @Error: 1, @Extended: 10 = $iToColor not an Integer, less than 0 or greater than 16777215.
;                  @Error: 1, @Extended: 11 = $iFromIntense not an Integer, less than 0 or greater than 100.
;                  @Error: 1, @Extended: 12 = $iToIntense not an Integer, less than 0 or greater than 100.
;                  --Processing Errors--
;                  @Error: 3, @Extended: 1 = Error retrieving "FillGradient" Object.
;                  @Error: 3, @Extended: 2 = Failed to retrieve ColorStops Array.
;                  --Property Setting Errors--
;                  @Error: 4, @Extended: ? = Some settings were not successfully set. Use BitAND to test @Extended for the following values:
;                  |                               1 = Error setting $sGradientName
;                  |                               2 = Error setting $iType
;                  |                               4 = Error setting $iIncrement
;                  |                               8 = Error setting $iXCenter
;                  |                               16 = Error setting $iYCenter
;                  |                               32 = Error setting $iAngle
;                  |                               64 = Error setting $iTransitionStart
;                  |                               128 = Error setting $iFromColor
;                  |                               256 = Error setting $iToColor
;                  |                               512 = Error setting $iFromIntense
;                  |                               1024 = Error setting $iToIntense
; Author ........: donnyh13
; Modified ......:
; Remarks .......: To retrieve the current value(s): Omit all optional parameters, or pass Null for each parameter.
;                  To skip parameters: Pass the Null keyword to any optional parameter.
;                  Gradient Name has no use other than for applying a pre-existing preset gradient.
; Related .......: _LO_ConvertColorFromLong, _LO_ConvertColorToLong, _LOCalc_ShapeAreaGradientMulticolor
; Link ..........:
; Example .......: Yes
; ===============================================================================================================================
Func _LOCalc_ShapeAreaGradient(ByRef $oShape, $sGradientName = Null, $iType = Null, $iIncrement = Null, $iXCenter = Null, $iYCenter = Null, $iAngle = Null, $iTransitionStart = Null, $iFromColor = Null, $iToColor = Null, $iFromIntense = Null, $iToIntense = Null)
	Local $oCOM_ErrorHandler = ObjEvent("AutoIt.Error", __LOCalc_InternalComErrorHandler)
	#forceref $oCOM_ErrorHandler

	Local $tStyleGradient, $tColorStop, $tStopColor
	Local $iError = 0
	Local $avGradient[11]
	Local $atColorStop[0]

	If Not IsObj($oShape) Then Return SetError($__LO_STATUS_INPUT_ERROR, 1, 0)

	$tStyleGradient = $oShape.FillGradient()
	If Not IsObj($tStyleGradient) Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 1, 0)

	If __LO_VarsAreNull($sGradientName, $iType, $iIncrement, $iXCenter, $iYCenter, $iAngle, $iTransitionStart, $iFromColor, $iToColor, $iFromIntense, $iToIntense) Then
		__LO_ArrayFill($avGradient, $oShape.FillGradientName(), $tStyleGradient.Style(), _
				$oShape.FillGradientStepCount(), $tStyleGradient.XOffset(), $tStyleGradient.YOffset(), Int($tStyleGradient.Angle() / 10), _
				$tStyleGradient.Border(), $tStyleGradient.StartColor(), $tStyleGradient.EndColor(), $tStyleGradient.StartIntensity(), _
				$tStyleGradient.EndIntensity()) ; Angle is set in thousands

		Return SetError($__LO_STATUS_SUCCESS, 1, $avGradient)
	EndIf

	If ($oShape.FillStyle() <> $LOC_AREA_FILL_STYLE_GRADIENT) Then $oShape.FillStyle = $LOC_AREA_FILL_STYLE_GRADIENT

	If ($sGradientName <> Null) Then
		If Not IsString($sGradientName) Then Return SetError($__LO_STATUS_INPUT_ERROR, 2, 0)

		$oShape.FillGradientName = $sGradientName
		$iError = ($oShape.FillGradientName() = $sGradientName) ? ($iError) : (BitOR($iError, 1))

		$tStyleGradient = $oShape.FillGradient()
		If Not IsObj($tStyleGradient) Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 1, 0)
	EndIf

	If ($iType <> Null) Then
		If ($iType = $LOC_GRAD_TYPE_OFF) Then ; Turn Off Gradient
			$oShape.FillStyle = $LOC_AREA_FILL_STYLE_OFF
			$oShape.FillGradientName = ""

			Return SetError($__LO_STATUS_SUCCESS, 0, 2)
		EndIf

		If Not __LO_IntIsBetween($iType, $LOC_GRAD_TYPE_LINEAR, $LOC_GRAD_TYPE_RECT) Then Return SetError($__LO_STATUS_INPUT_ERROR, 3, 0)

		$tStyleGradient.Style = $iType
	EndIf

	If ($iIncrement <> Null) Then
		If Not __LO_IntIsBetween($iIncrement, 3, 256, "", 0) Then Return SetError($__LO_STATUS_INPUT_ERROR, 4, 0)

		$oShape.FillGradientStepCount = $iIncrement
		$tStyleGradient.StepCount = $iIncrement ; Must set both of these in order for it to take effect.
		$iError = ($oShape.FillGradientStepCount() = $iIncrement) ? ($iError) : (BitOR($iError, 4))
	EndIf

	If ($iXCenter <> Null) Then
		If Not __LO_IntIsBetween($iXCenter, 0, 100) Then Return SetError($__LO_STATUS_INPUT_ERROR, 5, 0)

		$tStyleGradient.XOffset = $iXCenter
	EndIf

	If ($iYCenter <> Null) Then
		If Not __LO_IntIsBetween($iYCenter, 0, 100) Then Return SetError($__LO_STATUS_INPUT_ERROR, 6, 0)

		$tStyleGradient.YOffset = $iYCenter
	EndIf

	If ($iAngle <> Null) Then
		If Not __LO_IntIsBetween($iAngle, 0, 359) Then Return SetError($__LO_STATUS_INPUT_ERROR, 7, 0)

		$tStyleGradient.Angle = Int($iAngle * 10) ; Angle is set in thousands
	EndIf

	If ($iTransitionStart <> Null) Then
		If Not __LO_IntIsBetween($iTransitionStart, 0, 100) Then Return SetError($__LO_STATUS_INPUT_ERROR, 8, 0)

		$tStyleGradient.Border = $iTransitionStart
	EndIf

	If ($iFromColor <> Null) Then
		If Not __LO_IntIsBetween($iFromColor, $LO_COLOR_BLACK, $LO_COLOR_WHITE) Then Return SetError($__LO_STATUS_INPUT_ERROR, 9, 0)

		$tStyleGradient.StartColor = $iFromColor

		If __LO_VersionCheck(7.6) Then
			$atColorStop = $tStyleGradient.ColorStops()
			If Not IsArray($atColorStop) Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 2, 0)

			$tColorStop = $atColorStop[0] ; StopOffset 0 is the "From Color" Value.

			$tStopColor = $tColorStop.StopColor()

			$tStopColor.Red = (BitAND(BitShift($iFromColor, 16), 0xff) / 255)
			$tStopColor.Green = (BitAND(BitShift($iFromColor, 8), 0xff) / 255)
			$tStopColor.Blue = (BitAND($iFromColor, 0xff) / 255)

			$tColorStop.StopColor = $tStopColor

			$atColorStop[0] = $tColorStop

			$tStyleGradient.ColorStops = $atColorStop
		EndIf
	EndIf

	If ($iToColor <> Null) Then
		If Not __LO_IntIsBetween($iToColor, $LO_COLOR_BLACK, $LO_COLOR_WHITE) Then Return SetError($__LO_STATUS_INPUT_ERROR, 10, 0)

		$tStyleGradient.EndColor = $iToColor

		If __LO_VersionCheck(7.6) Then
			$atColorStop = $tStyleGradient.ColorStops()
			If Not IsArray($atColorStop) Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 2, 0)

			$tColorStop = $atColorStop[UBound($atColorStop) - 1] ; Last StopOffset is the "To Color" Value.

			$tStopColor = $tColorStop.StopColor()

			$tStopColor.Red = (BitAND(BitShift($iToColor, 16), 0xff) / 255)
			$tStopColor.Green = (BitAND(BitShift($iToColor, 8), 0xff) / 255)
			$tStopColor.Blue = (BitAND($iToColor, 0xff) / 255)

			$tColorStop.StopColor = $tStopColor

			$atColorStop[UBound($atColorStop) - 1] = $tColorStop

			$tStyleGradient.ColorStops = $atColorStop
		EndIf
	EndIf

	If ($iFromIntense <> Null) Then
		If Not __LO_IntIsBetween($iFromIntense, 0, 100) Then Return SetError($__LO_STATUS_INPUT_ERROR, 11, 0)

		$tStyleGradient.StartIntensity = $iFromIntense
	EndIf

	If ($iToIntense <> Null) Then
		If Not __LO_IntIsBetween($iToIntense, 0, 100) Then Return SetError($__LO_STATUS_INPUT_ERROR, 12, 0)

		$tStyleGradient.EndIntensity = $iToIntense
	EndIf

	$oShape.FillGradient = $tStyleGradient

	; Error checking
	$iError = (__LO_VarsAreNull($iType)) ? ($iError) : (($oShape.FillGradient.Style() = $iType) ? ($iError) : (BitOR($iError, 2)))
	$iError = (__LO_VarsAreNull($iXCenter)) ? ($iError) : (($oShape.FillGradient.XOffset() = $iXCenter) ? ($iError) : (BitOR($iError, 8)))
	$iError = (__LO_VarsAreNull($iYCenter)) ? ($iError) : (($oShape.FillGradient.YOffset() = $iYCenter) ? ($iError) : (BitOR($iError, 16)))
	$iError = (__LO_VarsAreNull($iAngle)) ? ($iError) : ((Int($oShape.FillGradient.Angle() / 10) = $iAngle) ? ($iError) : (BitOR($iError, 32)))
	$iError = (__LO_VarsAreNull($iTransitionStart)) ? ($iError) : (($oShape.FillGradient.Border() = $iTransitionStart) ? ($iError) : (BitOR($iError, 64)))
	$iError = (__LO_VarsAreNull($iFromColor)) ? ($iError) : (($oShape.FillGradient.StartColor() = $iFromColor) ? ($iError) : (BitOR($iError, 128)))
	$iError = (__LO_VarsAreNull($iToColor)) ? ($iError) : (($oShape.FillGradient.EndColor() = $iToColor) ? ($iError) : (BitOR($iError, 256)))
	$iError = (__LO_VarsAreNull($iFromIntense)) ? ($iError) : (($oShape.FillGradient.StartIntensity() = $iFromIntense) ? ($iError) : (BitOR($iError, 512)))
	$iError = (__LO_VarsAreNull($iToIntense)) ? ($iError) : (($oShape.FillGradient.EndIntensity() = $iToIntense) ? ($iError) : (BitOR($iError, 1024)))

	Return ($iError > 0) ? (SetError($__LO_STATUS_PROP_SETTING_ERROR, $iError, 0)) : (SetError($__LO_STATUS_SUCCESS, 0, 1))
EndFunc   ;==>_LOCalc_ShapeAreaGradient

; #FUNCTION# ====================================================================================================================
; Name ..........: _LOCalc_ShapeAreaGradientMulticolor
; Description ...: Set or Retrieve a Shape's Multicolor Gradient settings.
; Syntax ........: _LOCalc_ShapeAreaGradientMulticolor(ByRef $oShape[, $avColorStops = Null])
; Parameters ....: $oShape              - A Shape object returned by previous _LOCalc_ShapeInsert, or _LOCalc_ShapeGetObjByName function.
;                  $avColorStops        - [optional] Default is Null. A Two column array of Colors and ColorStop offsets. See remarks.
; Return values .: Success: 1 or Array
;                  @Error: 0, @Extended: 0, Return: 1 = Success. Settings were successfully set.
;                  @Error: 0, @Extended: ?, Return: Array = Success. All optional parameters were called with Null, returning current Array of ColorStops. See remarks. @Extended set to number of ColorStops returned.
;                  Failure: 0 or Integer and sets @Error and @Extended to non-zero.
;                  --Input Errors--
;                  @Error: 1, @Extended: 1 = $oShape not an Object.
;                  @Error: 1, @Extended: 2 = $avColorStops not an Array, or does not contain two columns.
;                  @Error: 1, @Extended: 3 = $avColorStops contains less than two rows.
;                  @Error: 1, @Extended: 4 = ColorStop offset not a number, less than 0 or greater than 1.0. Returning problem element index.
;                  @Error: 1, @Extended: 5 = ColorStop color not an Integer, less than 0 or greater than 16777215. Returning problem element index.
;                  --Initialization Errors--
;                  @Error: 2, @Extended: 1 = Failed to create com.sun.star.awt.ColorStop Struct.
;                  --Processing Errors--
;                  @Error: 3, @Extended: 1 = Failed to retrieve FillGradient Struct.
;                  @Error: 3, @Extended: 2 = Failed to retrieve ColorStops Array.
;                  @Error: 3, @Extended: 3 = Failed to retrieve StopColor Struct.
;                  --Property Setting Errors--
;                  @Error: 4, @Extended: ? = Some settings were not successfully set. Use BitAND to test @Extended for following values:
;                  |                               1 = Error setting $avColorStops
;                  --Version Related Errors--
;                  @Error: 6, @Extended: 1 = Current version less than 7.6.
; Author ........: donnyh13
; Modified ......:
; Remarks .......: Starting with version 7.6 LibreOffice introduced an option to have multiple color stops in a Gradient rather than just a beginning and an ending color, but as of yet, the option is not available in the User Interface. However it has been made available in the API.
;                  The returned array will contain two columns, the first column will contain the ColorStop offset values, a number between 0 and 1.0. The second column will contain an Integer, the color value, as a RGB Color Integer.
;                  $avColorStops expects an array as described above.
;                  ColorStop offsets are sorted in ascending order, you can have more than one of the same value. There must be a minimum of two ColorStops. The first and last ColorStop offsets do not need to have an offset value of 0 and 1 respectively.
;                  To retrieve the current value(s): Omit all optional parameters, or pass Null for each parameter.
; Related .......: _LO_GradientMulticolorAdd, _LO_GradientMulticolorDelete, _LO_GradientMulticolorModify, _LOCalc_ShapeAreaGradient, _LOCalc_ShapeAreaTransparencyGradientMulti
; Link ..........:
; Example .......: Yes
; ===============================================================================================================================
Func _LOCalc_ShapeAreaGradientMulticolor(ByRef $oShape, $avColorStops = Null)
	Local $oCOM_ErrorHandler = ObjEvent("AutoIt.Error", __LOCalc_InternalComErrorHandler)
	#forceref $oCOM_ErrorHandler

	Local $tStyleGradient, $tColorStop, $tStopColor
	Local $iError = 0
	Local $atColorStops[0]
	Local $avNewColorStops[0][2]
	Local Const $__UBOUND_COLUMNS = 2

	If Not IsObj($oShape) Then Return SetError($__LO_STATUS_INPUT_ERROR, 1, 0)
	If Not __LO_VersionCheck(7.6) Then Return SetError($__LO_STATUS_VER_ERROR, 1, 0)

	$tStyleGradient = $oShape.FillGradient()
	If Not IsObj($tStyleGradient) Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 1, 0)

	If __LO_VarsAreNull($avColorStops) Then
		$atColorStops = $tStyleGradient.ColorStops()
		If Not IsArray($atColorStops) Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 2, 0)

		ReDim $avNewColorStops[UBound($atColorStops)][2]

		For $i = 0 To UBound($atColorStops) - 1
			$avNewColorStops[$i][0] = $atColorStops[$i].StopOffset()
			$tStopColor = $atColorStops[$i].StopColor()
			If Not IsObj($tStopColor) Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 3, 0)

			$avNewColorStops[$i][1] = Int(BitShift(($tStopColor.Red() * 255), -16) + BitShift(($tStopColor.Green() * 255), -8) + ($tStopColor.Blue() * 255)) ; RGB to Long
			Sleep((IsInt($i / $__LOCCONST_SLEEP_DIV) ? (10) : (0)))
		Next

		Return SetError($__LO_STATUS_SUCCESS, UBound($avNewColorStops), $avNewColorStops)
	EndIf

	If Not IsArray($avColorStops) Or (UBound($avColorStops, $__UBOUND_COLUMNS) <> 2) Then Return SetError($__LO_STATUS_INPUT_ERROR, 2, 0)
	If (UBound($avColorStops) < 2) Then Return SetError($__LO_STATUS_INPUT_ERROR, 3, 0)

	ReDim $atColorStops[UBound($avColorStops)]

	For $i = 0 To UBound($avColorStops) - 1
		$tColorStop = __LO_CreateStruct("com.sun.star.awt.ColorStop")
		If Not IsObj($tColorStop) Then Return SetError($__LO_STATUS_INIT_ERROR, 1, 0)

		$tStopColor = $tColorStop.StopColor()
		If Not IsObj($tStopColor) Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 3, 0)
		If Not __LO_NumIsBetween($avColorStops[$i][0], 0, 1.0) Then Return SetError($__LO_STATUS_INPUT_ERROR, 4, $i)

		$tColorStop.StopOffset = $avColorStops[$i][0]

		If Not __LO_IntIsBetween($avColorStops[$i][1], $LO_COLOR_BLACK, $LO_COLOR_WHITE) Then Return SetError($__LO_STATUS_INPUT_ERROR, 5, $i)

		$tStopColor.Red = (BitAND(BitShift($avColorStops[$i][1], 16), 0xff) / 255)
		$tStopColor.Green = (BitAND(BitShift($avColorStops[$i][1], 8), 0xff) / 255)
		$tStopColor.Blue = (BitAND($avColorStops[$i][1], 0xff) / 255)

		$tColorStop.StopColor = $tStopColor

		$atColorStops[$i] = $tColorStop

		Sleep((IsInt($i / $__LOCCONST_SLEEP_DIV) ? (10) : (0)))
	Next

	$tStyleGradient.ColorStops = $atColorStops
	$oShape.FillGradient = $tStyleGradient

	$iError = (UBound($avColorStops) = UBound($oShape.FillGradient.ColorStops())) ? ($iError) : (BitOR($iError, 1))

	Return ($iError > 0) ? (SetError($__LO_STATUS_PROP_SETTING_ERROR, $iError, 0)) : (SetError($__LO_STATUS_SUCCESS, 0, 1))
EndFunc   ;==>_LOCalc_ShapeAreaGradientMulticolor

; #FUNCTION# ====================================================================================================================
; Name ..........: _LOCalc_ShapeAreaTransparency
; Description ...: Set or retrieve Transparency settings for a Shape.
; Syntax ........: _LOCalc_ShapeAreaTransparency(ByRef $oShape[, $iTransparency = Null])
; Parameters ....: $oShape              - A Shape object returned by a previous _LOCalc_ShapeInsert, or _LOCalc_ShapeGetObjByName function.
;                  $iTransparency       - [optional] (0-100) Default is Null. The color transparency. 0% is fully opaque and 100% is fully transparent.
; Return values .: Success: Integer.
;                  @Error: 0, @Extended: 0, Return: 1 = Success. Settings have been successfully set.
;                  @Error: 0, @Extended: 1, Return: Integer = Success. All optional parameters were called with Null, returning current setting for Transparency as an Integer.
;                  Failure: 0 and sets @Error and @Extended to non-zero.
;                  --Input Errors--
;                  @Error: 1, @Extended: 1 = $oShape not an Object.
;                  @Error: 1, @Extended: 2 = $iTransparency not an Integer, less than 0 or greater than 100.
;                  --Processing Errors--
;                  @Error: 3, @Extended: 1 = Failed to retrieve current Transparency value.
;                  --Property Setting Errors--
;                  @Error: 4, @Extended: ? = Some settings were not successfully set. Use BitAND to test @Extended for the following values:
;                  |                               1 = Error setting $iTransparency
; Author ........: donnyh13
; Modified ......:
; Remarks .......: To retrieve the current value(s): Omit all optional parameters, or pass Null for each parameter.
;                  To skip parameters: Pass the Null keyword to any optional parameter.
; Related .......: _LOCalc_ShapeAreaTransparencyGradient
; Link ..........:
; Example .......: Yes
; ===============================================================================================================================
Func _LOCalc_ShapeAreaTransparency(ByRef $oShape, $iTransparency = Null)
	Local $oCOM_ErrorHandler = ObjEvent("AutoIt.Error", __LOCalc_InternalComErrorHandler)
	#forceref $oCOM_ErrorHandler

	Local $iError = 0, $iCurTransp

	If Not IsObj($oShape) Then Return SetError($__LO_STATUS_INPUT_ERROR, 1, 0)

	If __LO_VarsAreNull($iTransparency) Then
		$iCurTransp = $oShape.FillTransparence()
		If Not IsInt($iCurTransp) Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 1, 0)

		Return SetError($__LO_STATUS_SUCCESS, 1, $iCurTransp)
	EndIf

	If Not __LO_IntIsBetween($iTransparency, 0, 100) Then Return SetError($__LO_STATUS_INPUT_ERROR, 2, 0)

	$oShape.FillTransparenceGradientName = "" ; Turn off Gradient if it is on, else settings wont be applied.
	$oShape.FillTransparence = $iTransparency
	$iError = ($oShape.FillTransparence() = $iTransparency) ? ($iError) : (BitOR($iError, 1))

	Return ($iError > 0) ? (SetError($__LO_STATUS_PROP_SETTING_ERROR, $iError, 0)) : (SetError($__LO_STATUS_SUCCESS, 0, 1))
EndFunc   ;==>_LOCalc_ShapeAreaTransparency

; #FUNCTION# ====================================================================================================================
; Name ..........: _LOCalc_ShapeAreaTransparencyGradient
; Description ...: Set or retrieve the Shape transparency gradient settings.
; Syntax ........: _LOCalc_ShapeAreaTransparencyGradient(ByRef $oShape[, $iType = Null[, $iXCenter = Null[, $iYCenter = Null[, $iAngle = Null[, $iTransitionStart = Null[, $iStart = Null[, $iEnd = Null]]]]]]])
; Parameters ....: $oShape              - A Shape object returned by a previous _LOCalc_ShapeInsert, or _LOCalc_ShapeGetObjByName function.
;                  $iType               - [optional] (-1-5) Default is Null. The type of transparency gradient that you want to apply. See Constants, $LOC_GRAD_TYPE_* as defined in LibreOfficeCalc_Constants.au3. Call with $LOC_GRAD_TYPE_OFF to turn Transparency Gradient off.
;                  $iXCenter            - [optional] (0-100) Default is Null. The horizontal offset for the gradient. Set in percentage. $iType must be other than "Linear", or "Axial".
;                  $iYCenter            - [optional] (0-100) Default is Null. The vertical offset for the gradient. Set in percentage. $iType must be other than "Linear", or "Axial".
;                  $iAngle              - [optional] (0-359) Default is Null. The rotation angle for the gradient. Set in degrees. $iType must be other than "Radial".
;                  $iTransitionStart    - [optional] (0-100) Default is Null. The amount by which you want to adjust the transparent area of the gradient. Set in percentage.
;                  $iStart              - [optional] (0-100) Default is Null. The transparency value for the beginning point of the gradient, where 0% is fully opaque and 100% is fully transparent.
;                  $iEnd                - [optional] (0-100) Default is Null. The transparency value for the endpoint of the gradient, where 0% is fully opaque and 100% is fully transparent.
; Return values .: Success: Integer or Array.
;                  @Error: 0, @Extended: 0, Return: 1 = Success. Settings have been successfully set.
;                  @Error: 0, @Extended: 0, Return: 2 = Success. Transparency Gradient has been successfully turned off.
;                  @Error: 0, @Extended: 1, Return: Array = Success. All optional parameters were called with Null, returning current settings in a 7 Element Array with values in order of function parameters.
;                  Failure: 0 and sets @Error and @Extended to non-zero.
;                  --Input Errors--
;                  @Error: 1, @Extended: 1 = $oShape not an Object.
;                  @Error: 1, @Extended: 2 = $iType not an Integer, less than -1 or greater than 5. See constants, $LOC_GRAD_TYPE_* as defined in LibreOfficeCalc_Constants.au3.
;                  @Error: 1, @Extended: 3 = $iXCenter not an Integer, less than 0 or greater than 100.
;                  @Error: 1, @Extended: 4 = $iYCenter not an Integer, less than 0 or greater than 100.
;                  @Error: 1, @Extended: 5 = $iAngle not an Integer, less than 0 or greater than 359.
;                  @Error: 1, @Extended: 6 = $iTransitionStart not an Integer, less than 0 or greater than 100.
;                  @Error: 1, @Extended: 7 = $iStart not an Integer, less than 0 or greater than 100.
;                  @Error: 1, @Extended: 8 = $iEnd not an Integer, less than 0 or greater than 100.
;                  --Processing Errors--
;                  @Error: 3, @Extended: 1 = Error retrieving "FillTransparenceGradient" Object.
;                  @Error: 3, @Extended: 2 = Failed to retrieve ColorStops Array.
;                  @Error: 3, @Extended: 3 = Failed to retrieve parent DrawPage Object.
;                  @Error: 3, @Extended: 4 = Failed to retrieve parent Document Object.
;                  @Error: 3, @Extended: 5 = Retrieved Document Object isn't the expected type of Object.
;                  @Error: 3, @Extended: 6 = Error creating Transparency Gradient Name.
;                  @Error: 3, @Extended: 7 = Error setting Transparency Gradient Name.
;                  --Property Setting Errors--
;                  @Error: 4, @Extended: ? = Some settings were not successfully set. Use BitAND to test @Extended for the following values:
;                  |                               1 = Error setting $iType
;                  |                               2 = Error setting $iXCenter
;                  |                               4 = Error setting $iYCenter
;                  |                               8 = Error setting $iAngle
;                  |                               16 = Error setting $iTransitionStart
;                  |                               32 = Error setting $iStart
;                  |                               64 = Error setting $iEnd
; Author ........: donnyh13
; Modified ......:
; Remarks .......: To retrieve the current value(s): Omit all optional parameters, or pass Null for each parameter.
;                  To skip parameters: Pass the Null keyword to any optional parameter.
; Related .......: _LOCalc_ShapeAreaTransparency, _LOCalc_ShapeAreaTransparencyGradientMulti
; Link ..........:
; Example .......: Yes
; ===============================================================================================================================
Func _LOCalc_ShapeAreaTransparencyGradient(ByRef $oShape, $iType = Null, $iXCenter = Null, $iYCenter = Null, $iAngle = Null, $iTransitionStart = Null, $iStart = Null, $iEnd = Null)
	Local $oCOM_ErrorHandler = ObjEvent("AutoIt.Error", __LOCalc_InternalComErrorHandler)
	#forceref $oCOM_ErrorHandler

	Local $oDrawPage, $oDoc
	Local $tGradient, $tColorStop, $tStopColor
	Local $sTGradName
	Local $iError = 0
	Local $aiTransparent[7]
	Local $atColorStop[0]
	Local $fValue

	If Not IsObj($oShape) Then Return SetError($__LO_STATUS_INPUT_ERROR, 1, 0)

	$tGradient = $oShape.FillTransparenceGradient()
	If Not IsObj($tGradient) Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 1, 0)

	If __LO_VarsAreNull($iType, $iXCenter, $iYCenter, $iAngle, $iTransitionStart, $iStart, $iEnd) Then
		__LO_ArrayFill($aiTransparent, $tGradient.Style(), $tGradient.XOffset(), $tGradient.YOffset(), _
				Int($tGradient.Angle() / 10), $tGradient.Border(), __LOCalc_TransparencyGradientConvert(Null, $tGradient.StartColor()), _
				__LOCalc_TransparencyGradientConvert(Null, $tGradient.EndColor())) ; Angle is set in thousands

		Return SetError($__LO_STATUS_SUCCESS, 1, $aiTransparent)
	EndIf

	If ($iType <> Null) Then
		If ($iType = $LOC_GRAD_TYPE_OFF) Then ; Turn Off Gradient
			$oShape.FillTransparenceGradientName = ""

			Return SetError($__LO_STATUS_SUCCESS, 0, 2)
		EndIf

		If Not __LO_IntIsBetween($iType, $LOC_GRAD_TYPE_LINEAR, $LOC_GRAD_TYPE_RECT) Then Return SetError($__LO_STATUS_INPUT_ERROR, 2, 0)

		$tGradient.Style = $iType
	EndIf

	If ($iXCenter <> Null) Then
		If Not __LO_IntIsBetween($iXCenter, 0, 100) Then Return SetError($__LO_STATUS_INPUT_ERROR, 3, 0)

		$tGradient.XOffset = $iXCenter
	EndIf

	If ($iYCenter <> Null) Then
		If Not __LO_IntIsBetween($iYCenter, 0, 100) Then Return SetError($__LO_STATUS_INPUT_ERROR, 4, 0)

		$tGradient.YOffset = $iYCenter
	EndIf

	If ($iAngle <> Null) Then
		If Not __LO_IntIsBetween($iAngle, 0, 359) Then Return SetError($__LO_STATUS_INPUT_ERROR, 5, 0)

		$tGradient.Angle = Int($iAngle * 10) ; Angle is set in thousands
	EndIf

	If ($iTransitionStart <> Null) Then
		If Not __LO_IntIsBetween($iTransitionStart, 0, 100) Then Return SetError($__LO_STATUS_INPUT_ERROR, 6, 0)

		$tGradient.Border = $iTransitionStart
	EndIf

	If ($iStart <> Null) Then
		If Not __LO_IntIsBetween($iStart, 0, 100) Then Return SetError($__LO_STATUS_INPUT_ERROR, 7, 0)

		$tGradient.StartColor = __LOCalc_TransparencyGradientConvert($iStart)

		If __LO_VersionCheck(7.6) Then
			$atColorStop = $tGradient.ColorStops()
			If Not IsArray($atColorStop) Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 2, 0)

			$tColorStop = $atColorStop[0] ; StopOffset 0 is the "Start" Value.

			$tStopColor = $tColorStop.StopColor()

			$fValue = $iStart / 100 ; Value is a decimal percentage value.

			$tStopColor.Red = $fValue
			$tStopColor.Green = $fValue
			$tStopColor.Blue = $fValue

			$tColorStop.StopColor = $tStopColor

			$atColorStop[0] = $tColorStop

			$tGradient.ColorStops = $atColorStop
		EndIf
	EndIf

	If ($iEnd <> Null) Then
		If Not __LO_IntIsBetween($iEnd, 0, 100) Then Return SetError($__LO_STATUS_INPUT_ERROR, 8, 0)

		$tGradient.EndColor = __LOCalc_TransparencyGradientConvert($iEnd)

		If __LO_VersionCheck(7.6) Then
			$atColorStop = $tGradient.ColorStops()
			If Not IsArray($atColorStop) Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 2, 0)

			$tColorStop = $atColorStop[UBound($atColorStop) - 1] ; StopOffset 0 is the "End" Value.

			$tStopColor = $tColorStop.StopColor()

			$fValue = $iEnd / 100 ; Value is a decimal percentage value.

			$tStopColor.Red = $fValue
			$tStopColor.Green = $fValue
			$tStopColor.Blue = $fValue

			$tColorStop.StopColor = $tStopColor

			$atColorStop[UBound($atColorStop) - 1] = $tColorStop

			$tGradient.ColorStops = $atColorStop
		EndIf
	EndIf

	If ($oShape.FillTransparenceGradientName() = "") Then
		$oDrawPage = $oShape.getParent() ; Identify the parent document.
		If Not IsObj($oDrawPage) Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 3, 0)

		$oDoc = $oDrawPage.Forms.getParent()
		If Not IsObj($oDoc) Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 4, 0)
		If Not $oDoc.supportsService("com.sun.star.sheet.SpreadsheetDocument") Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 5, 0)

		$sTGradName = __LOCalc_TransparencyGradientNameInsert($oDoc, $tGradient)
		If @error > 0 Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 6, 0)

		$oShape.FillTransparenceGradientName = $sTGradName
		If ($oShape.FillTransparenceGradientName <> $sTGradName) Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 7, 0)
	EndIf

	$oShape.FillTransparenceGradient = $tGradient

	$iError = (__LO_VarsAreNull($iType)) ? ($iError) : (($oShape.FillTransparenceGradient.Style() = $iType) ? ($iError) : (BitOR($iError, 1)))
	$iError = (__LO_VarsAreNull($iXCenter)) ? ($iError) : (($oShape.FillTransparenceGradient.XOffset() = $iXCenter) ? ($iError) : (BitOR($iError, 2)))
	$iError = (__LO_VarsAreNull($iYCenter)) ? ($iError) : (($oShape.FillTransparenceGradient.YOffset() = $iYCenter) ? ($iError) : (BitOR($iError, 4)))
	$iError = (__LO_VarsAreNull($iAngle)) ? ($iError) : ((Int($oShape.FillTransparenceGradient.Angle() / 10) = $iAngle) ? ($iError) : (BitOR($iError, 8)))
	$iError = (__LO_VarsAreNull($iTransitionStart)) ? ($iError) : (($oShape.FillTransparenceGradient.Border() = $iTransitionStart) ? ($iError) : (BitOR($iError, 16)))
	$iError = (__LO_VarsAreNull($iStart)) ? ($iError) : (($oShape.FillTransparenceGradient.StartColor() = __LOCalc_TransparencyGradientConvert($iStart)) ? ($iError) : (BitOR($iError, 32)))
	$iError = (__LO_VarsAreNull($iEnd)) ? ($iError) : (($oShape.FillTransparenceGradient.EndColor() = __LOCalc_TransparencyGradientConvert($iEnd)) ? ($iError) : (BitOR($iError, 64)))

	Return ($iError > 0) ? (SetError($__LO_STATUS_PROP_SETTING_ERROR, $iError, 0)) : (SetError($__LO_STATUS_SUCCESS, 0, 1))
EndFunc   ;==>_LOCalc_ShapeAreaTransparencyGradient

; #FUNCTION# ====================================================================================================================
; Name ..........: _LOCalc_ShapeAreaTransparencyGradientMulti
; Description ...: Set or Retrieve a Shape's Multi Transparency Gradient settings.
; Syntax ........: _LOCalc_ShapeAreaTransparencyGradientMulti(ByRef $oShape[, $avColorStops = Null])
; Parameters ....: $oShape              - A Shape object returned by previous _LOCalc_ShapeInsert, or _LOCalc_ShapeGetObjByName function.
;                  $avColorStops        - [optional] Default is Null. A Two column array of Transparency values and ColorStop offsets. See remarks.
; Return values .: Success: 1 or Array
;                  @Error: 0, @Extended: 0, Return: 1 = Success. Settings were successfully set.
;                  @Error: 0, @Extended: ?, Return: Array = Success. All optional parameters were called with Null, returning current Array of ColorStops. See remarks. @Extended set to number of ColorStops returned.
;                  Failure: 0 or Integer and sets @Error and @Extended to non-zero.
;                  --Input Errors--
;                  @Error: 1, @Extended: 1 = $oShape not an Object.
;                  @Error: 1, @Extended: 2 = $avColorStops not an Array, or does not contain two columns.
;                  @Error: 1, @Extended: 3 = $avColorStops contains less than two rows.
;                  @Error: 1, @Extended: 4 = ColorStop offset not a number, less than 0 or greater than 1.0. Returning problem element index.
;                  @Error: 1, @Extended: 5 = ColorStop Transparency value not an Integer, less than 0 or greater than 100. Returning problem element index.
;                  --Initialization Errors--
;                  @Error: 2, @Extended: 1 = Failed to create com.sun.star.awt.ColorStop Struct.
;                  --Processing Errors--
;                  @Error: 3, @Extended: 1 = Failed to retrieve FillTransparenceGradient Struct.
;                  @Error: 3, @Extended: 2 = Failed to retrieve ColorStops Array.
;                  @Error: 3, @Extended: 3 = Failed to retrieve StopColor Struct.
;                  --Property Setting Errors--
;                  @Error: 4, @Extended: ? = Some settings were not successfully set. Use BitAND to test @Extended for following values:
;                  |                               1 = Error setting $avColorStops
;                  --Version Related Errors--
;                  @Error: 6, @Extended: 1 = Current version less than 7.6.
; Author ........: donnyh13
; Modified ......:
; Remarks .......: Starting with version 7.6 LibreOffice introduced an option to have multiple Transparency stops in a Gradient rather than just a beginning and an ending value, but as of yet, the option is not available in the User Interface. However it has been made available in the API.
;                  The returned array will contain two columns, the first column will contain the ColorStop offset values, a number between 0 and 1.0. The second column will contain an Integer, the Transparency percentage value between 0 and 100%.
;                  $avColorStops expects an array as described above.
;                  ColorStop offsets are sorted in ascending order, you can have more than one of the same value. There must be a minimum of two ColorStops. The first and last ColorStop offsets do not need to have an offset value of 0 and 1 respectively.
;                  To retrieve the current value(s): Omit all optional parameters, or pass Null for each parameter.
; Related .......: _LO_TransparencyGradientMultiModify, _LO_TransparencyGradientMultiDelete, _LO_TransparencyGradientMultiAdd, _LOCalc_ShapeAreaTransparencyGradient, _LOCalc_ShapeAreaGradientMulticolor
; Link ..........:
; Example .......: Yes
; ===============================================================================================================================
Func _LOCalc_ShapeAreaTransparencyGradientMulti(ByRef $oShape, $avColorStops = Null)
	Local $oCOM_ErrorHandler = ObjEvent("AutoIt.Error", __LOCalc_InternalComErrorHandler)
	#forceref $oCOM_ErrorHandler

	Local $tStyleGradient, $tColorStop, $tStopColor
	Local $iError = 0
	Local $atColorStops[0]
	Local $avNewColorStops[0][2]
	Local Const $__UBOUND_COLUMNS = 2

	If Not IsObj($oShape) Then Return SetError($__LO_STATUS_INPUT_ERROR, 1, 0)
	If Not __LO_VersionCheck(7.6) Then Return SetError($__LO_STATUS_VER_ERROR, 1, 0)

	$tStyleGradient = $oShape.FillTransparenceGradient()
	If Not IsObj($tStyleGradient) Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 1, 0)

	If __LO_VarsAreNull($avColorStops) Then
		$atColorStops = $tStyleGradient.ColorStops()
		If Not IsArray($atColorStops) Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 2, 0)

		ReDim $avNewColorStops[UBound($atColorStops)][2]

		For $i = 0 To UBound($atColorStops) - 1
			$avNewColorStops[$i][0] = $atColorStops[$i].StopOffset()
			$tStopColor = $atColorStops[$i].StopColor()
			If Not IsObj($tStopColor) Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 3, 0)

			$avNewColorStops[$i][1] = Int($tStopColor.Red() * 100) ; One value is the same as all.
			Sleep((IsInt($i / $__LOCCONST_SLEEP_DIV) ? (10) : (0)))
		Next

		Return SetError($__LO_STATUS_SUCCESS, UBound($avNewColorStops), $avNewColorStops)
	EndIf

	If Not IsArray($avColorStops) Or (UBound($avColorStops, $__UBOUND_COLUMNS) <> 2) Then Return SetError($__LO_STATUS_INPUT_ERROR, 2, 0)
	If (UBound($avColorStops) < 2) Then Return SetError($__LO_STATUS_INPUT_ERROR, 3, 0)

	ReDim $atColorStops[UBound($avColorStops)]

	For $i = 0 To UBound($avColorStops) - 1
		$tColorStop = __LO_CreateStruct("com.sun.star.awt.ColorStop")
		If Not IsObj($tColorStop) Then Return SetError($__LO_STATUS_INIT_ERROR, 1, 0)

		$tStopColor = $tColorStop.StopColor()
		If Not IsObj($tStopColor) Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 3, 0)
		If Not __LO_NumIsBetween($avColorStops[$i][0], 0, 1.0) Then Return SetError($__LO_STATUS_INPUT_ERROR, 4, $i)

		$tColorStop.StopOffset = $avColorStops[$i][0]

		If Not __LO_IntIsBetween($avColorStops[$i][1], 0, 100) Then Return SetError($__LO_STATUS_INPUT_ERROR, 5, $i)

		$tStopColor.Red = ($avColorStops[$i][1] / 100)
		$tStopColor.Green = ($avColorStops[$i][1] / 100)
		$tStopColor.Blue = ($avColorStops[$i][1] / 100)

		$tColorStop.StopColor = $tStopColor

		$atColorStops[$i] = $tColorStop

		Sleep((IsInt($i / $__LOCCONST_SLEEP_DIV) ? (10) : (0)))
	Next

	$tStyleGradient.ColorStops = $atColorStops
	$oShape.FillTransparenceGradient = $tStyleGradient

	$iError = (UBound($avColorStops) = UBound($oShape.FillTransparenceGradient.ColorStops())) ? ($iError) : (BitOR($iError, 1))

	Return ($iError > 0) ? (SetError($__LO_STATUS_PROP_SETTING_ERROR, $iError, 0)) : (SetError($__LO_STATUS_SUCCESS, 0, 1))
EndFunc   ;==>_LOCalc_ShapeAreaTransparencyGradientMulti

; #FUNCTION# ====================================================================================================================
; Name ..........: _LOCalc_ShapeDelete
; Description ...: Delete a Shape.
; Syntax ........: _LOCalc_ShapeDelete(ByRef $oShape)
; Parameters ....: $oShape              - A Shape object returned by a previous _LOCalc_ShapeInsert, or _LOCalc_ShapeGetObjByName function.
; Return values .: Success: 1
;                  @Error: 0, @Extended: 0, Return: 1 = Success. Shape was successfully deleted.
;                  Failure: 0 and sets @Error and @Extended to non-zero.
;                  --Input Errors--
;                  @Error: 1, @Extended: 1 = $oShape not an Object.
;                  --Processing Errors--
;                  @Error: 3, @Extended: 1 = Failed to retrieve Shape's name.
;                  @Error: 3, @Extended: 2 = Failed to retrieve parent DrawPage Object.
;                  @Error: 3, @Extended: 3 = Failed to retrieve parent Document Object.
;                  @Error: 3, @Extended: 4 = Retrieved Document Object isn't the expected type of Object.
;                  @Error: 3, @Extended: 5 = Failed to retrieve Sheet Object.
;                  @Error: 3, @Extended: 6 = Failed to identify parent Sheet.
;                  @Error: 3, @Extended: 7 = Shape with the same name still exists in Sheet after deletion attempt.
; Author ........: donnyh13
; Modified ......:
; Remarks .......:
; Related .......: _LOCalc_ShapeInsert, _LOCalc_ShapeGetObjByName
; Link ..........:
; Example .......: Yes
; ===============================================================================================================================
Func _LOCalc_ShapeDelete(ByRef $oShape)
	Local $oCOM_ErrorHandler = ObjEvent("AutoIt.Error", __LOCalc_InternalComErrorHandler)
	#forceref $oCOM_ErrorHandler

	Local $oDrawPage, $oDoc, $oSheet, $oParentSheet
	Local $sShapeName

	If Not IsObj($oShape) Then Return SetError($__LO_STATUS_INPUT_ERROR, 1, 0)

	$sShapeName = $oShape.Name()
	If Not IsString($sShapeName) Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 1, 0)

	$oDrawPage = $oShape.getParent() ; Identify the parent document. Also need to identify parent sheet. Obtain the draw page Object, and then cycle through the sheets in the doc till I find the same draw page Object to identify the parent sheet.
	If Not IsObj($oDrawPage) Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 2, 0)

	$oDoc = $oDrawPage.Forms.getParent()
	If Not IsObj($oDoc) Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 3, 0)
	If Not $oDoc.supportsService("com.sun.star.sheet.SpreadsheetDocument") Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 4, 0)

	For $i = 0 To $oDoc.Sheets.getCount() - 1
		$oSheet = $oDoc.Sheets.getByIndex($i)
		If Not IsObj($oSheet) Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 5, 0)

		If ($oDrawPage = $oSheet.DrawPage()) Then ; This sheet contains the same draw page Object, so it is the parent Sheet.
			$oParentSheet = $oSheet
			ExitLoop
		EndIf
	Next

	If Not IsObj($oParentSheet) Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 6, 0)

	$oDrawPage.remove($oShape)
	If _LOCalc_ShapeExists($oParentSheet, $sShapeName) Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 7, 0)

	$oShape = Null

	Return SetError($__LO_STATUS_SUCCESS, 0, 1)
EndFunc   ;==>_LOCalc_ShapeDelete

; #FUNCTION# ====================================================================================================================
; Name ..........: _LOCalc_ShapeExists
; Description ...: Check if a Sheet contains a Shape with the specified name.
; Syntax ........: _LOCalc_ShapeExists(ByRef $oSheet, $sShapeName)
; Parameters ....: $oSheet              - A Sheet object returned by a previous _LOCalc_SheetAdd, _LOCalc_SheetActive, _LOCalc_SheetCopy, or _LOCalc_SheetGetObjByName function.
;                  $sShapeName          - The Shape name to search for.
; Return values .: Success: Boolean
;                  @Error: 0, @Extended: 0, Return: Boolean = Success. Returning True if a Shape was found matching $sShapeName, else False.
;                  Failure: 0 and sets @Error and @Extended to non-zero.
;                  --Input Errors--
;                  @Error: 1, @Extended: 1 = $oSheet not an Object.
;                  @Error: 1, @Extended: 2 = $sShapeName not a String.
;                  --Processing Errors--
;                  @Error: 3, @Extended: 1 = Error retrieving Draw Page Object.
; Author ........: donnyh13
; Modified ......:
; Remarks .......:
; Related .......: _LOCalc_ShapesGetNames, _LOCalc_ShapeGetObjByName, _LOCalc_ShapeInsert
; Link ..........:
; Example .......: Yes
; ===============================================================================================================================
Func _LOCalc_ShapeExists(ByRef $oSheet, $sShapeName)
	Local $oCOM_ErrorHandler = ObjEvent("AutoIt.Error", __LOCalc_InternalComErrorHandler)
	#forceref $oCOM_ErrorHandler

	Local $oShapes

	If Not IsObj($oSheet) Then Return SetError($__LO_STATUS_INPUT_ERROR, 1, 0)
	If Not IsString($sShapeName) Then Return SetError($__LO_STATUS_INPUT_ERROR, 2, 0)

	$oShapes = $oSheet.DrawPage()
	If Not IsObj($oShapes) Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 1, 0)

	If $oShapes.hasElements() Then
		For $i = 0 To $oShapes.getCount() - 1
			If ($oShapes.getByIndex($i).Name() = $sShapeName) Then Return SetError($__LO_STATUS_SUCCESS, 0, True)

			Sleep((IsInt($i / $__LOCCONST_SLEEP_DIV) ? (10) : (0)))
		Next
	EndIf

	Return SetError($__LO_STATUS_SUCCESS, 0, False) ; No matches
EndFunc   ;==>_LOCalc_ShapeExists

; #FUNCTION# ====================================================================================================================
; Name ..........: _LOCalc_ShapeGetObjByName
; Description ...: Retrieve a Shape Object, for later Shape related functions.
; Syntax ........: _LOCalc_ShapeGetObjByName(ByRef $oSheet, $sShapeName)
; Parameters ....: $oSheet              - A Sheet object returned by a previous _LOCalc_SheetAdd, _LOCalc_SheetActive, _LOCalc_SheetCopy, or _LOCalc_SheetGetObjByName function.
;                  $sShapeName          - The Shape name to retrieve the object for.
; Return values .: Success: Object.
;                  @Error: 0, @Extended: 0, Return: Object = Success. Returning the requested Shape Object.
;                  Failure: 0 and sets @Error and @Extended to non-zero.
;                  --Input Errors--
;                  @Error: 1, @Extended: 1 = $oSheet not an Object.
;                  @Error: 1, @Extended: 2 = $sShapeName not a String.
;                  --Processing Errors--
;                  @Error: 3, @Extended: 1 = Failed to retrieve Draw Page Object.
;                  @Error: 3, @Extended: 2 = Failed to retrieve Shape Object.
;                  @Error: 3, @Extended: 3 = Shape requested in $sShapeName not found in Sheet.
; Author ........: donnyh13
; Modified ......:
; Remarks .......:
; Related .......: _LOCalc_ShapeExists, _LOCalc_ShapesGetNames, _LOCalc_ShapeInsert
; Link ..........:
; Example .......: Yes
; ===============================================================================================================================
Func _LOCalc_ShapeGetObjByName(ByRef $oSheet, $sShapeName)
	Local $oCOM_ErrorHandler = ObjEvent("AutoIt.Error", __LOCalc_InternalComErrorHandler)
	#forceref $oCOM_ErrorHandler

	Local $oShapes, $oShape

	If Not IsObj($oSheet) Then Return SetError($__LO_STATUS_INPUT_ERROR, 1, 0)
	If Not IsString($sShapeName) Then Return SetError($__LO_STATUS_INPUT_ERROR, 2, 0)

	$oShapes = $oSheet.DrawPage()
	If Not IsObj($oShapes) Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 1, 0)

	If $oShapes.hasElements() Then
		For $i = 0 To $oShapes.getCount() - 1
			If ($oShapes.getByIndex($i).Name() = $sShapeName) Then
				$oShape = $oShapes.getByIndex($i)
				If Not IsObj($oShape) Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 2, 0)

				Return SetError($__LO_STATUS_SUCCESS, 2, $oShape)
			EndIf

			Sleep((IsInt($i / $__LOCCONST_SLEEP_DIV) ? (10) : (0)))
		Next
	EndIf

	Return SetError($__LO_STATUS_PROCESSING_ERROR, 3, 0) ; Shape not found
EndFunc   ;==>_LOCalc_ShapeGetObjByName

; #FUNCTION# ====================================================================================================================
; Name ..........: _LOCalc_ShapeGetType
; Description ...: Return the Shape's Type corresponding to the constants $LOC_SHAPE_TYPE_*
; Syntax ........: _LOCalc_ShapeGetType(ByRef $oShape)
; Parameters ....: $oShape              - A Shape object returned by a previous _LOCalc_ShapeInsert, or _LOCalc_ShapeGetObjByName function.
; Return values .: Success: Integer
;                  @Error: 0, @Extended: 1, Return: Integer = Success. Shape is a Custom Shape Type. Returning appropriate Constant for shape type if successfully identified, else -1 if identification failed. See Remarks #1. See Constants, $LOC_SHAPE_TYPE_* as defined in LibreOfficeCalc_Constants.au3
;                  @Error: 0, @Extended: 2, Return: Integer = Success. Shape is a *_BASIC_CIRCLE_SEGMENT or *_BASIC_ARC Type Shape. Returning appropriate Constant, See Constants, $LOC_SHAPE_TYPE_* as defined in LibreOfficeCalc_Constants.au3
;                  @Error: 0, @Extended: 3, Return: Integer = Success. Shape is a *_LINE_CURVE or *_LINE_FREEFORM_LINE Type Shape. Returning $LOC_SHAPE_TYPE_LINE_CURVE Constant Value. See Remarks #2.
;                  @Error: 0, @Extended: 4, Return: Integer = Success. Shape is a *_LINE_CURVE_FILLED or *_LINE_FREEFORM_LINE_FILLED Type Shape. Returning $LOC_SHAPE_TYPE_LINE_CURVE_FILLED Constant Value. See Remarks #2.
;                  @Error: 0, @Extended: 5, Return: Integer = Success. Shape is a *_LINE_LINE Type Shape. Returning $LOC_SHAPE_TYPE_LINE_LINE Constant Value.
;                  @Error: 0, @Extended: 6, Return: Integer = Success. Shape is a *_LINE_POLYGON, *_LINE_POLYGON_45 or *_LINE_POLYGON_45_FILLED Type Shape. Returning $LOC_SHAPE_TYPE_LINE_POLYGON Constant Value. See Remarks #2.
;                  Failure: 0 and sets @Error and @Extended to non-zero.
;                  --Input Errors--
;                  @Error: 1, @Extended: 1 = $oShape not an Object.
;                  --Processing Errors--
;                  @Error: 3, @Extended: 1 = Failed to retrieve CustomShapeGeometry Array.
;                  @Error: 3, @Extended: 2 = Failed to retrieve CustomShapeGeometry "Type" value.
;                  @Error: 3, @Extended: 3 = Failed to determine CustomShape's type.
;                  @Error: 3, @Extended: 4 = Failed to identify what type of "com.sun.star.drawing.EllipseShape" called shape is.
;                  @Error: 3, @Extended: 5 = Called Shape is a unknown shape type.
; Author ........: donnyh13
; Modified ......:
; Remarks .......: #1 Some shapes are not implemented, or not fully implemented into LibreOffice for automation, consequently they do not have appropriate type names as of yet. Many have simply ambiguous names, such as "non-primitive".
;                  Because of this the following Custom shape types cannot be identified, and this function will return -1:
;                  - $LOC_SHAPE_TYPE_ARROWS_ARROW_CALLOUT_UP_RIGHT, known as "mso-spt100".
;                  - $LOC_SHAPE_TYPE_ARROWS_ARROW_CORNER_RIGHT, known as "non-primitive", should be "corner-right-arrow".
;                  - $LOC_SHAPE_TYPE_ARROWS_ARROW_RIGHT_OR_LEFT, known as "non-primitive", should be "right-left-arrow".
;                  - $LOC_SHAPE_TYPE_ARROWS_ARROW_S_SHAPED, known as "non-primitive", should be "s-sharped-arrow".
;                  - $LOC_SHAPE_TYPE_ARROWS_ARROW_SPLIT, known as "non-primitive", should be "split-arrow".
;                  - $LOC_SHAPE_TYPE_ARROWS_ARROW_STRIPED_RIGHT, known as "mso-spt100", should be "striped-right-arrow".
;                  - $LOC_SHAPE_TYPE_ARROWS_ARROW_UP_RIGHT, known as "mso-spt89", should be "up-right-arrow-callout".
;                  - $LOC_SHAPE_TYPE_ARROWS_ARROW_UP_RIGHT_DOWN, known as "mso-spt100", should be "up-right-down-arrow".
;                  - $LOC_SHAPE_TYPE_BASIC_CIRCLE_PIE, known as "mso-spt100", should be "circle-pie".
;                  - $LOC_SHAPE_TYPE_STARS_6_POINT, known as "non-primitive", should be "star6".
;                  - $LOC_SHAPE_TYPE_STARS_6_POINT_CONCAVE, known as "non-primitive", should be "concave-star6".
;                  - $LOC_SHAPE_TYPE_STARS_12_POINT, known as "non-primitive", should be "star12".
;                  - $LOC_SHAPE_TYPE_STARS_SIGNET, known as "non-primitive", should be "signet".
;                  - $LOC_SHAPE_TYPE_SYMBOL_CLOUD, known as "non-primitive", should be "cloud"?
;                  - $LOC_SHAPE_TYPE_SYMBOL_FLOWER, known as "non-primitive", should be "flower"?
;                  - $LOC_SHAPE_TYPE_SYMBOL_LIGHTNING, known as "non-primitive", should be "lightning".
;                  #2 The following Shapes implement the same type names, and are consequently indistinguishable:
;                  - $LOC_SHAPE_TYPE_BASIC_CIRCLE, $LOC_SHAPE_TYPE_BASIC_ELLIPSE (The Value of $LOC_SHAPE_TYPE_BASIC_CIRCLE is returned for either one.)
;                  - $LOC_SHAPE_TYPE_BASIC_SQUARE, $LOC_SHAPE_TYPE_BASIC_RECTANGLE (The Value of $LOC_SHAPE_TYPE_BASIC_SQUARE is returned for either one.)
;                  - $LOC_SHAPE_TYPE_BASIC_SQUARE_ROUNDED, $LOC_SHAPE_TYPE_BASIC_RECTANGLE_ROUNDED (The Value of $LOC_SHAPE_TYPE_BASIC_SQUARE_ROUNDED is returned for either one.)
;                  - $LOC_SHAPE_TYPE_LINE_CURVE, $LOC_SHAPE_TYPE_LINE_FREEFORM_LINE (The Value of $LOC_SHAPE_TYPE_LINE_CURVE is returned for either one.)
;                  - $LOC_SHAPE_TYPE_LINE_CURVE_FILLED, $LOC_SHAPE_TYPE_LINE_FREEFORM_LINE_FILLED (The Value of $LOC_SHAPE_TYPE_LINE_CURVE_FILLED is returned for either one.)
;                  - $LOC_SHAPE_TYPE_LINE_POLYGON, $LOC_SHAPE_TYPE_LINE_POLYGON_45, $LOC_SHAPE_TYPE_LINE_POLYGON_45_FILLED (The Value of $LOC_SHAPE_TYPE_LINE_POLYGON is returned for any of these.)
;                  The following Shapes have strange names that may change in the future, but currently are able to be identified:
;                  - $LOC_SHAPE_TYPE_STARS_DOORPLATE, known as, "mso-spt21", should be "doorplate"
;                  - $LOC_SHAPE_TYPE_SYMBOL_BEVEL_DIAMOND, known as, "col-502ad400", should be ??
;                  - $LOC_SHAPE_TYPE_SYMBOL_BEVEL_OCTAGON, known as, "col-60da8460", should be ??
; Related .......: _LOCalc_ShapesGetNames
; Link ..........:
; Example .......: Yes
; ===============================================================================================================================
Func _LOCalc_ShapeGetType(ByRef $oShape)
	Local $oCOM_ErrorHandler = ObjEvent("AutoIt.Error", __LOCalc_InternalComErrorHandler)
	#forceref $oCOM_ErrorHandler

	Local $atCusShapeGeo[0]
	Local Const $iCircleKind_CUT = 2 ; a circle with a cut connected by a line.
	Local Const $iCircleKind_ARC = 3 ; a circle with an open cut.
	Local $sType
	Local $iReturn

	If Not IsObj($oShape) Then Return SetError($__LO_STATUS_INPUT_ERROR, 1, 0)

	Switch $oShape.ShapeType()
		Case "com.sun.star.drawing.CustomShape"
			$atCusShapeGeo = $oShape.CustomShapeGeometry()
			If Not IsArray($atCusShapeGeo) Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 1, 0)

			For $i = 0 To UBound($atCusShapeGeo) - 1
				If ($atCusShapeGeo[$i].Name() = "Type") Then
					$sType = $atCusShapeGeo[$i].Value()
					If Not IsString($sType) Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 2, 0)

					ExitLoop
				EndIf

				Sleep((IsInt($i / $__LOCCONST_SLEEP_DIV)) ? (10) : (0))
			Next

			$iReturn = __LOCalc_Shape_GetCustomType($sType)
			If @error Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 3, 0)

			Return SetError($__LO_STATUS_SUCCESS, 1, $iReturn)

		Case "com.sun.star.drawing.EllipseShape"
			If ($oShape.CircleKind() = $iCircleKind_CUT) Then ; Circle Segment = CircleKind_CUT(2), Arc = CircleKind_ARC(3)

				Return SetError($__LO_STATUS_SUCCESS, 2, $LOC_SHAPE_TYPE_BASIC_CIRCLE_SEGMENT)

			ElseIf ($oShape.CircleKind() = $iCircleKind_ARC) Then

				Return SetError($__LO_STATUS_SUCCESS, 2, $LOC_SHAPE_TYPE_BASIC_ARC)

			Else

				Return SetError($__LO_STATUS_PROCESSING_ERROR, 4, 0)
			EndIf

		Case "com.sun.star.drawing.OpenBezierShape"
;~ $LOC_SHAPE_TYPE_LINE_CURVE ; No way to differentiate between these??
;~ $LOC_SHAPE_TYPE_LINE_FREEFORM_LINE

			Return SetError($__LO_STATUS_SUCCESS, 3, $LOC_SHAPE_TYPE_LINE_CURVE)

		Case "com.sun.star.drawing.ClosedBezierShape"
;~ $LOC_SHAPE_TYPE_LINE_CURVE_FILLED ; No way to differentiate between these??
;~ $LOC_SHAPE_TYPE_LINE_FREEFORM_LINE_FILLED

			Return SetError($__LO_STATUS_SUCCESS, 4, $LOC_SHAPE_TYPE_LINE_CURVE_FILLED)

		Case "com.sun.star.drawing.LineShape"

			Return SetError($__LO_STATUS_SUCCESS, 5, $LOC_SHAPE_TYPE_LINE_LINE)

		Case "com.sun.star.drawing.PolyPolygonShape"

			Return SetError($__LO_STATUS_SUCCESS, 6, $LOC_SHAPE_TYPE_LINE_POLYGON)
;~ $LOC_SHAPE_TYPE_LINE_POLYGON ; No way to differentiate between these??
;~ $LOC_SHAPE_TYPE_LINE_POLYGON_45
;~ $LOC_SHAPE_TYPE_LINE_POLYGON_45_FILLED

		Case Else

			Return SetError($__LO_STATUS_PROCESSING_ERROR, 5, 0) ; Unknown shape type.
	EndSwitch
EndFunc   ;==>_LOCalc_ShapeGetType

; #FUNCTION# ====================================================================================================================
; Name ..........: _LOCalc_ShapeInsert
; Description ...: Insert a shape into a Sheet.
; Syntax ........: _LOCalc_ShapeInsert(ByRef $oSheet, $iShapeType, $iWidth, $iHeight[, $iX = 0[, $iY = 0]])
; Parameters ....: $oSheet              - A Sheet object returned by a previous _LOCalc_SheetAdd, _LOCalc_SheetActive, _LOCalc_SheetCopy, or _LOCalc_SheetGetObjByName function.
;                  $iShapeType          - (0-122) The Type of shape to create. See remarks. See $LOC_SHAPE_TYPE_* as defined in LibreOfficeCalc_Constants.au3
;                  $iWidth              - The Shape's Width in Hundredths of a Millimeter (HMM). Note, for Lines, Width is the length of the line
;                  $iHeight             - The Shape's Height in Hundredths of a Millimeter (HMM). Note, for Lines, Height is the amount the line goes below the point of insertion.
;                  $iX                  - [optional] Default is 0. The X position from the insertion point, in Hundredths of a Millimeter (HMM).
;                  $iY                  - [optional] Default is 0. The Y position from the insertion point, in Hundredths of a Millimeter (HMM).
; Return values .: Success: Object
;                  @Error: 0, @Extended: 0, Return: Object = Success. The Shape was successfully inserted. Returning the Shape's Object.
;                  Failure: 0 and sets @Error and @Extended to non-zero.
;                  --Input Errors--
;                  @Error: 1, @Extended: 1 = $oSheet not an Object.
;                  @Error: 1, @Extended: 2 = $iShapeType not an Integer, less than 0 or greater than 122. See $LOC_SHAPE_TYPE_* as defined in LibreOfficeCalc_Constants.au3
;                  @Error: 1, @Extended: 3 = $iWidth not an Integer.
;                  @Error: 1, @Extended: 4 = $iHeight not an Integer.
;                  @Error: 1, @Extended: 5 = $iX not an Integer.
;                  @Error: 1, @Extended: 6 = $iY not an Integer.
;                  --Initialization Errors--
;                  @Error: 2, @Extended: 1 = Failed to create requested Shape.
; Author ........: donnyh13
; Modified ......:
; Remarks .......: Line Shapes, such as Curves etc., may not be smoothly curved. This is due to my lack of understanding of setting Point type settings. You will need to manually select the individual points and set the Point type in L.O. UI.
;                  Polygon and Polygon 45 degree are the same shape internally, one only allows you to draw the lines at 45 degree angles in L.O. UI.
;                  The following shapes are not implemented into LibreOffice as of L.O. Version 7.3.4.2 for automation, and thus will not work:
;                  - $LOC_SHAPE_TYPE_ARROWS_ARROW_S_SHAPED, $LOC_SHAPE_TYPE_ARROWS_ARROW_SPLIT, $LOC_SHAPE_TYPE_ARROWS_ARROW_RIGHT_OR_LEFT, $LOC_SHAPE_TYPE_ARROWS_ARROW_CORNER_RIGHT, $LOC_SHAPE_TYPE_ARROWS_ARROW_UP_RIGHT_DOWN, $LOC_SHAPE_TYPE_ARROWS_ARROW_CALLOUT_UP_RIGHT
;                  - $LOC_SHAPE_TYPE_BASIC_CIRCLE_PIE, $LOC_SHAPE_TYPE_BASIC_FRAME
;                  - $LOC_SHAPE_TYPE_STARS_6_POINT, $LOC_SHAPE_TYPE_STARS_12_POINT, $LOC_SHAPE_TYPE_STARS_SIGNET, $LOC_SHAPE_TYPE_STARS_6_POINT_CONCAVE
;                  - $LOC_SHAPE_TYPE_SYMBOL_CLOUD, $LOC_SHAPE_TYPE_SYMBOL_FLOWER, $LOC_SHAPE_TYPE_SYMBOL_PUZZLE, $LOC_SHAPE_TYPE_SYMBOL_BEVEL_OCTAGON, $LOC_SHAPE_TYPE_SYMBOL_BEVEL_DIAMOND
;                  Inserting any of the above shapes will still show successful, but the shape will be invisible, and could cause the document to crash.
;                  The following shape is visually different from the manually inserted one in L.O. 7.3.4.2:
;                  - $LOC_SHAPE_TYPE_SYMBOL_LIGHTNING
; Related .......: _LO_UnitConvert, _LOCalc_ShapeDelete, _LOCalc_ShapeGetObjByName
; Link ..........:
; Example .......: Yes
; ===============================================================================================================================
Func _LOCalc_ShapeInsert(ByRef $oSheet, $iShapeType, $iWidth, $iHeight, $iX = 0, $iY = 0)
	Local $oCOM_ErrorHandler = ObjEvent("AutoIt.Error", __LOCalc_InternalComErrorHandler)
	#forceref $oCOM_ErrorHandler

	Local $oShape

	If Not IsObj($oSheet) Then Return SetError($__LO_STATUS_INPUT_ERROR, 1, 0)
	If Not __LO_IntIsBetween($iShapeType, $LOC_SHAPE_TYPE_ARROWS_ARROW_4_WAY, $LOC_SHAPE_TYPE_SYMBOL_PUZZLE) Then Return SetError($__LO_STATUS_INPUT_ERROR, 2, 0)
	If Not IsInt($iWidth) Then Return SetError($__LO_STATUS_INPUT_ERROR, 3, 0)
	If Not IsInt($iHeight) Then Return SetError($__LO_STATUS_INPUT_ERROR, 4, 0)
	If Not IsInt($iX) Then Return SetError($__LO_STATUS_INPUT_ERROR, 5, 0)
	If Not IsInt($iY) Then Return SetError($__LO_STATUS_INPUT_ERROR, 6, 0)

	Switch $iShapeType
		Case $LOC_SHAPE_TYPE_ARROWS_ARROW_4_WAY To $LOC_SHAPE_TYPE_ARROWS_PENTAGON ; Create an Arrow Shape.
			$oShape = __LOCalc_Shape_CreateArrow($oSheet, $iWidth, $iHeight, $iX, $iY, $iShapeType)
			If @error Then Return SetError($__LO_STATUS_INIT_ERROR, 1, 0)

		Case $LOC_SHAPE_TYPE_BASIC_ARC To $LOC_SHAPE_TYPE_BASIC_TRIANGLE_RIGHT ; Create a Basic Shape.
			$oShape = __LOCalc_Shape_CreateBasic($oSheet, $iWidth, $iHeight, $iX, $iY, $iShapeType)
			If @error Then Return SetError($__LO_STATUS_INIT_ERROR, 1, 0)

		Case $LOC_SHAPE_TYPE_CALLOUT_CLOUD To $LOC_SHAPE_TYPE_CALLOUT_ROUND ; Create a Callout Shape.
			$oShape = __LOCalc_Shape_CreateCallout($oSheet, $iWidth, $iHeight, $iX, $iY, $iShapeType)
			If @error Then Return SetError($__LO_STATUS_INIT_ERROR, 1, 0)

		Case $LOC_SHAPE_TYPE_FLOWCHART_CARD To $LOC_SHAPE_TYPE_FLOWCHART_TERMINATOR ; Create a Flowchart Shape.
			$oShape = __LOCalc_Shape_CreateFlowchart($oSheet, $iWidth, $iHeight, $iX, $iY, $iShapeType)
			If @error Then Return SetError($__LO_STATUS_INIT_ERROR, 1, 0)

		Case $LOC_SHAPE_TYPE_LINE_CURVE To $LOC_SHAPE_TYPE_LINE_POLYGON_45_FILLED ; Create a Line Shape.
			$oShape = __LOCalc_Shape_CreateLine($oSheet, $iWidth, $iHeight, $iX, $iY, $iShapeType)
			If @error Then Return SetError($__LO_STATUS_INIT_ERROR, 1, 0)

		Case $LOC_SHAPE_TYPE_STARS_4_POINT To $LOC_SHAPE_TYPE_STARS_SIGNET ; Create a Star or Banner Shape.
			$oShape = __LOCalc_Shape_CreateStars($oSheet, $iWidth, $iHeight, $iX, $iY, $iShapeType)
			If @error Then Return SetError($__LO_STATUS_INIT_ERROR, 1, 0)

		Case $LOC_SHAPE_TYPE_SYMBOL_BEVEL_DIAMOND To $LOC_SHAPE_TYPE_SYMBOL_PUZZLE ; Create a Symbol Shape.
			$oShape = __LOCalc_Shape_CreateSymbol($oSheet, $iWidth, $iHeight, $iX, $iY, $iShapeType)
			If @error Then Return SetError($__LO_STATUS_INIT_ERROR, 1, 0)
	EndSwitch

	Return SetError($__LO_STATUS_SUCCESS, 0, $oShape)
EndFunc   ;==>_LOCalc_ShapeInsert

; #FUNCTION# ====================================================================================================================
; Name ..........: _LOCalc_ShapeLineArrowStyles
; Description ...: Set or Retrieve Shape Line Start and End Arrow Style settings.
; Syntax ........: _LOCalc_ShapeLineArrowStyles(ByRef $oShape[, $vStartStyle = Null[, $iStartWidth = Null[, $bStartCenter = Null[, $bSync = Null[, $vEndStyle = Null[, $iEndWidth = Null[, $bEndCenter = Null]]]]]]])
; Parameters ....: $oShape              - A Shape object returned by a previous _LOCalc_ShapeInsert, or _LOCalc_ShapeGetObjByName function.
;                  $vStartStyle         - [optional] (0-32, or String). Default is Null. The Arrow head to apply to the start of the line. Can be a Custom Arrowhead name, or one of the constants, $LOC_SHAPE_LINE_ARROW_TYPE_* as defined in LibreOfficeCalc_Constants.au3. See remarks.
;                  $iStartWidth         - [optional] (0-5004) Default is Null. The Width of the Starting Arrowhead, in Hundredths of a Millimeter (HMM).
;                  $bStartCenter        - [optional] Default is Null. If True, Places the center of the Start arrowhead on the endpoint of the line.
;                  $bSync               - [optional] Default is Null. If True, Synchronizes the Start Arrowhead settings with the end Arrowhead settings. See remarks.
;                  $vEndStyle           - [optional] (0-32, or String). Default is Null. The Arrow head to apply to the end of the line. Can be a Custom Arrowhead name, or one of the constants, $LOC_SHAPE_LINE_ARROW_TYPE_* as defined in LibreOfficeCalc_Constants.au3. See remarks.
;                  $iEndWidth           - [optional] (0-5004) Default is Null. The Width of the Ending Arrowhead, in Hundredths of a Millimeter (HMM).
;                  $bEndCenter          - [optional] Default is Null. If True, Places the center of the End arrowhead on the endpoint of the line.
; Return values .: Success: Integer or Array.
;                  @Error: 0, @Extended: 0, Return: 1 = Success. Settings have been successfully set.
;                  @Error: 0, @Extended: 1, Return: Array = Success. All optional parameters were called with Null, returning current settings in a 7 Element Array with values in order of function parameters.
;                  Failure: 0 and sets @Error and @Extended to non-zero.
;                  --Input Errors--
;                  @Error: 1, @Extended: 1 = $oShape not an Object.
;                  @Error: 1, @Extended: 2 = $vStartStyle not a String, and not an Integer.
;                  @Error: 1, @Extended: 3 = $vStartStyle is an Integer, but less than 0 or greater than 32. See constants $LOC_SHAPE_LINE_ARROW_TYPE_* as defined in LibreOfficeCalc_Constants.au3.
;                  @Error: 1, @Extended: 4 = $iStartWidth not an Integer, less than 0 or greater than 5004.
;                  @Error: 1, @Extended: 5 = $bStartCenter not a Boolean.
;                  @Error: 1, @Extended: 6 = $bSync not a Boolean.
;                  @Error: 1, @Extended: 7 = $vEndStyle not a String, and not an Integer.
;                  @Error: 1, @Extended: 8 = $vEndStyle is an Integer, but less than 0 or greater than 32. See constants $LOC_SHAPE_LINE_ARROW_TYPE_* as defined in LibreOfficeCalc_Constants.au3.
;                  @Error: 1, @Extended: 9 = $iEndWidth not an Integer, less than 0 or greater than 5004.
;                  @Error: 1, @Extended: 10 = $bEndCenter not a Boolean.
;                  --Processing Errors--
;                  @Error: 3, @Extended: 1 = Failed to convert Constant to Arrowhead name.
;                  --Property Setting Errors--
;                  @Error: 4, @Extended: ? = Some settings were not successfully set. Use BitAND to test @Extended for the following values:
;                  |                               1 = Error setting $vStartStyle
;                  |                               2 = Error setting $iStartWidth
;                  |                               4 = Error setting $bStartCenter
;                  |                               8 = Error setting $bSync
;                  |                               16 = Error setting $vEndStyle
;                  |                               32 = Error setting $iEndWidth
;                  |                               64 = Error setting $bEndCenter
; Author ........: donnyh13
; Modified ......:
; Remarks .......: LibreOffice has no setting for $bSync, so I have made a manual version of it in this function. It only accepts True, and must be called with True each time you want it to synchronize.
;                  When retrieving the current settings, $bSync will be a Boolean value of whether the Start Arrowhead settings are currently equal to the End Arrowhead setting values.
;                  Both $vStartStyle and $vEndStyle accept a String or an Integer because there is the possibility of a custom Arrowhead being available the user may want to use.
;                  When retrieving the current settings, both $vStartStyle and $vEndStyle could be either an Integer or a String. It will be a String if the current Arrowhead is a custom Arrowhead, else an Integer, corresponding to one of the constants, $LOC_SHAPE_LINE_ARROW_TYPE_* as defined in LibreOfficeCalc_Constants.au3.
;                  To retrieve the current value(s): Omit all optional parameters, or pass Null for each parameter.
;                  To skip parameters: Pass the Null keyword to any optional parameter.
; Related .......: _LOCalc_ShapeLineProperties, _LO_UnitConvert
; Link ..........:
; Example .......: Yes
; ===============================================================================================================================
Func _LOCalc_ShapeLineArrowStyles(ByRef $oShape, $vStartStyle = Null, $iStartWidth = Null, $bStartCenter = Null, $bSync = Null, $vEndStyle = Null, $iEndWidth = Null, $bEndCenter = Null)
	Local $oCOM_ErrorHandler = ObjEvent("AutoIt.Error", __LOCalc_InternalComErrorHandler)
	#forceref $oCOM_ErrorHandler

	Local $iError = 0
	Local $avArrow[7]
	Local $sStartStyle, $sEndStyle

	If Not IsObj($oShape) Then Return SetError($__LO_STATUS_INPUT_ERROR, 1, 0)

	If __LO_VarsAreNull($vStartStyle, $iStartWidth, $bStartCenter, $bSync, $vEndStyle, $iEndWidth, $bEndCenter) Then
		__LO_ArrayFill($avArrow, __LOCalc_ShapeArrowStyleName(Null, $oShape.LineStartName()), $oShape.LineStartWidth(), $oShape.LineStartCenter(), _
				((($oShape.LineStartName() = $oShape.LineEndName()) And ($oShape.LineStartWidth() = $oShape.LineEndWidth()) And ($oShape.LineStartCenter() = $oShape.LineEndCenter())) ? (True) : (False)), _ ; See if Start and End are the same.
				__LOCalc_ShapeArrowStyleName(Null, $oShape.LineEndName()), $oShape.LineEndWidth(), $oShape.LineEndCenter())

		Return SetError($__LO_STATUS_SUCCESS, 1, $avArrow)
	EndIf

	If ($vStartStyle <> Null) Then
		If Not IsString($vStartStyle) And Not IsInt($vStartStyle) Then Return SetError($__LO_STATUS_INPUT_ERROR, 2, 0)

		If IsInt($vStartStyle) Then
			If Not __LO_IntIsBetween($vStartStyle, $LOC_SHAPE_LINE_ARROW_TYPE_NONE, $LOC_SHAPE_LINE_ARROW_TYPE_CF_ZERO_MANY) Then Return SetError($__LO_STATUS_INPUT_ERROR, 3, 0)

			$sStartStyle = __LOCalc_ShapeArrowStyleName($vStartStyle)
			If @error Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 1, 0)

		Else
			$sStartStyle = $vStartStyle
		EndIf

		$oShape.LineStartName = $sStartStyle
		$iError = ($oShape.LineStartName() = $sStartStyle) ? ($iError) : (BitOR($iError, 1))
	EndIf

	If ($iStartWidth <> Null) Then
		If Not __LO_IntIsBetween($iStartWidth, 0, 5004) Then Return SetError($__LO_STATUS_INPUT_ERROR, 4, 0)

		$oShape.LineStartWidth = $iStartWidth
		$iError = (__LO_IntIsBetween($oShape.LineStartWidth(), $iStartWidth - 1, $iStartWidth + 1)) ? ($iError) : (BitOR($iError, 2))
	EndIf

	If ($bStartCenter <> Null) Then
		If Not IsBool($bStartCenter) Then Return SetError($__LO_STATUS_INPUT_ERROR, 5, 0)

		$oShape.LineStartCenter = $bStartCenter
		$iError = ($oShape.LineStartCenter() = $bStartCenter) ? ($iError) : (BitOR($iError, 4))
	EndIf

	If ($bSync <> Null) Then
		If Not IsBool($bSync) Then Return SetError($__LO_STATUS_INPUT_ERROR, 6, 0)

		If ($bSync = True) Then
			$oShape.LineEndName = $oShape.LineStartName()
			$oShape.LineEndWidth = $oShape.LineStartWidth()
			$oShape.LineEndCenter = $oShape.LineStartCenter()
			$iError = (($oShape.LineStartName() = $oShape.LineEndName()) And _
					($oShape.LineStartWidth() = $oShape.LineEndWidth()) And _
					($oShape.LineStartCenter() = $oShape.LineEndCenter())) ? ($iError) : (BitOR($iError, 8))
		EndIf
	EndIf

	If ($vEndStyle <> Null) Then
		If Not IsString($vEndStyle) And Not IsInt($vEndStyle) Then Return SetError($__LO_STATUS_INPUT_ERROR, 7, 0)

		If IsInt($vEndStyle) Then
			If Not __LO_IntIsBetween($vEndStyle, $LOC_SHAPE_LINE_ARROW_TYPE_NONE, $LOC_SHAPE_LINE_ARROW_TYPE_CF_ZERO_MANY) Then Return SetError($__LO_STATUS_INPUT_ERROR, 8, 0)

			$sEndStyle = __LOCalc_ShapeArrowStyleName($vEndStyle)
			If @error Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 1, 0)

		Else
			$sEndStyle = $vEndStyle
		EndIf

		$oShape.LineEndName = $sEndStyle
		$iError = ($oShape.LineEndName() = $sEndStyle) ? ($iError) : (BitOR($iError, 16))
	EndIf

	If ($iEndWidth <> Null) Then
		If Not __LO_IntIsBetween($iEndWidth, 0, 5004) Then Return SetError($__LO_STATUS_INPUT_ERROR, 9, 0)

		$oShape.LineEndWidth = $iEndWidth
		$iError = (__LO_IntIsBetween($oShape.LineEndWidth(), $iEndWidth - 1, $iEndWidth + 1)) ? ($iError) : (BitOR($iError, 32))
	EndIf

	If ($bEndCenter <> Null) Then
		If Not IsBool($bEndCenter) Then Return SetError($__LO_STATUS_INPUT_ERROR, 10, 0)

		$oShape.LineEndCenter = $bEndCenter
		$iError = ($oShape.LineEndCenter() = $bEndCenter) ? ($iError) : (BitOR($iError, 64))
	EndIf

	Return ($iError > 0) ? (SetError($__LO_STATUS_PROP_SETTING_ERROR, $iError, 0)) : (SetError($__LO_STATUS_SUCCESS, 0, 1))
EndFunc   ;==>_LOCalc_ShapeLineArrowStyles

; #FUNCTION# ====================================================================================================================
; Name ..........: _LOCalc_ShapeLineProperties
; Description ...: Set or Retrieve Shape Line settings.
; Syntax ........: _LOCalc_ShapeLineProperties(ByRef $oShape[, $vStyle = Null[, $iColor = Null[, $iWidth = Null[, $iTransparency = Null[, $iCornerStyle = Null[, $iCapStyle = Null]]]]]])
; Parameters ....: $oShape              - A Shape object returned by a previous _LOCalc_ShapeInsert, or _LOCalc_ShapeGetObjByName function.
;                  $vStyle              - [optional] (0-31, or String). Default is Null. The Line Style to use. Can be a Custom Line Style name, or one of the constants, $LOC_SHAPE_LINE_STYLE_* as defined in LibreOfficeCalc_Constants.au3. See remarks.
;                  $iColor              - [optional] (0-16777215) Default is Null. The Line color, as a RGB Color Integer. Can be a custom value, or one of the constants, $LO_COLOR_* as defined in LibreOffice_Constants.au3.
;                  $iWidth              - [optional] (0-5004) Default is Null. The line Width, set in Hundredths of a Millimeter (HMM).
;                  $iTransparency       - [optional] (0-100) Default is Null. The Line transparency percentage. 100% = fully transparent.
;                  $iCornerStyle        - [optional] (0, 2-4) Default is Null. The Line Corner Style. See Constants $LOC_SHAPE_LINE_JOINT_* as defined in LibreOfficeCalc_Constants.au3
;                  $iCapStyle           - [optional] (0-2) Default is Null. The Line Cap Style. See Constants $LOC_SHAPE_LINE_CAP_* as defined in LibreOfficeCalc_Constants.au3
; Return values .: Success: Integer or Array.
;                  @Error: 0, @Extended: 0, Return: 1 = Success. Settings have been successfully set.
;                  @Error: 0, @Extended: 1, Return: Array = Success. All optional parameters were called with Null, returning current settings in a 6 Element Array with values in order of function parameters.
;                  Failure: 0 and sets @Error and @Extended to non-zero.
;                  --Input Errors--
;                  @Error: 1, @Extended: 1 = $oShape not an Object.
;                  @Error: 1, @Extended: 2 = $vStyle not a String, and not an Integer.
;                  @Error: 1, @Extended: 3 = $vStyle is an Integer, but less than 0 or greater than 31. See constants $LOC_SHAPE_LINE_STYLE_* as defined in LibreOfficeCalc_Constants.au3.
;                  @Error: 1, @Extended: 4 = $iColor not an Integer, less than 0 or greater than 16777215.
;                  @Error: 1, @Extended: 5 = $iWidth not an Integer, less than 0 or greater than 5004.
;                  @Error: 1, @Extended: 6 = $iTransparency not an Integer, less than 0 or greater than 100.
;                  @Error: 1, @Extended: 7 = $iCornerStyle not an Integer, not equal to 0, equal to 1, not equal to 2 or greater than 4. See Constants $LOC_SHAPE_LINE_JOINT_* as defined in LibreOfficeCalc_Constants.au3
;                  @Error: 1, @Extended: 8 = $iCapStyle is an Integer, but less than 0 or greater than 2. See constants $LOC_SHAPE_LINE_CAP_* as defined in LibreOfficeCalc_Constants.au3.
;                  --Processing Errors--
;                  @Error: 3, @Extended: 1 = Failed to convert Constant to Line Style name.
;                  --Property Setting Errors--
;                  @Error: 4, @Extended: ? = Some settings were not successfully set. Use BitAND to test @Extended for the following values:
;                  |                               1 = Error setting $vStyle
;                  |                               2 = Error setting $iColor
;                  |                               4 = Error setting $iWidth
;                  |                               8 = Error setting $iTransparency
;                  |                               16 = Error setting $iCornerStyle
;                  |                               32 = Error setting $iCapStyle
; Author ........: donnyh13
; Modified ......:
; Remarks .......: $vStyle accepts a String or an Integer because there is the possibility of a custom Line Style being available that the user may want to use.
;                  When retrieving the current settings, $vStyle could be either an Integer or a String. It will be a String if the current Line Style is a custom Line Style, else an Integer, corresponding to one of the constants, $LOC_SHAPE_LINE_STYLE_* as defined in LibreOfficeCalc_Constants.au3.
;                  To retrieve the current value(s): Omit all optional parameters, or pass Null for each parameter.
;                  To skip parameters: Pass the Null keyword to any optional parameter.
; Related .......: _LOCalc_ShapeLineArrowStyles, _LO_ConvertColorFromLong, _LO_ConvertColorToLong, _LO_UnitConvert
; Link ..........:
; Example .......: Yes
; ===============================================================================================================================
Func _LOCalc_ShapeLineProperties(ByRef $oShape, $vStyle = Null, $iColor = Null, $iWidth = Null, $iTransparency = Null, $iCornerStyle = Null, $iCapStyle = Null)
	Local $oCOM_ErrorHandler = ObjEvent("AutoIt.Error", __LOCalc_InternalComErrorHandler)
	#forceref $oCOM_ErrorHandler

	Local $iError = 0
	Local Const $__LOC_SHAPE_LINE_STYLE_NONE = 0, $__LOC_SHAPE_LINE_STYLE_SOLID = 1, $__LOC_SHAPE_LINE_STYLE_DASH = 2
	Local $avLine[6]
	Local $sStyle
	Local $vReturn

	If Not IsObj($oShape) Then Return SetError($__LO_STATUS_INPUT_ERROR, 1, 0)

	If __LO_VarsAreNull($vStyle, $iColor, $iWidth, $iTransparency, $iCornerStyle, $iCapStyle) Then
		Switch $oShape.LineStyle()
			Case $__LOC_SHAPE_LINE_STYLE_NONE
				$vReturn = $LOC_SHAPE_LINE_STYLE_NONE

			Case $__LOC_SHAPE_LINE_STYLE_SOLID
				$vReturn = $LOC_SHAPE_LINE_STYLE_CONTINUOUS

			Case $__LOC_SHAPE_LINE_STYLE_DASH
				$vReturn = __LOCalc_ShapeLineStyleName(Null, $oShape.LineDashName())
				If @error Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 1, 0)
		EndSwitch

		__LO_ArrayFill($avLine, $vReturn, $oShape.LineColor(), $oShape.LineWidth(), $oShape.LineTransparence(), $oShape.LineJoint(), $oShape.LineCap())

		Return SetError($__LO_STATUS_SUCCESS, 1, $avLine)
	EndIf

	If ($vStyle <> Null) Then
		If Not IsString($vStyle) And Not IsInt($vStyle) Then Return SetError($__LO_STATUS_INPUT_ERROR, 2, 0)

		If IsInt($vStyle) Then
			If Not __LO_IntIsBetween($vStyle, $LOC_SHAPE_LINE_STYLE_NONE, $LOC_SHAPE_LINE_STYLE_LINE_WITH_FINE_DOTS) Then Return SetError($__LO_STATUS_INPUT_ERROR, 3, 0)

			Switch $vStyle
				Case $LOC_SHAPE_LINE_STYLE_NONE
					$oShape.LineStyle = $__LOC_SHAPE_LINE_STYLE_NONE
					$iError = ($oShape.LineStyle() = $__LOC_SHAPE_LINE_STYLE_NONE) ? ($iError) : (BitOR($iError, 1))

				Case $LOC_SHAPE_LINE_STYLE_CONTINUOUS
					$oShape.LineStyle = $__LOC_SHAPE_LINE_STYLE_SOLID
					$iError = ($oShape.LineStyle() = $__LOC_SHAPE_LINE_STYLE_SOLID) ? ($iError) : (BitOR($iError, 1))

				Case Else
					$sStyle = __LOCalc_ShapeLineStyleName($vStyle)
					If @error Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 1, 0)

					$oShape.LineStyle = $__LOC_SHAPE_LINE_STYLE_DASH
					$oShape.LineDashName = $sStyle
					$iError = ($oShape.LineDashName() = $sStyle) ? ($iError) : (BitOR($iError, 1))
			EndSwitch

		Else
			$sStyle = $vStyle
			$oShape.LineDashName = $sStyle
			$iError = ($oShape.LineDashName() = $sStyle) ? ($iError) : (BitOR($iError, 1))
		EndIf
	EndIf

	If ($iColor <> Null) Then
		If Not __LO_IntIsBetween($iColor, $LO_COLOR_BLACK, $LO_COLOR_WHITE) Then Return SetError($__LO_STATUS_INPUT_ERROR, 4, 0)

		$oShape.LineColor = $iColor
		$iError = ($oShape.LineColor() = $iColor) ? ($iError) : (BitOR($iError, 2))
	EndIf

	If ($iWidth <> Null) Then
		If Not __LO_IntIsBetween($iWidth, 0, 5004) Then Return SetError($__LO_STATUS_INPUT_ERROR, 5, 0)

		$oShape.LineWidth = $iWidth
		$iError = (__LO_IntIsBetween($oShape.LineWidth(), $iWidth - 1, $iWidth + 1)) ? ($iError) : (BitOR($iError, 4))
	EndIf

	If ($iTransparency <> Null) Then
		If Not __LO_IntIsBetween($iTransparency, 0, 100) Then Return SetError($__LO_STATUS_INPUT_ERROR, 6, 0)

		$oShape.LineTransparence = $iTransparency
		$iError = ($oShape.LineTransparence() = $iTransparency) ? ($iError) : (BitOR($iError, 8))
	EndIf

	If ($iCornerStyle <> Null) Then
		If Not __LO_IntIsBetween($iCornerStyle, $LOC_SHAPE_LINE_JOINT_NONE, $LOC_SHAPE_LINE_JOINT_ROUND, $LOC_SHAPE_LINE_JOINT_MIDDLE) Then Return SetError($__LO_STATUS_INPUT_ERROR, 7, 0)

		$oShape.LineJoint = $iCornerStyle
		$iError = ($oShape.LineJoint() = $iCornerStyle) ? ($iError) : (BitOR($iError, 16))
	EndIf

	If ($iCapStyle <> Null) Then
		If Not __LO_IntIsBetween($iCapStyle, $LOC_SHAPE_LINE_CAP_FLAT, $LOC_SHAPE_LINE_CAP_SQUARE) Then Return SetError($__LO_STATUS_INPUT_ERROR, 8, 0)

		$oShape.LineCap = $iCapStyle
		$iError = ($oShape.LineCap() = $iCapStyle) ? ($iError) : (BitOR($iError, 32))
	EndIf

	Return ($iError > 0) ? (SetError($__LO_STATUS_PROP_SETTING_ERROR, $iError, 0)) : (SetError($__LO_STATUS_SUCCESS, 0, 1))
EndFunc   ;==>_LOCalc_ShapeLineProperties

; #FUNCTION# ====================================================================================================================
; Name ..........: _LOCalc_ShapeName
; Description ...: Set or Retrieve a Shape's Name.
; Syntax ........: _LOCalc_ShapeName(ByRef $oShape[, $sName = Null])
; Parameters ....: $oShape              - A Shape object returned by a previous _LOCalc_ShapeInsert, or _LOCalc_ShapeGetObjByName function.
;                  $sName               - [optional] Default is Null. The new Name for the Shape.
; Return values .: Success: 1 or String
;                  @Error: 0, @Extended: 0, Return: 1 = Success. Shape's name was successfully set.
;                  @Error: 0, @Extended: 1, Return: String = Success. All optional parameters were called with Null, returning the Shape's current name.
;                  Failure: 0 and sets @Error and @Extended to non-zero.
;                  --Input Errors--
;                  @Error: 1, @Extended: 1 = $oShape not an Object.
;                  @Error: 1, @Extended: 2 = $sName not a String.
;                  @Error: 1, @Extended: 3 = Sheet already contains a Shape with the same name as called in $sName.
;                  --Processing Errors--
;                  @Error: 3, @Extended: 1 = Failed to retrieve Shape's current name.
;                  @Error: 3, @Extended: 2 = Failed to retrieve parent DrawPage Object.
;                  @Error: 3, @Extended: 3 = Failed to retrieve parent Document Object.
;                  @Error: 3, @Extended: 4 = Retrieved Document Object isn't the expected type of Object.
;                  @Error: 3, @Extended: 5 = Failed to retrieve Sheet Object.
;                  @Error: 3, @Extended: 6 = Failed to identify parent Sheet.
;                  --Property Setting Errors--
;                  @Error: 4, @Extended: ? = Some settings were not successfully set. Use BitAND to test @Extended for the following values:
;                  |                               1 = Error setting $sName
; Author ........: donnyh13
; Modified ......:
; Remarks .......: To retrieve the current value(s): Omit all optional parameters, or pass Null for each parameter.
; Related .......: _LOCalc_ShapeExists
; Link ..........:
; Example .......: Yes
; ===============================================================================================================================
Func _LOCalc_ShapeName(ByRef $oShape, $sName = Null)
	Local $oCOM_ErrorHandler = ObjEvent("AutoIt.Error", __LOCalc_InternalComErrorHandler)
	#forceref $oCOM_ErrorHandler

	Local $oDrawPage, $oDoc, $oSheet, $oParentSheet
	Local $iError = 0
	Local $sCurName

	If Not IsObj($oShape) Then Return SetError($__LO_STATUS_INPUT_ERROR, 1, 0)

	If __LO_VarsAreNull($sName) Then
		$sCurName = $oShape.Name()
		If Not IsString($sCurName) Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 1, 0)

		Return SetError($__LO_STATUS_SUCCESS, 1, $sCurName)
	EndIf

	If Not IsString($sName) Then Return SetError($__LO_STATUS_INPUT_ERROR, 2, 0)

	$oDrawPage = $oShape.getParent() ; Identify the parent document. Also need to identify parent sheet. Obtain the draw page Object, and then cycle through the sheets in the doc till I find the same draw page Object to identify the parent sheet.
	If Not IsObj($oDrawPage) Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 2, 0)

	$oDoc = $oDrawPage.Forms.getParent()
	If Not IsObj($oDoc) Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 3, 0)
	If Not $oDoc.supportsService("com.sun.star.sheet.SpreadsheetDocument") Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 4, 0)

	For $i = 0 To $oDoc.Sheets.getCount() - 1
		$oSheet = $oDoc.Sheets.getByIndex($i)
		If Not IsObj($oSheet) Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 5, 0)

		If ($oDrawPage = $oSheet.DrawPage()) Then ; This sheet contains the same draw page Object, so it is the parent Sheet.
			$oParentSheet = $oSheet
			ExitLoop
		EndIf
	Next

	If Not IsObj($oParentSheet) Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 6, 0)

	If _LOCalc_ShapeExists($oParentSheet, $sName) Then Return SetError($__LO_STATUS_INPUT_ERROR, 3, 0)

	$oShape.Name = $sName
	$iError = ($oShape.Name() = $sName) ? ($iError) : (BitOR($iError, 1))

	Return ($iError > 0) ? (SetError($__LO_STATUS_PROP_SETTING_ERROR, $iError, 0)) : (SetError($__LO_STATUS_SUCCESS, 0, 1))
EndFunc   ;==>_LOCalc_ShapeName

; #FUNCTION# ====================================================================================================================
; Name ..........: _LOCalc_ShapePointsAdd
; Description ...: Add a Position Point to Shape.
; Syntax ........: _LOCalc_ShapePointsAdd(ByRef $oShape, $iPoint, $iX, $iY[, $iPointType = $LOC_SHAPE_POINT_TYPE_NORMAL[, $bIsCurve = False]])
; Parameters ....: $oShape              - A Shape object returned by a previous _LOCalc_ShapeInsert, or _LOCalc_ShapeGetObjByName function. See remarks.
;                  $iPoint              - The Point to insert the new point AFTER. 0 means insert at the beginning.
;                  $iX                  - The X coordinate value, set in Hundredths of a Millimeter (HMM).
;                  $iY                  - The Y coordinate value, set in Hundredths of a Millimeter (HMM).
;                  $iPointType          - [optional] (0, 1, 3) Default is $LOC_SHAPE_POINT_TYPE_NORMAL. The Type of Point this new Point is. See Remarks. See constants $LOC_SHAPE_POINT_TYPE_* as defined in LibreOfficeCalc_Constants.au3
;                  $bIsCurve            - [optional] Default is False. If True, the Normal Point is a Curve. See remarks.
; Return values .: Success: 1
;                  @Error: 0, @Extended: 0, Return: 1 = Success. New Position Point was successfully added to the Shape.
;                  Failure: 0 and sets @Error and @Extended to non-zero.
;                  --Input Errors--
;                  @Error: 1, @Extended: 1 = $oShape not an Object.
;                  @Error: 1, @Extended: 2 = $oShape does not have property "PolyPolygonBezier", and consequently does not have Position Points that can be modified.
;                  @Error: 1, @Extended: 3 = $iPoint not an Integer, less than 0 or greater than number of points in the shape.
;                  @Error: 1, @Extended: 4 = $iX not an Integer.
;                  @Error: 1, @Extended: 5 = $iY not an Integer
;                  @Error: 1, @Extended: 6 = $iPointType not an Integer, less than 0 or greater than 3, or equal to 2. See constants $LOC_SHAPE_POINT_TYPE_* as defined in LibreOfficeCalc_Constants.au3
;                  @Error: 1, @Extended: 7 = $bIsCurve not a Boolean.
;                  @Error: 1, @Extended: 8 = First or Last Points in a shape can only be a "Normal" type point.
;                  --Initialization Errors--
;                  @Error: 2, @Extended: 1 = Failed to Create a new Position Point Structure.
;                  @Error: 2, @Extended: 2 = Failed to Create a new Position Point Structure for the First Control Point.
;                  @Error: 2, @Extended: 3 = Failed to Create a new Position Point Structure for the Second Control Point.
;                  @Error: 2, @Extended: 4 = Failed to Create a new Position Point Structure for the Third Control Point.
;                  @Error: 2, @Extended: 5 = Failed to Create a new Position Point Structure for the Fourth Control Point.
;                  --Processing Errors--
;                  @Error: 3, @Extended: 1 = Failed to Retrieve Array of Point Type Flags.
;                  @Error: 3, @Extended: 2 = Failed to Retrieve Array of Points.
;                  @Error: 3, @Extended: 3 = Failed to identify the requested Array element.
;                  @Error: 3, @Extended: 4 = Failed to identify the next normal Point in the Array of Points.
;                  @Error: 3, @Extended: 5 = Failed to Retrieve PolyPolygonBezier Structure.
; Author ........: donnyh13
; Modified ......:
; Remarks .......: Only $LOC_SHAPE_TYPE_LINE_* type shapes have Points that can be added to, removed, or modified.
;                  This is a homemade function as LibreOffice doesn't offer an easy way for adding points to a shape. Consequently this will not produce similar results as when working with LibreOffice manually, and may wreck your shape's shape. Use with caution.
;                  For an unknown reason, I am unable to insert "SMOOTH" Points, and consequently, any smooth Points are reverted back to "Normal" points, but still having their Smooth control points upon insertion that were already present in the shape. If you call a new point with "SMOOTH" type, it will be, for now, replaced with "Symmetrical".
;                  The first and last points in a shape can only be a "Normal" Point Type. The last point cannot be Curved, but the first can be.
;                  Calling any Smooth or Symmetrical point types with $bIsCurve = True, will be ignored, as with the last point in a shape, as they are already a curve, or not supported in the case of the last point.
; Related .......: _LOCalc_ShapePointsModify, _LOCalc_ShapePointsRemove, _LOCalc_ShapePointsGetCount, _LO_UnitConvert
; Link ..........:
; Example .......: Yes
; ===============================================================================================================================
Func _LOCalc_ShapePointsAdd(ByRef $oShape, $iPoint, $iX, $iY, $iPointType = $LOC_SHAPE_POINT_TYPE_NORMAL, $bIsCurve = False)
	Local $oCOM_ErrorHandler = ObjEvent("AutoIt.Error", __LOCalc_InternalComErrorHandler)
	#forceref $oCOM_ErrorHandler

	Local $tPoint, $tPolyCoords, $tControlPoint1, $tControlPoint2, $tControlPoint3, $tControlPoint4
	Local $iCount = 0, $iArrayElement, $iNextArrayElement, $iOffset = 0, $iForOffset = 0, $iReDimCount, $iSymmetricalPointXValue, $iSymmetricalPointYValue
	Local $aiFlags[0]
	Local $atPoints[0]
	Local $avArray[0], $avArray2[0]

	If Not IsObj($oShape) Then Return SetError($__LO_STATUS_INPUT_ERROR, 1, 0)
	If Not ($oShape.getPropertySetInfo().hasPropertyByName("PolyPolygonBezier")) Then Return SetError($__LO_STATUS_INPUT_ERROR, 2, 0)
	If Not __LO_IntIsBetween($iPoint, 0, _LOCalc_ShapePointsGetCount($oShape)) Then Return SetError($__LO_STATUS_INPUT_ERROR, 3, 0) ; Error if point called is not between 0 or number of points.
	If Not IsInt($iX) Then Return SetError($__LO_STATUS_INPUT_ERROR, 4, 0)
	If Not IsInt($iY) Then Return SetError($__LO_STATUS_INPUT_ERROR, 5, 0)
	If Not __LO_IntIsBetween($iPointType, $LOC_SHAPE_POINT_TYPE_NORMAL, $LOC_SHAPE_POINT_TYPE_SYMMETRIC, $LOC_SHAPE_POINT_TYPE_CONTROL) Then Return SetError($__LO_STATUS_INPUT_ERROR, 6, 0)
	If Not IsBool($bIsCurve) Then Return SetError($__LO_STATUS_INPUT_ERROR, 7, 0)

	; Temporary -- Smooth cannot be set, change it to Symmetrical -- Need to find a way to make work.
	If ($iPointType = $LOC_SHAPE_POINT_TYPE_SMOOTH) Then $iPointType = $LOC_SHAPE_POINT_TYPE_SYMMETRIC

	$tPoint = __LOCalc_CreatePoint($iX, $iY)
	If @error Then Return SetError($__LO_STATUS_INIT_ERROR, 1, 0)

	$aiFlags = $oShape.PolyPolygonBezier.Flags()[0]
	If Not IsArray($aiFlags) Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 1, 0)

	$atPoints = $oShape.PolyPolygonBezier.Coordinates()[0]
	If Not IsArray($atPoints) Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 2, 0)

	If ($iPoint = 0) Then
		$iArrayElement = -1

	Else
		; Identify the Array element to add the point after.
		For $i = 0 To UBound($aiFlags) - 1
			If ($aiFlags[$i] <> $LOC_SHAPE_POINT_TYPE_CONTROL) Then $iCount += 1 ; Skip any points that are Control Points, as they aren't actual points used for drawing the shape.

			If ($iCount = $iPoint) Then
				$iArrayElement = $i
				ExitLoop
			EndIf

			Sleep((IsInt($i / $__LOCCONST_SLEEP_DIV)) ? (10) : (0))
		Next
	EndIf

	If Not IsInt($iArrayElement) Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 3, 0)

	If ($iArrayElement = -1) Then ; Insertion will be at the beginning of the Points.

		If ($iPointType <> $LOC_SHAPE_POINT_TYPE_NORMAL) Then Return SetError($__LO_STATUS_INPUT_ERROR, 8, 0) ; First Point in a shape can only be a "Normal" type Point.

		If ($bIsCurve = True) Then ; Point is a curve.

			ReDim $avArray[UBound($atPoints) + 3]
			ReDim $avArray2[UBound($aiFlags) + 3]
			; Make the control Point's Coordinates the new Point's Coordinates, plus half the difference between this new point and the next point, which will be the first element in the Points array.
			$tControlPoint1 = __LOCalc_CreatePoint(Int(($iX + (($atPoints[0]).X() - $iX) * .5)), Int(($iY + (($atPoints[0]).Y() - $iY) * .5)))
			If @error Then Return SetError($__LO_STATUS_INIT_ERROR, 2, 0)

			; Make the next control Point's Coordinates the Next Point's Coordinates, minus half the difference between this new point and the next point, which will be the first element in the Points array.
			$tControlPoint2 = __LOCalc_CreatePoint(Int($atPoints[0].X() - (($atPoints[0].X() - $iX) * .5)), Int($atPoints[0].Y() - (($atPoints[0].Y() - $iY) * .5)))
			If @error Then Return SetError($__LO_STATUS_INIT_ERROR, 3, 0)

			$avArray[0] = $tPoint ; Place the new point at the beginning of the array.
			$avArray2[0] = $iPointType ; Place the new point's Type at the beginning of the array.
			$avArray[1] = $tControlPoint1 ; Place the two new Control Points next in the Array.
			$avArray2[1] = $LOC_SHAPE_POINT_TYPE_CONTROL ; Place the two new Control Point's types next in the Array. Both are "Control" points.
			$avArray[2] = $tControlPoint2
			$avArray2[2] = $LOC_SHAPE_POINT_TYPE_CONTROL

			For $i = 3 To UBound($avArray) - 1
				$avArray[$i] = $atPoints[$i - 3] ; Add the rest of the points to the array.
				$avArray2[$i] = $aiFlags[$i - 3] ; Add the rest of the point's types to the array.

				Sleep((IsInt($i / $__LOCCONST_SLEEP_DIV)) ? (10) : (0))
			Next

			$atPoints = $avArray
			$aiFlags = $avArray2

		Else ; Point is a regular point.
			ReDim $avArray[UBound($atPoints) + 1]
			ReDim $avArray2[UBound($aiFlags) + 1]

			$avArray[0] = $tPoint ; Place the new point at the beginning of the array.
			$avArray2[0] = $iPointType ; Place the new point's Type at the beginning of the array.

			For $i = 1 To UBound($avArray) - 1
				$avArray[$i] = $atPoints[$i - 1] ; Add the rest of the points to the array.
				$avArray2[$i] = $aiFlags[$i - 1] ; Add the rest of the point's types to the array.

				Sleep((IsInt($i / $__LOCCONST_SLEEP_DIV)) ? (10) : (0))
			Next

			$atPoints = $avArray
			$aiFlags = $avArray2
		EndIf

	ElseIf ($iArrayElement = (UBound($aiFlags) - 1)) Then ; Insertion will be at the end of the Points.
		If ($iPointType <> $LOC_SHAPE_POINT_TYPE_NORMAL) Then Return SetError($__LO_STATUS_INPUT_ERROR, 8, 0) ; Last Point in a shape can only be a "Normal" type Point.

		ReDim $avArray[UBound($atPoints) + 1]
		ReDim $avArray2[UBound($aiFlags) + 1]

		For $i = 0 To UBound($atPoints) - 1
			$avArray[$i] = $atPoints[$i] ; Add the rest of the points to the array.
			$avArray2[$i] = $aiFlags[$i] ; Add the rest of the point's types to the array.

			Sleep((IsInt($i / $__LOCCONST_SLEEP_DIV)) ? (10) : (0))
		Next

		$avArray[$i] = $tPoint ; Place the new point at the end of the array.
		$avArray2[$i] = $iPointType ; Place the new point's Type at the end of the array.

		$atPoints = $avArray
		$aiFlags = $avArray2

	Else ; Insertion is in the middle.
		For $i = ($iArrayElement + 1) To UBound($aiFlags) - 1 ; Locate the next non-Control Point in the Array for later use.
			If ($aiFlags[$i] <> $LOC_SHAPE_POINT_TYPE_CONTROL) Then
				$iNextArrayElement = $i
				ExitLoop
			EndIf

			Sleep((IsInt($i / $__LOCCONST_SLEEP_DIV)) ? (10) : (0))
		Next

		If Not IsInt($iNextArrayElement) Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 4, 0)

		If ($iPointType <> $LOC_SHAPE_POINT_TYPE_NORMAL) Then ; Point Type is a curve of some form. Create four control points.

			; Check if the point I am placing the new point after is a normal point or not. If the Point Type after this point is a Control point,
			; the point I am inserting after is not a regular point.
			If ($aiFlags[$iArrayElement + 1] <> $LOC_SHAPE_POINT_TYPE_CONTROL) Then
				$tControlPoint1 = __LOCalc_CreatePoint($atPoints[$iArrayElement].X(), $atPoints[$iArrayElement].Y()) ; If the point I am inserting after is normal, the control point has the same coordinates.
				If @error Then Return SetError($__LO_STATUS_INIT_ERROR, 2, 0)

			Else
				$tControlPoint1 = $atPoints[$iArrayElement + 1] ; Copy the existing Control point.
			EndIf

			; Pick the lowest X value difference between previous point and New point and Next point and New Point.
			$iSymmetricalPointXValue = ((($iX - $atPoints[$iArrayElement].X()) * .5) < (($atPoints[$iNextArrayElement].X() - $iX) * .5)) ? Int((($iX - $atPoints[$iArrayElement].X()) * .5)) : Int(($atPoints[$iNextArrayElement].X() - $iX) * .5)
			$iSymmetricalPointYValue = (((($iY - $atPoints[$iArrayElement].Y()) * .5)) < (($atPoints[$iNextArrayElement].Y() - $iY) * .5)) ? Int((($iY - $atPoints[$iArrayElement].Y()) * .5)) : Int((($atPoints[$iNextArrayElement].Y() - $iY) * .5))

			; Make the Second control Point's Coordinates the New Point's Coordinates, minus $iSymmetricalPointXValue and $iSymmetricalPointYValue
			$tControlPoint2 = __LOCalc_CreatePoint(($iX - $iSymmetricalPointXValue), ($iY - $iSymmetricalPointYValue))
			If @error Then Return SetError($__LO_STATUS_INIT_ERROR, 3, 0)

			; Make the Third control Point's Coordinates the New Point's Coordinates, plus $iSymmetricalPointXValue and $iSymmetricalPointYValue
			$tControlPoint3 = __LOCalc_CreatePoint(($iX + $iSymmetricalPointXValue), ($iY + ($iSymmetricalPointYValue)))
			If @error Then Return SetError($__LO_STATUS_INIT_ERROR, 4, 0)

			; Check if the second point after the point I am placing the new point after is a normal point or not. If the second Point Type after this point is a Control point, copy it.
			If ($iArrayElement + 2 < $iNextArrayElement) And ($aiFlags[$iArrayElement + 2] = $LOC_SHAPE_POINT_TYPE_CONTROL) Then
				$tControlPoint4 = $atPoints[$iArrayElement + 2]

			Else
				; Make the Fourth control Point's Coordinates the Next Point's Coordinates, minus $iSymmetricalPointXValue and $iSymmetricalPointYValue
				$tControlPoint4 = __LOCalc_CreatePoint(($atPoints[$iNextArrayElement].X() - $iSymmetricalPointXValue), ($atPoints[$iNextArrayElement].Y() - $iSymmetricalPointYValue))
				If @error Then Return SetError($__LO_STATUS_INIT_ERROR, 5, 0)
			EndIf

			$iOffset = 0
			$iForOffset = 0
			$iReDimCount = 3
			; If point after the point I am inserting the new point after is a control point, don't add one to my Redim Count variable, as the element will be replaced. Else I need to add a
			; new element to the array for it.
			$iReDimCount += ($aiFlags[$iArrayElement + 1] = $LOC_SHAPE_POINT_TYPE_CONTROL) ? (0) : (1)
			$iReDimCount += (($iArrayElement + 2 < $iNextArrayElement) And ($aiFlags[$iArrayElement + 2] = $LOC_SHAPE_POINT_TYPE_CONTROL)) ? (0) : (1)

			ReDim $avArray[UBound($atPoints) + $iReDimCount]
			ReDim $avArray2[UBound($aiFlags) + $iReDimCount]
			$iReDimCount = 0

			For $i = 0 To UBound($atPoints) - 1
				If ($iOffset = 0) Then
					$avArray[$i + $iForOffset] = $atPoints[$i + $iOffset] ; Add the rest of the points to the array.
					$avArray2[$i + $iForOffset] = $aiFlags[$i + $iOffset] ; Add the rest of the point's types to the array.

				Else
					$iOffset -= 1 ; minus 1 from offset per round so I don't go over array limits
					$iForOffset -= 1 ; Minus 1 from ForOffset as I am skipping one For cycle.
				EndIf

				If ($i = $iArrayElement) Then ; Insert the new point and its control points.

					$avArray[$i + 1] = $tControlPoint1
					$avArray2[$i + 1] = $LOC_SHAPE_POINT_TYPE_CONTROL
					$avArray[$i + 2] = $tControlPoint2
					$avArray2[$i + 2] = $LOC_SHAPE_POINT_TYPE_CONTROL
					$avArray[$i + 3] = $tPoint
					$avArray2[$i + 3] = $iPointType
					$avArray[$i + 4] = $tControlPoint3
					$avArray2[$i + 4] = $LOC_SHAPE_POINT_TYPE_CONTROL
					$avArray[$i + 5] = $tControlPoint4
					$avArray2[$i + 5] = $LOC_SHAPE_POINT_TYPE_CONTROL

					$iOffset += ($aiFlags[$iArrayElement + 1] = $LOC_SHAPE_POINT_TYPE_CONTROL) ? (1) : (0) ; If the point I am inserting after has a control point after it, I need to skip them in the PointsArray.
					$iOffset += (($iArrayElement + 2 < $iNextArrayElement) And ($aiFlags[$iArrayElement + 2] = $LOC_SHAPE_POINT_TYPE_CONTROL)) ? (1) : (0) ; If the point I am inserting after has two control points after it, I need to skip them in the PointsArray.

					$iForOffset += 5 ; Add to $i to skip the elements I manually added.
				EndIf

				Sleep((IsInt($i / $__LOCCONST_SLEEP_DIV)) ? (10) : (0))
			Next

			$atPoints = $avArray
			$aiFlags = $avArray2

		Else ; New Point is a Normal Point.
			If ($aiFlags[$iArrayElement + 1] = $LOC_SHAPE_POINT_TYPE_CONTROL) Then ; Point after the point I am inserting my point at is a control point. I need to determine which point is a curve, and adjust as needed.

				; If the Point I am inserting after is not a normal Point, or if it is a normal point but the coordintes of the Point and the first control point after it are not identical,
				; (Indicating the Normal Point is set to "Create Curve"), modify the control points accordingly.
				If ($aiFlags[$iArrayElement] <> $LOC_SHAPE_POINT_TYPE_NORMAL) Or _
						(($atPoints[$iArrayElement].X() <> $atPoints[$iArrayElement + 1].X()) And ($atPoints[$iArrayElement].Y() <> $atPoints[$iArrayElement + 1].Y())) Then
					$tControlPoint1 = $atPoints[$iArrayElement + 1] ; Copy the first Control Point.

					; Make the Second control Point's Coordinates the New Point's Coordintes, minus half the difference between this new point and the previous point, which will be in the $iArrayElement of the Points array.
					$tControlPoint2 = __LOCalc_CreatePoint(Int($iX - (($iX - $atPoints[$iArrayElement].X()) * .5)), Int($iY - (($iY - $atPoints[$iArrayElement].Y()) * .5)))
					If @error Then Return SetError($__LO_STATUS_INIT_ERROR, 3, 0)
				EndIf

				If ($aiFlags[$iNextArrayElement] <> $LOC_SHAPE_POINT_TYPE_NORMAL) Then ; If next Point after the one I am inserting is not a normal Point, modify the control points accordingly.

					; Make the Third control Point's Coordinates the New Point's Coordintes
					$tControlPoint3 = __LOCalc_CreatePoint($iX, $iY)
					If @error Then Return SetError($__LO_STATUS_INIT_ERROR, 4, 0)

					If (($iArrayElement + 2 < $iNextArrayElement) And $atPoints[$iArrayElement + 2] = $LOC_SHAPE_POINT_TYPE_CONTROL) Then ; If the second point after the point I am inserting ahead of is a control point, copy it.

						$tControlPoint4 = $atPoints[$iArrayElement + 2] ; Copy the second control point after the point I am inserting after.

					Else ; Create the fourth point.
						; Make the Fourth control Point's Coordinates the Next Point's Coordintes, minus half the difference between this new point and the next point, which will be in the $iNextArrayElement of the Points array.
						$tControlPoint4 = __LOCalc_CreatePoint(Int($atPoints[$iNextArrayElement].X() - (($atPoints[$iNextArrayElement].X() - $iX) * .5)), Int($atPoints[$iNextArrayElement].Y() - (($atPoints[$iNextArrayElement].Y() - $iY) * .5)))
						If @error Then Return SetError($__LO_STATUS_INIT_ERROR, 5, 0)
					EndIf
				EndIf

				If ($bIsCurve = True) Then ; If the New Point is a Curved Normal point then either modify the third Control Point or create two new ones.

					; Make the Third control Point's Coordinates the New Point's Coordinates, plus half the difference between this new point and the next point, which will be in the $iNextArrayElement of the Points array.
					$tControlPoint3 = __LOCalc_CreatePoint(Int($iX + (($atPoints[$iNextArrayElement].X() - $iX) * .5)), Int($iY + (($atPoints[$iNextArrayElement].Y() - $iY) * .5)))
					If @error Then Return SetError($__LO_STATUS_INIT_ERROR, 4, 0)

					If Not IsObj($tControlPoint4) Then ; If I haven't already made Control Point 4, create #4 and add two elements to the main array.

						; Make the Fourth control Point's Coordinates the Next Point's Coordinates, minus half the difference between this new point and the next point, which will be in the $iNextArrayElement of the Points array.
						$tControlPoint4 = __LOCalc_CreatePoint(Int($atPoints[$iNextArrayElement].X() - (($atPoints[$iNextArrayElement].X() - $iX) * .5)), Int($atPoints[$iNextArrayElement].Y() - (($atPoints[$iNextArrayElement].Y() - $iY) * .5)))
						If @error Then Return SetError($__LO_STATUS_INIT_ERROR, 5, 0)
					EndIf
				EndIf

				$iOffset = 0
				$iForOffset = 0
				$iReDimCount = 1 ; Add one element to the array for the new point,

				; If I have created 4 control points add 4 to the Redim Count, else add two if either one or the other set have been created.
				If (IsObj($tControlPoint1) And IsObj($tControlPoint3)) Then
					$iReDimCount += 4

				ElseIf (IsObj($tControlPoint1) And IsObj($tControlPoint2)) Or (IsObj($tControlPoint3) And IsObj($tControlPoint4)) Then
					$iReDimCount += 2
				EndIf

				; If both or either point after the point I am inserting the new point after is a control point, remove one from my Redim Count variable, as the element will be replaced.
				; But only remove one if Redim count is greater than the one I added for my new point.
				$iReDimCount -= (($iReDimCount > 1) And ($aiFlags[$iArrayElement + 1] = $LOC_SHAPE_POINT_TYPE_CONTROL)) ? (1) : (0)
				$iReDimCount -= (($iReDimCount > 1) And ($iArrayElement + 2 < $iNextArrayElement) And ($aiFlags[$iArrayElement + 2] = $LOC_SHAPE_POINT_TYPE_CONTROL)) ? (1) : (0)

				ReDim $avArray[UBound($atPoints) + $iReDimCount]
				ReDim $avArray2[UBound($atPoints) + $iReDimCount]
				$iReDimCount = 0

				For $i = 0 To UBound($atPoints) - 1
					If ($iOffset = 0) Then
						$avArray[$i + $iForOffset] = $atPoints[$i] ; Add the rest of the points to the array.
						$avArray2[$i + $iForOffset] = $aiFlags[$i] ; Add the rest of the point's types to the array.

					Else
						$iOffset -= 1 ; minus 1 from offset per round so I don't go over array limits
						$iForOffset -= 1 ; Minus 1 from ForOffset as I am skipping one For cycle.
					EndIf

					If ($i = $iArrayElement) Then ; Insert the new point and its control points.

						If IsObj($tControlPoint1) Then ; If ControlPoint1 is an Object, that means both 1 and 2 need inserted.
							$avArray[$i + 1] = $tControlPoint1
							$avArray2[$i + 1] = $LOC_SHAPE_POINT_TYPE_CONTROL
							$avArray[$i + 2] = $tControlPoint2
							$avArray2[$i + 2] = $LOC_SHAPE_POINT_TYPE_CONTROL
							$avArray[$i + 3] = $tPoint
							$avArray2[$i + 3] = $iPointType
							$iForOffset += 3 ; Add 3 to $i Count.

							$iOffset += ($aiFlags[$iArrayElement + 1] = $LOC_SHAPE_POINT_TYPE_CONTROL) ? (1) : (0) ; If the point I am inserting after has a control point after it, I need to skip it in the PointsArray.
							$iOffset += (($iArrayElement + 2 < $iNextArrayElement) And $aiFlags[$iArrayElement + 2] = $LOC_SHAPE_POINT_TYPE_CONTROL) ? (1) : (0) ; If the point I am inserting after has two control points after it, I need to skip them in the PointsArray.

						Else
							$avArray[$i + 1] = $tPoint
							$avArray2[$i + 1] = $iPointType
							$iForOffset += 1
						EndIf

						If IsObj($tControlPoint3) Then ; If ControlPoint3 is an Object, that means both 3 and 4 need inserted.
							$avArray[$i + 2 + $iOffset] = $tControlPoint3
							$avArray2[$i + 2 + $iOffset] = $LOC_SHAPE_POINT_TYPE_CONTROL
							$avArray[$i + 3 + $iOffset] = $tControlPoint4
							$avArray2[$i + 3 + $iOffset] = $LOC_SHAPE_POINT_TYPE_CONTROL
							$iForOffset += 2

							If ($iOffset = 0) Then ; If I haven't already set Offset, check if it needs set.
								$iOffset += (($aiFlags[$iArrayElement + 1] = $LOC_SHAPE_POINT_TYPE_CONTROL)) ? (1) : (0) ; If the point I am inserting after has a control point after it, I need to skip it in the PointsArray.
								$iOffset += (($iArrayElement + 2 < $iNextArrayElement) And $aiFlags[$iArrayElement + 2] = $LOC_SHAPE_POINT_TYPE_CONTROL) ? (1) : (0) ; If the point I am inserting after has two control points after it, I need to skip them in the PointsArray.
							EndIf
						EndIf
					EndIf

					Sleep((IsInt($i / $__LOCCONST_SLEEP_DIV)) ? (10) : (0))
				Next

				$atPoints = $avArray
				$aiFlags = $avArray2

			Else ; Point after the insertion point is a regular point.
				If ($bIsCurve = True) Then ; If the New Point is a Curved Normal point then create two new control Points.

					; Make the First control Point's Coordinates the New Point's Coordinates, plus half the difference between this new point and the next point, which will be in the $iNextArrayElement of the Points array.
					$tControlPoint1 = __LOCalc_CreatePoint(Int($iX + (($atPoints[$iNextArrayElement].X() - $iX) * .5)), Int($iY + (($atPoints[$iNextArrayElement].Y() - $iY) * .5)))
					If @error Then Return SetError($__LO_STATUS_INIT_ERROR, 2, 0)

					; Make the Second control Point's Coordinates the Next Point's Coordinates, minus half the difference between this new point and the next point, which will be in the $iNextArrayElement of the Points array.
					$tControlPoint2 = __LOCalc_CreatePoint(Int($atPoints[$iNextArrayElement].X() - (($atPoints[$iNextArrayElement].X() - $iX) * .5)), Int($atPoints[$iNextArrayElement].Y() - (($atPoints[$iNextArrayElement].Y() - $iY) * .5)))
					If @error Then Return SetError($__LO_STATUS_INIT_ERROR, 3, 0)

					$iReDimCount += 2 ; Add 2 elements in the Array because I had to create two control points.
				EndIf

				$iForOffset = 0
				$iReDimCount += 1 ; Add one element to the array for the new point.

				ReDim $avArray[UBound($atPoints) + $iReDimCount]
				ReDim $avArray2[UBound($atPoints) + $iReDimCount]
				$iReDimCount = 0

				For $i = 0 To UBound($atPoints) - 1
					$avArray[$i + $iForOffset] = $atPoints[$i] ; Add the rest of the points to the array.
					$avArray2[$i + $iForOffset] = $aiFlags[$i] ; Add the rest of the point's types to the array.

					If ($i = $iArrayElement) Then ; Insert the new point and its control points if applicable.

						If IsObj($tControlPoint1) Then ; If ControlPoint1 is an Object, that means both 1 and 2 need inserted.
							$avArray[$i + 1] = $tPoint
							$avArray2[$i + 1] = $iPointType
							$avArray[$i + 2] = $tControlPoint1
							$avArray2[$i + 2] = $LOC_SHAPE_POINT_TYPE_CONTROL
							$avArray[$i + 3] = $tControlPoint2
							$avArray2[$i + 3] = $LOC_SHAPE_POINT_TYPE_CONTROL

							$iForOffset += 3 ; Add 2 to $i Count.

						Else
							$avArray[$i + 1] = $tPoint
							$avArray2[$i + 1] = $iPointType
							$iForOffset += 1
						EndIf
					EndIf

					Sleep((IsInt($i / $__LOCCONST_SLEEP_DIV)) ? (10) : (0))
				Next

				$atPoints = $avArray
				$aiFlags = $avArray2
			EndIf
		EndIf
	EndIf

	$tPolyCoords = $oShape.PolyPolygonBezier()
	If Not IsObj($tPolyCoords) Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 5, 0)

	ReDim $avArray[1]

	; Each Array needs to be nested in an array.
	$avArray[0] = $atPoints
	$tPolyCoords.Coordinates = $avArray

	$avArray[0] = $aiFlags
	$tPolyCoords.Flags = $avArray

	; Set the new Position Points for the Shape.
	$oShape.PolyPolygonBezier = $tPolyCoords

	; Apply it twice, as after inserting new points, the Point types get lost.
	$oShape.PolyPolygonBezier = $tPolyCoords

	Return SetError($__LO_STATUS_SUCCESS, 0, 1)
EndFunc   ;==>_LOCalc_ShapePointsAdd

; #FUNCTION# ====================================================================================================================
; Name ..........: _LOCalc_ShapePointsGetCount
; Description ...: Retrieve a count of Points present in a Shape.
; Syntax ........: _LOCalc_ShapePointsGetCount(ByRef $oShape)
; Parameters ....: $oShape              - A Shape object returned by a previous _LOCalc_ShapeInsert, or _LOCalc_ShapeGetObjByName function. See remarks.
; Return values .: Success: Integer
;                  @Error: 0, @Extended: 0, Return: Integer = Success. Returning total number of points present in a shape.
;                  Failure: 0 and sets @Error and @Extended to non-zero.
;                  --Input Errors--
;                  @Error: 1, @Extended: 1 = $oShape not an Object.
;                  @Error: 1, @Extended: 2 = $oShape does not have property "PolyPolygonBezier", and consequently does not have Position Points that can be modified.
;                  --Processing Errors--
;                  @Error: 3, @Extended: 1 = Failed to Retrieve Array of Point Type Flags.
; Author ........: donnyh13
; Modified ......:
; Remarks .......: Only $LOC_SHAPE_TYPE_LINE_* type shapes have Points that can be added to, removed, or modified.
; Related .......: _LOCalc_ShapePointsAdd, _LOCalc_ShapePointsModify, _LOCalc_ShapePointsRemove
; Link ..........:
; Example .......: Yes
; ===============================================================================================================================
Func _LOCalc_ShapePointsGetCount(ByRef $oShape)
	Local $oCOM_ErrorHandler = ObjEvent("AutoIt.Error", __LOCalc_InternalComErrorHandler)
	#forceref $oCOM_ErrorHandler

	Local $iCount = 0
	Local $aiFlags[0]

	If Not IsObj($oShape) Then Return SetError($__LO_STATUS_INPUT_ERROR, 1, 0)
	If Not ($oShape.getPropertySetInfo().hasPropertyByName("PolyPolygonBezier")) Then Return SetError($__LO_STATUS_INPUT_ERROR, 2, 0)

	; Retrieve the Array of Point Type Constants. There is one flag per point, so I can just use these to count them by.
	$aiFlags = $oShape.PolyPolygonBezier.Flags()[0]
	If Not IsArray($aiFlags) Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 1, 0)

	For $i = 0 To UBound($aiFlags) - 1
		If ($aiFlags[$i] <> $LOC_SHAPE_POINT_TYPE_CONTROL) Then $iCount += 1 ; Skip any points that are Control Points, as they aren't actual points used for drawing the shape.

		Sleep((IsInt($i / $__LOCCONST_SLEEP_DIV)) ? (10) : (0))
	Next

	Return SetError($__LO_STATUS_SUCCESS, 0, $iCount)
EndFunc   ;==>_LOCalc_ShapePointsGetCount

; #FUNCTION# ====================================================================================================================
; Name ..........: _LOCalc_ShapePointsModify
; Description ...: Modify an existing Position Point or Point Type in a shape.
; Syntax ........: _LOCalc_ShapePointsModify(ByRef $oShape, $iPoint[, $iX = Null[, $iY = Null[, $iPointType = Null[, $bIsCurve = Null]]]])
; Parameters ....: $oShape              - A Shape object returned by a previous _LOCalc_ShapeInsert, or _LOCalc_ShapeGetObjByName function. See remarks.
;                  $iPoint              - The Point to modify, starting at 1.
;                  $iX                  - [optional] Default is Null. The X coordinate value, set in Hundredths of a Millimeter (HMM).
;                  $iY                  - [optional] Default is Null. The Y coordinate value, set in Hundredths of a Millimeter (HMM).
;                  $iPointType          - [optional] (0, 1, 3) Default is Null. The Type of Point to change the called point to. See Remarks. See constants $LOC_SHAPE_POINT_TYPE_* as defined in LibreOfficeCalc_Constants.au3
;                  $bIsCurve            - [optional] Default is Null. If True, the Normal Point is a Curve. See remarks.
; Return values .: Success: 1 or Array.
;                  @Error: 0, @Extended: 0, Return: 1 = Success. Settings were successfully set.
;                  @Error: 0, @Extended: 1, Return: Array = Success. All optional parameters were called with Null, returning current settings in a 4 Element Array with values in order of function parameters.
;                  Failure: 0 and sets @Error and @Extended to non-zero.
;                  --Input Errors--
;                  @Error: 1, @Extended: 1 = $oShape not an Object.
;                  @Error: 1, @Extended: 2 = $oShape does not have property "PolyPolygonBezier", and consequently does not have Position Points that can be modified.
;                  @Error: 1, @Extended: 3 = $iPoint not an Integer, less than 1 or greater than number of points in the shape.
;                  @Error: 1, @Extended: 4 = $iX not an Integer.
;                  @Error: 1, @Extended: 5 = $iY not an Integer
;                  @Error: 1, @Extended: 6 = $iPointType not an Integer, less than 0 or greater than 3, or equal to 2.
;                  @Error: 1, @Extended: 7 = $iPointType called with other than Normal while $iPoint is referencing first or last point.
;                  @Error: 1, @Extended: 8 = $bIsCurve not a Boolean.
;                  @Error: 1, @Extended: 9 = $bIsCurve cannot be set for last point in a shape.
;                  --Processing Errors--
;                  @Error: 3, @Extended: 1 = Failed to Retrieve Array of Point Type Flags.
;                  @Error: 3, @Extended: 2 = Failed to Retrieve Array of Points.
;                  @Error: 3, @Extended: 3 = Failed to identify the requested Array element.
;                  @Error: 3, @Extended: 4 = Failed to retrieve current settings for requested point.
;                  @Error: 3, @Extended: 5 = Failed to modify the requested point.
;                  @Error: 3, @Extended: 6 = Failed to Retrieve PolyPolygonBezier Structure.
; Author ........: donnyh13
; Modified ......:
; Remarks .......: Call this function with only the required parameters (or by calling all other parameters with the Null keyword), to retrieve the current value(s) for the Array Element called in $iArrayElement.
;                  To skip parameters: Pass the Null keyword to any optional parameter.
;                  Only $LOC_SHAPE_TYPE_LINE_* type shapes have Points that can be added to, removed, or modified.
;                  This is a homemade function as LibreOffice doesn't offer an easy way for modifying points in a shape. Consequently this will not produce similar results as when working with LibreOffice manually, and may wreck your shape's shape. Use with caution.
;                  For an unknown reason, I am unable to insert "SMOOTH" Points, and consequently, any smooth Points are reverted back to "Normal" points, but still having their Smooth control points upon insertion that were already present in the shape. If you modify a point to "SMOOTH" type, it will be, for now, replaced with "Symmetrical".
;                  The first and last points in a shape can only be a "Normal" Point Type. The last point cannot be Curved, but the first can be.
;                  Calling and Smooth or Symmetrical point types with $bIsCurve = True, will be ignored, as they are already a curve.
; Related .......: _LOCalc_ShapePointsAdd, _LOCalc_ShapePointsRemove, _LOCalc_ShapePointsGetCount, _LO_UnitConvert
; Link ..........:
; Example .......: Yes
; ===============================================================================================================================
Func _LOCalc_ShapePointsModify(ByRef $oShape, $iPoint, $iX = Null, $iY = Null, $iPointType = Null, $bIsCurve = Null)
	Local $oCOM_ErrorHandler = ObjEvent("AutoIt.Error", __LOCalc_InternalComErrorHandler)
	#forceref $oCOM_ErrorHandler

	Local $iCount = 0, $iArrayElement
	Local $tPolyCoords
	Local $aiFlags[0]
	Local $atPoints[0]
	Local $avPosPoint[4], $avArray[1]

	If Not IsObj($oShape) Then Return SetError($__LO_STATUS_INPUT_ERROR, 1, 0)
	If Not ($oShape.getPropertySetInfo().hasPropertyByName("PolyPolygonBezier")) Then Return SetError($__LO_STATUS_INPUT_ERROR, 2, 0)
	If Not __LO_IntIsBetween($iPoint, 1, _LOCalc_ShapePointsGetCount($oShape)) Then Return SetError($__LO_STATUS_INPUT_ERROR, 3, 0) ; Error if point called is not between 0 or number of points.

	$aiFlags = $oShape.PolyPolygonBezier.Flags()[0]
	If Not IsArray($aiFlags) Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 1, 0)

	$atPoints = $oShape.PolyPolygonBezier.Coordinates()[0]
	If Not IsArray($atPoints) Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 2, 0)

	; Identify the Array element to modify the point.
	For $i = 0 To UBound($aiFlags) - 1
		If ($aiFlags[$i] <> $LOC_SHAPE_POINT_TYPE_CONTROL) Then $iCount += 1 ; Skip any points that are Control Points, as they aren't actual points used for drawing the shape.

		If ($iCount = $iPoint) Then
			$iArrayElement = $i
			ExitLoop
		EndIf

		Sleep((IsInt($i / $__LOCCONST_SLEEP_DIV)) ? (10) : (0))
	Next

	If Not IsInt($iArrayElement) Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 3, 0)

	If __LO_VarsAreNull($iX, $iY, $iPointType, $bIsCurve) Then
		__LOCalc_ShapePointGetSettings($avPosPoint, $aiFlags, $atPoints, $iArrayElement)
		If @error Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 4, 0)

		Return SetError($__LO_STATUS_SUCCESS, 1, $avPosPoint)
	EndIf

	If ($iX <> Null) Then
		If Not IsInt($iX) Then Return SetError($__LO_STATUS_INPUT_ERROR, 4, 0)
	EndIf

	If ($iY <> Null) Then
		If Not IsInt($iY) Then Return SetError($__LO_STATUS_INPUT_ERROR, 5, 0)
	EndIf

	If ($iPointType <> Null) Then
		If Not __LO_IntIsBetween($iPointType, $LOC_SHAPE_POINT_TYPE_NORMAL, $LOC_SHAPE_POINT_TYPE_SYMMETRIC, $LOC_SHAPE_POINT_TYPE_CONTROL) Then Return SetError($__LO_STATUS_INPUT_ERROR, 6, 0)
		If ($iArrayElement = 0) Or ($iArrayElement = (UBound($atPoints) - 1)) And ($iPointType <> $LOC_SHAPE_POINT_TYPE_NORMAL) Then Return SetError($__LO_STATUS_INPUT_ERROR, 7, 0) ; First or last point can't be a curve.

		; ## TEMPORARY
		If ($iPointType = $LOC_SHAPE_POINT_TYPE_SMOOTH) Then $iPointType = $LOC_SHAPE_POINT_TYPE_SYMMETRIC
	EndIf

	If ($bIsCurve <> Null) Then
		If Not IsBool($bIsCurve) Then Return SetError($__LO_STATUS_INPUT_ERROR, 8, 0)
		If ($iArrayElement = (UBound($atPoints) - 1)) Then Return SetError($__LO_STATUS_INPUT_ERROR, 9, 0) ; Last point cant be a curve.
	EndIf

	__LOCalc_ShapePointModify($aiFlags, $atPoints, $iArrayElement, $iX, $iY, $iPointType, $bIsCurve)
	If @error Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 5, 0)

	$tPolyCoords = $oShape.PolyPolygonBezier()
	If Not IsObj($tPolyCoords) Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 6, 0)

	; Each Array needs to be nested in an array.
	$avArray[0] = $atPoints
	$tPolyCoords.Coordinates = $avArray

	$avArray[0] = $aiFlags
	$tPolyCoords.Flags = $avArray

	; Set the modified Position Points for the Shape.
	$oShape.PolyPolygonBezier = $tPolyCoords

	; Apply it twice, as after modifying points, the Point types get lost.
	$oShape.PolyPolygonBezier = $tPolyCoords

	Return SetError($__LO_STATUS_SUCCESS, 0, 1)
EndFunc   ;==>_LOCalc_ShapePointsModify

; #FUNCTION# ====================================================================================================================
; Name ..........: _LOCalc_ShapePointsRemove
; Description ...: Remove a position Point from a Shape.
; Syntax ........: _LOCalc_ShapePointsRemove(ByRef $oShape, $iPoint)
; Parameters ....: $oShape              - A Shape object returned by a previous _LOCalc_ShapeInsert, or _LOCalc_ShapeGetObjByName function.
;                  $iPoint              - The Point to in the Shape to delete, beginning at 1.
; Return values .: Success: 1
;                  @Error: 0, @Extended: 0, Return: 1 = Success. Position Point was successfully deleted from the Shape.
;                  Failure: 0 and sets @Error and @Extended to non-zero.
;                  --Input Errors--
;                  @Error: 1, @Extended: 1 = $oShape not an Object.
;                  @Error: 1, @Extended: 2 = $oShape does not have property "PolyPolygonBezier", and consequently does not have Position Points that can be modified.
;                  @Error: 1, @Extended: 3 = $iPoint not an Integer, less than 1 or greater than number of points in the shape.
;                  --Initialization Errors--
;                  @Error: 2, @Extended: 1 = Failed to Create a new Position Point Structure for the Second Control Point.
;                  @Error: 2, @Extended: 2 = Failed to Create a new Position Point Structure for the Third Control Point.
;                  @Error: 2, @Extended: 3 = Failed to Create a new Position Point Structure for the Fourth Control Point.
;                  --Processing Errors--
;                  @Error: 3, @Extended: 1 = Failed to Retrieve Array of Point Type Flags.
;                  @Error: 3, @Extended: 2 = Failed to Retrieve Array of Points.
;                  @Error: 3, @Extended: 3 = Failed to identify the requested Array element.
;                  @Error: 3, @Extended: 4 = Failed to identify the next normal Point in the Array of Points.
;                  @Error: 3, @Extended: 5 = Failed to identify the Previous normal Point in the Array of Points.
;                  @Error: 3, @Extended: 6 = Failed to Retrieve PolyPolygonBezier Structure.
; Author ........: donnyh13
; Modified ......:
; Remarks .......: Only $LOC_SHAPE_TYPE_LINE_* type shapes have Points that can be added to, removed, or modified.
;                  This is a homemade function as LibreOffice doesn't offer an easy way for removing points in a shape. Consequently this will not produce similar results as when working with LibreOffice manually, and may wreck your shape's shape. Use with caution.
;                  For an unknown reason, I am unable to insert "SMOOTH" Points, and consequently, any smooth Points are reverted back to "Normal" points, but still having their Smooth control points upon deletion that were already present in the shape. Some symmetrical points may revert also.
; Related .......: _LOCalc_ShapePointsAdd, _LOCalc_ShapePointsModify, _LOCalc_ShapePointsGetCount
; Link ..........:
; Example .......: Yes
; ===============================================================================================================================
Func _LOCalc_ShapePointsRemove(ByRef $oShape, $iPoint)
	Local $oCOM_ErrorHandler = ObjEvent("AutoIt.Error", __LOCalc_InternalComErrorHandler)
	#forceref $oCOM_ErrorHandler

	Local $tPolyCoords, $tControlPoint1, $tControlPoint2, $tControlPoint3, $tControlPoint4
	Local $iOffset = 0, $iArrayElement, $iNextArrayElement, $iPreviousArrayElement, $iSkip = 0, $iCount = 0, $iReDimCount
	Local $avArray[0], $avArray2[0]
	Local $aiFlags[0]
	Local $atPoints[0]

	If Not IsObj($oShape) Then Return SetError($__LO_STATUS_INPUT_ERROR, 1, 0)
	If Not ($oShape.getPropertySetInfo().hasPropertyByName("PolyPolygonBezier")) Then Return SetError($__LO_STATUS_INPUT_ERROR, 2, 0)
	If Not __LO_IntIsBetween($iPoint, 1, _LOCalc_ShapePointsGetCount($oShape)) Then Return SetError($__LO_STATUS_INPUT_ERROR, 3, 0) ; Error if point called is not between 0 or number of points.

	$aiFlags = $oShape.PolyPolygonBezier.Flags()[0]
	If Not IsArray($aiFlags) Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 1, 0)

	$atPoints = $oShape.PolyPolygonBezier.Coordinates()[0]
	If Not IsArray($atPoints) Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 2, 0)

	; Identify the Array element to remove the point.
	For $i = 0 To UBound($aiFlags) - 1
		If ($aiFlags[$i] <> $LOC_SHAPE_POINT_TYPE_CONTROL) Then $iCount += 1 ; Skip any points that are Control Points, as they aren't actual points used for drawing the shape.

		If ($iCount = $iPoint) Then
			$iArrayElement = $i
			ExitLoop
		EndIf

		Sleep((IsInt($i / $__LOCCONST_SLEEP_DIV)) ? (10) : (0))
	Next

	If Not IsInt($iArrayElement) Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 3, 0)

	If ($iArrayElement <> UBound($atPoints) - 1) Then ; If The requested point to be deleted is not at the end of the Array of points, find the next regular point.

		For $i = ($iArrayElement + 1) To UBound($aiFlags) - 1 ; Locate the next non-Control Point in the Array for later use.
			If ($aiFlags[$i] <> $LOC_SHAPE_POINT_TYPE_CONTROL) Then
				$iNextArrayElement = $i
				ExitLoop
			EndIf

			Sleep((IsInt($i / $__LOCCONST_SLEEP_DIV)) ? (10) : (0))
		Next

		If Not IsInt($iNextArrayElement) Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 4, 0)

	Else
		$iNextArrayElement = -1
	EndIf

	If ($iPoint > 1) Then ; If Point requested is not the first point, find the previous Point's position.

		For $i = ($iArrayElement - 1) To 0 Step -1 ; Locate the previous non-Control Point in the Array for later use.
			If ($aiFlags[$i] <> $LOC_SHAPE_POINT_TYPE_CONTROL) Then
				$iPreviousArrayElement = $i
				ExitLoop
			EndIf

			Sleep((IsInt($i / $__LOCCONST_SLEEP_DIV)) ? (10) : (0))
		Next

		If Not IsInt($iPreviousArrayElement) Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 5, 0)

	Else
		$iPreviousArrayElement = -1
	EndIf

	If ($iArrayElement = 0) Then ; Point requested to be deleted is the first point.

		; Ensure next Point is a Normal Type Point.
		$aiFlags[$iNextArrayElement] = $LOC_SHAPE_POINT_TYPE_NORMAL

		ReDim $avArray[UBound($atPoints) - $iNextArrayElement]
		ReDim $avArray2[UBound($aiFlags) - $iNextArrayElement]

		For $i = 0 To (UBound($atPoints) - 1)
			If ($i >= $iNextArrayElement) Then
				$avArray[$i - $iSkip] = $atPoints[$i]
				$avArray2[$i - $iSkip] = $aiFlags[$i]

			Else
				$iSkip += 1
			EndIf

			Sleep((IsInt($i / $__LOCCONST_SLEEP_DIV)) ? (10) : (0))
		Next

		$atPoints = $avArray
		$aiFlags = $avArray2

	ElseIf ($iArrayElement = UBound($atPoints) - 1) Then ; Point requested to be deleted is the last point in the shape.
		; Ensure the second to last Normal point is a Normal Point.
		$aiFlags[$iPreviousArrayElement] = $LOC_SHAPE_POINT_TYPE_NORMAL

		ReDim $avArray[UBound($atPoints) - (UBound($atPoints) - $iPreviousArrayElement - 1)]
		ReDim $avArray2[UBound($aiFlags) - (UBound($aiFlags) - $iPreviousArrayElement - 1)]

		For $i = 0 To $iPreviousArrayElement + 1
			$avArray[$i] = $atPoints[$i]
			$avArray2[$i] = $aiFlags[$i]

			Sleep((IsInt($i / $__LOCCONST_SLEEP_DIV)) ? (10) : (0))
		Next

		$atPoints = $avArray
		$aiFlags = $avArray2

	Else ; Point to be deleted is in the middle.
		If ($aiFlags[$iPreviousArrayElement + 1] = $LOC_SHAPE_POINT_TYPE_CONTROL) Then ; If there is a control point after the Previous point.

			If ($aiFlags[$iPreviousArrayElement] <> $LOC_SHAPE_POINT_TYPE_NORMAL) Then ; If Previous Point is not a normal point.

				$tControlPoint1 = $atPoints[$iPreviousArrayElement + 1] ; Copy the first control point after the previous point.

				If ($aiFlags[$iNextArrayElement - 1] = $LOC_SHAPE_POINT_TYPE_CONTROL) And (($iNextArrayElement - 1) > $iArrayElement) Then ; If Point before the next Point is a control point, copy it.
					$tControlPoint2 = $atPoints[$iNextArrayElement - 1]

				Else ; Point before the next Point is not a control point, create a new one.
					; Make the New control Point's Coordinates the Next Point's Coordinates, minus half the difference between the next point and the previous point.
					$tControlPoint2 = __LOCalc_CreatePoint(Int($atPoints[$iNextArrayElement].X() - (($atPoints[$iNextArrayElement].X() - $atPoints[$iPreviousArrayElement].X()) * .5)), Int($atPoints[$iNextArrayElement].Y() - (($atPoints[$iNextArrayElement].Y() - $atPoints[$iPreviousArrayElement].Y()) * .5)))
					If @error Then Return SetError($__LO_STATUS_INIT_ERROR, 1, 0)
				EndIf

			Else ; Previous Point is a normal point.
				; If the X and Y Coordinate of the previous point, and the control point after it do not match, the previous point is a "Curve".
				If ($atPoints[$iPreviousArrayElement].X() <> $atPoints[$iPreviousArrayElement + 1].X()) And ($atPoints[$iPreviousArrayElement].Y() <> $atPoints[$iPreviousArrayElement + 1].Y()) Then
					$tControlPoint1 = $atPoints[$iPreviousArrayElement + 1] ; Copy the first control point after the previous point.

					If ($aiFlags[$iNextArrayElement - 1] = $LOC_SHAPE_POINT_TYPE_CONTROL) And (($iNextArrayElement - 1) > $iArrayElement) Then ; Point before the next Point is a control point, copy it.
						$tControlPoint2 = $atPoints[$iNextArrayElement - 1]

					Else ; Point before the next Point is not a control point, create a new one.
						; Make the New control Point's Coordinates the Next Point's Coordinates, minus half the difference between the next point and the previous point.
						$tControlPoint2 = __LOCalc_CreatePoint(Int($atPoints[$iNextArrayElement].X() - (($atPoints[$iNextArrayElement].X() - $atPoints[$iPreviousArrayElement].X()) * .5)), Int($atPoints[$iNextArrayElement].Y() - (($atPoints[$iNextArrayElement].Y() - $atPoints[$iPreviousArrayElement].Y()) * .5)))
						If @error Then Return SetError($__LO_STATUS_INIT_ERROR, 1, 0)
					EndIf
				EndIf
			EndIf

			$iOffset = 0
			$iSkip = 0
			$iReDimCount = 1 ; Start at one for the point I am deleting.
			$iReDimCount += ($aiFlags[$iNextArrayElement - 1] = $LOC_SHAPE_POINT_TYPE_CONTROL) ? (1) : (0) ; If the point before the next point is a control point, add 1.
			$iReDimCount += (($aiFlags[$iNextArrayElement - 2] = $LOC_SHAPE_POINT_TYPE_CONTROL) And (($iNextArrayElement - 2) > $iArrayElement)) ? (1) : (0) ; If the second point before the next point is a control point, and still after the point to be deleted, add 1.
			$iReDimCount += ($aiFlags[$iPreviousArrayElement + 1] = $LOC_SHAPE_POINT_TYPE_CONTROL) ? (1) : (0) ; If the point after the previous point is a control point, add 1.
			$iReDimCount += (($aiFlags[$iPreviousArrayElement + 2] = $LOC_SHAPE_POINT_TYPE_CONTROL) And (($iPreviousArrayElement + 2) < $iArrayElement)) ? (1) : (0) ; If the second point after the previous point is a control point, and still before the point to be deleted, add 1.
			; If I had to create or retrieve control points to insert, minus 1 per from my Redim count.
			$iReDimCount -= (IsObj($tControlPoint1)) ? (1) : (0)
			$iReDimCount -= (IsObj($tControlPoint2)) ? (1) : (0)

			ReDim $avArray[UBound($atPoints) - $iReDimCount]
			ReDim $avArray2[UBound($aiFlags) - $iReDimCount]

			For $i = 0 To UBound($atPoints) - 1
				If ($i = $iArrayElement) Then
					$iOffset -= 1

				ElseIf ($iSkip = 0) Then
					$avArray[$i + $iOffset] = $atPoints[$i]
					$avArray2[$i + $iOffset] = $aiFlags[$i]

				Else
					$iSkip -= 1
					$iOffset -= 1
				EndIf

				If ($i = $iPreviousArrayElement) Then
					If IsObj($tControlPoint1) Then
						$avArray[$i + 1] = $tControlPoint1
						$avArray2[$i + 1] = $LOC_SHAPE_POINT_TYPE_CONTROL
						$iOffset += 1
					EndIf

					If IsObj($tControlPoint2) Then
						$avArray[$i + 2] = $tControlPoint2
						$avArray2[$i + 2] = $LOC_SHAPE_POINT_TYPE_CONTROL
						$iOffset += 1
					EndIf

					$iSkip += ($aiFlags[$iPreviousArrayElement + 1] = $LOC_SHAPE_POINT_TYPE_CONTROL) ? (1) : (0)
					$iSkip += (($aiFlags[$iPreviousArrayElement + 2] = $LOC_SHAPE_POINT_TYPE_CONTROL) And (($iPreviousArrayElement + 2) < $iArrayElement)) ? (1) : (0)
					$iSkip += ($aiFlags[$iArrayElement + 1] = $LOC_SHAPE_POINT_TYPE_CONTROL) ? (1) : (0)
					$iSkip += (($aiFlags[$iArrayElement + 2] = $LOC_SHAPE_POINT_TYPE_CONTROL) And (($iArrayElement + 2) < $iNextArrayElement)) ? (1) : (0)
				EndIf

				Sleep((IsInt($i / $__LOCCONST_SLEEP_DIV)) ? (10) : (0))
			Next

			$atPoints = $avArray
			$aiFlags = $avArray2

		ElseIf ($aiFlags[$iNextArrayElement] <> $LOC_SHAPE_POINT_TYPE_NORMAL) Then ; If the next point is not a Normal Point
			If ($aiFlags[$iNextArrayElement - 1] = $LOC_SHAPE_POINT_TYPE_CONTROL) Then
				$tControlPoint4 = $atPoints[$iNextArrayElement - 1]

			Else
				; Make the New control Point's Coordinates the Next Point's Coordinates, minus half the difference between the next point and the previous point.
				$tControlPoint4 = __LOCalc_CreatePoint(Int($atPoints[$iNextArrayElement].X() - (($atPoints[$iNextArrayElement].X() - $atPoints[$iPreviousArrayElement].X()) * .5)), Int($atPoints[$iNextArrayElement].Y() - (($atPoints[$iNextArrayElement].Y() - $atPoints[$iPreviousArrayElement].Y()) * .5)))
				If @error Then Return SetError($__LO_STATUS_INIT_ERROR, 3, 0)
			EndIf

			If ($aiFlags[$iNextArrayElement - 2] = $LOC_SHAPE_POINT_TYPE_CONTROL) And (($iNextArrayElement = 2) > $iArrayElement) Then
				$tControlPoint3 = $atPoints[$iNextArrayElement - 2]

			Else
				; Make the New control Point's Coordinates the same as the previous point.
				$tControlPoint3 = __LOCalc_CreatePoint($atPoints[$iPreviousArrayElement].X(), $atPoints[$iPreviousArrayElement].Y())
				If @error Then Return SetError($__LO_STATUS_INIT_ERROR, 2, 0)
			EndIf

			$iOffset = 0
			$iSkip = 0
			$iReDimCount = 1 ; Start at one for the point I am deleting.

			ReDim $avArray[UBound($atPoints) - $iReDimCount]
			ReDim $avArray2[UBound($aiFlags) - $iReDimCount]

			For $i = 0 To UBound($atPoints) - 1
				If ($i = $iArrayElement) Then
					$iOffset -= 1

				ElseIf ($iSkip = 0) Then
					$avArray[$i + $iOffset] = $atPoints[$i]
					$avArray2[$i + $iOffset] = $aiFlags[$i]

				Else
					$iSkip -= 1
					$iOffset -= 1
				EndIf

				If ($i = $iArrayElement) Then
					If IsObj($tControlPoint3) Then
						$avArray[$i] = $tControlPoint3
						$avArray2[$i] = $LOC_SHAPE_POINT_TYPE_CONTROL
						$iOffset += 1
					EndIf

					If IsObj($tControlPoint4) Then
						$avArray[$i + 1] = $tControlPoint4
						$avArray2[$i + 1] = $LOC_SHAPE_POINT_TYPE_CONTROL
						$iOffset += 1
					EndIf

					$iSkip += ($aiFlags[$iArrayElement + 1] = $LOC_SHAPE_POINT_TYPE_CONTROL) ? (1) : (0)
					$iSkip += (($aiFlags[$iArrayElement + 2] = $LOC_SHAPE_POINT_TYPE_CONTROL) And (($iArrayElement + 2) < $iNextArrayElement)) ? (1) : (0)
				EndIf

				Sleep((IsInt($i / $__LOCCONST_SLEEP_DIV)) ? (10) : (0))
			Next

			$atPoints = $avArray
			$aiFlags = $avArray2

		Else ; There are no control points before or after the point to be deleted.
			ReDim $avArray[UBound($atPoints) - 1]
			ReDim $avArray2[UBound($aiFlags) - 1]

			For $i = 0 To UBound($atPoints) - 1
				If ($i = $iArrayElement) Then
					$iOffset -= 1

				Else
					$avArray[$i + $iOffset] = $atPoints[$i]
					$avArray2[$i + $iOffset] = $aiFlags[$i]
				EndIf

				Sleep((IsInt($i / $__LOCCONST_SLEEP_DIV)) ? (10) : (0))
			Next

			$atPoints = $avArray
			$aiFlags = $avArray2
		EndIf
	EndIf

	$tPolyCoords = $oShape.PolyPolygonBezier()
	If Not IsObj($tPolyCoords) Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 6, 0)

	ReDim $avArray[1]

	; Each Array needs to be nested in an array.
	$avArray[0] = $atPoints
	$tPolyCoords.Coordinates = $avArray

	$avArray[0] = $aiFlags
	$tPolyCoords.Flags = $avArray

	; Set the new Position Points for the Shape.
	$oShape.PolyPolygonBezier = $tPolyCoords

	; Apply it twice, as after modifying points, the Point types get lost.
	$oShape.PolyPolygonBezier = $tPolyCoords

	Return SetError($__LO_STATUS_SUCCESS, 0, 1)
EndFunc   ;==>_LOCalc_ShapePointsRemove

; #FUNCTION# ====================================================================================================================
; Name ..........: _LOCalc_ShapePosition
; Description ...: Set or Retrieve the Shape's position settings.
; Syntax ........: _LOCalc_ShapePosition(ByRef $oShape[, $iX = Null[, $iY = Null[, $oAnchor = Null[, $bResizeWithCell = Null[, $bProtectPos = Null]]]]])
; Parameters ....: $oShape              - A Control object returned by a previous _LOCalc_FormConInsert or _LOCalc_FormConsGetList function.
;                  $iX                  - [optional] Default is Null. The X position from the insertion point, in Hundredths of a Millimeter (HMM).
;                  $iY                  - [optional] Default is Null. The Y position from the insertion point, in Hundredths of a Millimeter (HMM).
;                  $oAnchor             - [optional] Default is Null. A Cell Object or a Sheet Object to anchor the shape to.
;                  $bResizeWithCell     - [optional] Default is Null. If True, the Shape resizes with the cell. Anchor must be a cell to be True. This is equivalent to Anchor to Cell (resize with cell) L.O. setting.
;                  $bProtectPos         - [optional] Default is Null. If True, the Shape's position is locked.
; Return values .: Success: 1 or Array.
;                  @Error: 0, @Extended: 0, Return: 1 = Success. Settings were successfully set.
;                  @Error: 0, @Extended: 1, Return: Array = Success. All optional parameters were called with Null, returning current settings in a 5 Element Array with values in order of function parameters.
;                  Failure: 0 and sets @Error and @Extended to non-zero.
;                  --Input Errors--
;                  @Error: 1, @Extended: 1 = $oShape not an Object.
;                  @Error: 1, @Extended: 2 = $iX not an Integer.
;                  @Error: 1, @Extended: 3 = $iY not an Integer.
;                  @Error: 1, @Extended: 4 = $oAnchor not an Object
;                  @Error: 1, @Extended: 5 = $oAnchor not a Cell Object and not a Sheet Object.
;                  @Error: 1, @Extended: 6 = Anchor passed in $oAnchor not located on same Sheet as Shape.
;                  @Error: 1, @Extended: 7 = $bResizeWithCell not a Boolean.
;                  @Error: 1, @Extended: 8 = $bResizeWithCell called with True, and current anchor isn't a cell Object.
;                  @Error: 1, @Extended: 9 = $bProtectPos not a Boolean.
;                  --Processing Errors--
;                  @Error: 3, @Extended: 1 = Failed to retrieve Shape's Position Structure.
;                  --Property Setting Errors--
;                  @Error: 4, @Extended: ? = Some settings were not successfully set. Use BitAND to test @Extended for following values:
;                  |                               1 = Error setting $iX
;                  |                               2 = Error setting $iY
;                  |                               4 = Error setting $oAnchor
;                  |                               8 = Error setting $bResizeWithCell
;                  |                               16 = Error setting $bProtectPos
; Author ........: donnyh13
; Modified ......:
; Remarks .......: To retrieve the current value(s): Omit all optional parameters, or pass Null for each parameter.
;                  The anchor Object called in $oAnchor must be from the same sheet that contains the Shape.
;                  When retrieving the current values, the returned Object for anchor will either be a Sheet Object or a Cell Object. Use _LOCalc_RangeGetAddressAsName or _LOCalc_RangeGetAddressAsPosition to determine if it is a single cell or a Sheet.
; Related .......: _LO_UnitConvert, _LOCalc_FormConSize, _LOCalc_RangeGetAddressAsName, _LOCalc_RangeGetAddressAsPosition
; Link ..........:
; Example .......: Yes
; ===============================================================================================================================
Func _LOCalc_ShapePosition(ByRef $oShape, $iX = Null, $iY = Null, $oAnchor = Null, $bResizeWithCell = Null, $bProtectPos = Null)
	Local $oCOM_ErrorHandler = ObjEvent("AutoIt.Error", __LOCalc_InternalComErrorHandler)
	#forceref $oCOM_ErrorHandler

	Local $iError = 0
	Local $avPosition[5]
	Local $tPos

	If Not IsObj($oShape) Then Return SetError($__LO_STATUS_INPUT_ERROR, 1, 0)

	$tPos = $oShape.Position()
	If Not IsObj($tPos) Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 1, 0)

	If __LO_VarsAreNull($iX, $iY, $oAnchor, $bResizeWithCell, $bProtectPos) Then
		__LO_ArrayFill($avPosition, $tPos.X(), $tPos.Y(), $oShape.Anchor(), $oShape.ResizeWithCell(), $oShape.MoveProtect())

		Return SetError($__LO_STATUS_SUCCESS, 1, $avPosition)
	EndIf

	If ($iX <> Null) Or ($iY <> Null) Then
		If ($iX <> Null) Then
			If Not IsInt($iX) Then Return SetError($__LO_STATUS_INPUT_ERROR, 2, 0)

			$tPos.X = $iX
		EndIf

		If ($iY <> Null) Then
			If Not IsInt($iY) Then Return SetError($__LO_STATUS_INPUT_ERROR, 3, 0)

			$tPos.Y = $iY
		EndIf

		$oShape.Position = $tPos

		$iError = (__LO_VarsAreNull($iX)) ? ($iError) : ((__LO_IntIsBetween($oShape.Position.X(), $iX - 1, $iX + 1)) ? ($iError) : (BitOR($iError, 1)))
		$iError = (__LO_VarsAreNull($iY)) ? ($iError) : ((__LO_IntIsBetween($oShape.Position.Y(), $iY - 1, $iY + 1)) ? ($iError) : (BitOR($iError, 2)))
	EndIf

	If ($oAnchor <> Null) Then
		If Not IsObj($oAnchor) Then Return SetError($__LO_STATUS_INPUT_ERROR, 4, 0)
		If Not ($oAnchor.supportsService("com.sun.star.sheet.Spreadsheet")) And Not ($oAnchor.supportsService("com.sun.star.sheet.SheetCell")) Then Return SetError($__LO_STATUS_INPUT_ERROR, 5, 0)
		If ($oShape.Anchor.Spreadsheet.RangeAddress.Sheet() <> $oAnchor.Spreadsheet.RangeAddress.Sheet()) Then Return SetError($__LO_STATUS_INPUT_ERROR, 6, 0)

		If $oAnchor.supportsService("com.sun.star.sheet.Spreadsheet") Then $oShape.ResizeWithCell = False

		$oShape.Anchor = $oAnchor
		$iError = (__LOCalc_RangeAddressIsSame($oShape.Anchor.Spreadsheet.RangeAddress(), $oAnchor.Spreadsheet.RangeAddress())) ? ($iError) : (BitOR($iError, 4))
	EndIf

	If ($bResizeWithCell <> Null) Then
		If Not IsBool($bResizeWithCell) Then Return SetError($__LO_STATUS_INPUT_ERROR, 7, 0)
		If ($bResizeWithCell = True) And Not $oShape.Anchor.supportsService("com.sun.star.sheet.SheetCell") Then Return SetError($__LO_STATUS_INPUT_ERROR, 8, 0)

		$oShape.ResizeWithCell = $bResizeWithCell
		$iError = ($oShape.ResizeWithCell() = $bResizeWithCell) ? ($iError) : (BitOR($iError, 8))
	EndIf

	If ($bProtectPos <> Null) Then
		If Not IsBool($bProtectPos) Then Return SetError($__LO_STATUS_INPUT_ERROR, 9, 0)

		$oShape.MoveProtect = $bProtectPos
		$iError = ($oShape.MoveProtect() = $bProtectPos) ? ($iError) : (BitOR($iError, 16))
	EndIf

	Return ($iError > 0) ? (SetError($__LO_STATUS_PROP_SETTING_ERROR, $iError, 0)) : (SetError($__LO_STATUS_SUCCESS, 0, 1))
EndFunc   ;==>_LOCalc_ShapePosition

; #FUNCTION# ====================================================================================================================
; Name ..........: _LOCalc_ShapeRotateSlant
; Description ...: Set or retrieve Rotation and Slant settings for a Shape.
; Syntax ........: _LOCalc_ShapeRotateSlant(ByRef $oShape[, $nRotate = Null[, $nSlant = Null]])
; Parameters ....: $oShape              - A Shape object returned by a previous _LOCalc_ShapeInsert, or _LOCalc_ShapeGetObjByName function.
;                  $nRotate             - [optional] (0-359.99) Default is Null. The Degrees to rotate the shape. See remarks.
;                  $nSlant              - [optional] (-89-89.00) Default is Null. The Degrees to slant the shape. See remarks.
; Return values .: Success: 1 or Array.
;                  @Error: 0, @Extended: 0, Return: 1 = Success. Settings were successfully set.
;                  @Error: 0, @Extended: 1, Return: Array = Success. All optional parameters were called with Null, returning current settings in a 2 Element Array with values in order of function parameters.
;                  Failure: 0 and sets @Error and @Extended to non-zero.
;                  --Input Errors--
;                  @Error: 1, @Extended: 1 = $oShape not an Object.
;                  @Error: 1, @Extended: 2 = $nRotate not a Number, less than 0 or greater than 359.99.
;                  @Error: 1, @Extended: 3 = $nSlant not a Number, less than -89 or greater than 89.00.
;                  --Property Setting Errors--
;                  @Error: 4, @Extended: ? = Some settings were not successfully set. Use BitAND to test @Extended for following values:
;                  |                               1 = Error setting $nRotate
;                  |                               2 = Error setting $nSlant
; Author ........: donnyh13
; Modified ......:
; Remarks .......: If you attempt to apply rotation to an already slanted Shape, or vice versa, a property setting error will occur, and the values will be very inaccurately applied.
;                  This function uses the deprecated LibreOffice methods RotateAngle, and ShearAngle, and may stop working in future LibreOffice versions, after 7.3.4.2.
;                  At the present time Control Point settings are not included as they are too complex to manipulate.
;                  At the present time Corner Radius setting is not included, as I was unable to identify a shape that utilized this setting.
;                  To retrieve the current value(s): Omit all optional parameters, or pass Null for each parameter.
;                  To skip parameters: Pass the Null keyword to any optional parameter.
; Related .......: _LOCalc_ShapePosition
; Link ..........:
; Example .......: Yes
; ===============================================================================================================================
Func _LOCalc_ShapeRotateSlant(ByRef $oShape, $nRotate = Null, $nSlant = Null)
	Local $oCOM_ErrorHandler = ObjEvent("AutoIt.Error", __LOCalc_InternalComErrorHandler)
	#forceref $oCOM_ErrorHandler

	Local $aiShape[2]
	Local $iError = 0

	If Not IsObj($oShape) Then Return SetError($__LO_STATUS_INPUT_ERROR, 1, 0)

	If __LO_VarsAreNull($nRotate, $nSlant) Then
		__LO_ArrayFill($aiShape, ($oShape.RotateAngle() / 100), ($oShape.ShearAngle() / 100)) ; Divide by 100 to match L.O. values.

		Return SetError($__LO_STATUS_SUCCESS, 1, $aiShape)
	EndIf

	If ($nRotate <> Null) Then
		If Not __LO_NumIsBetween($nRotate, 0, 359.99) Then Return SetError($__LO_STATUS_INPUT_ERROR, 2, 0)

		$oShape.RotateAngle = ($nRotate * 100) ; * 100 to match L.O. Values.
		$iError = (__LO_NumIsBetween(($oShape.RotateAngle() / 100), $nRotate - 1, $nRotate + 1)) ? ($iError) : (BitOR($iError, 1))
	EndIf

	If ($nSlant <> Null) Then
		If Not __LO_NumIsBetween($nSlant, -89, 89) Then Return SetError($__LO_STATUS_INPUT_ERROR, 3, 0)

		$oShape.ShearAngle = ($nSlant * 100) ; * 100 to match L.O. Values.
		$iError = (__LO_NumIsBetween(($oShape.ShearAngle() / 100), $nSlant - 1, $nSlant + 1)) ? ($iError) : (BitOR($iError, 2))
	EndIf

	Return ($iError > 0) ? (SetError($__LO_STATUS_PROP_SETTING_ERROR, $iError, 0)) : (SetError($__LO_STATUS_SUCCESS, 0, 1))
EndFunc   ;==>_LOCalc_ShapeRotateSlant

; #FUNCTION# ====================================================================================================================
; Name ..........: _LOCalc_ShapesGetNames
; Description ...: Retrieve an array of Shape names contained in a Sheet.
; Syntax ........: _LOCalc_ShapesGetNames(ByRef $oSheet)
; Parameters ....: $oSheet              - A Sheet object returned by a previous _LOCalc_SheetAdd, _LOCalc_SheetActive, _LOCalc_SheetCopy, or _LOCalc_SheetGetObjByName function.
; Return values .: Success: 2D Array
;                  @Error: 0, @Extended: ?, Return: Array = Success. Returning 2D Array of Shape names contained in a Sheet, the first column ($aArray[0][0] contains the shape name, the second column ($aArray[0][1] contains the shape's Type. See Remarks.
;                  Failure: 0 and sets @Error and @Extended to non-zero.
;                  --Input Errors--
;                  @Error: 1, @Extended: 1 = $oSheet not an Object.
;                  --Processing Errors--
;                  @Error: 3, @Extended: 1 = Error retrieving Shapes Object.
; Author ........: donnyh13
; Modified ......:
; Remarks .......: The Shape type identifies what type of shape object it is, as there can be multiple things counted as "Shapes", such as Text Frames etc.
;                  I have found the following types being returned,
;                  - For real shapes (Smileys, lines etc): "com.sun.star.drawing.CustomShape", "com.sun.star.drawing.EllipseShape", "com.sun.star.drawing.OpenBezierShape", "com.sun.star.drawing.ClosedBezierShape", "com.sun.star.drawing.LineShape", "com.sun.star.drawing.PolyPolygonShape".
;                  - Images, Charts and Text Frames: FrameShape.
;                  - Text Box: com.sun.star.drawing.TextShape.
;                  - Form Controls: com.sun.star.drawing.ControlShape.
;                  There may be other return types I haven't found yet.
;                  Images inserted into the Sheet are also listed as TextFrames in the shapes category. There isn't an easy way to differentiate between them yet, see _LOCalc_FramesGetNames, to search for Frames in the shapes category.
; Related .......: _LOCalc_ShapeGetObjByName, _LOCalc_ShapeExists
; Link ..........:
; Example .......: Yes
; ===============================================================================================================================
Func _LOCalc_ShapesGetNames(ByRef $oSheet)
	Local $oCOM_ErrorHandler = ObjEvent("AutoIt.Error", __LOCalc_InternalComErrorHandler)
	#forceref $oCOM_ErrorHandler

	Local $asShapeNames[0][2]
	Local $oShapes

	If Not IsObj($oSheet) Then Return SetError($__LO_STATUS_INPUT_ERROR, 1, 0)

	$oShapes = $oSheet.DrawPage()
	If Not IsObj($oShapes) Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 1, 0)

	If $oShapes.hasElements() Then
		ReDim $asShapeNames[$oShapes.getCount()][2]
		For $i = 0 To $oShapes.getCount() - 1
			$asShapeNames[$i][0] = $oShapes.getByIndex($i).Name()
			$asShapeNames[$i][1] = $oShapes.getByIndex($i).ShapeType()

			Sleep((IsInt($i / $__LOCCONST_SLEEP_DIV) ? (10) : (0)))
		Next
	EndIf

	Return SetError($__LO_STATUS_SUCCESS, UBound($asShapeNames), $asShapeNames)
EndFunc   ;==>_LOCalc_ShapesGetNames

; #FUNCTION# ====================================================================================================================
; Name ..........: _LOCalc_ShapeSize
; Description ...: Set or Retrieve Shape Size related settings.
; Syntax ........: _LOCalc_ShapeSize(ByRef $oShape[, $iWidth = Null[, $iHeight = Null[, $bProtectSize = Null]]])
; Parameters ....: $oShape              - A Shape object returned by a previous _LOCalc_ShapeInsert, or _LOCalc_ShapeGetObjByName function.
;                  $iWidth              - [optional] Default is Null. The width of the Shape, in Hundredths of a Millimeter (HMM). Min. 51.
;                  $iHeight             - [optional] Default is Null. The height of the Shape, in Hundredths of a Millimeter (HMM). Min. 51.
;                  $bProtectSize        - [optional] Default is Null. If True, Locks the size of the Shape.
; Return values .: Success: 1 or Array.
;                  @Error: 0, @Extended: 0, Return: 1 = Success. Settings were successfully set.
;                  @Error: 0, @Extended: 1, Return: Array = Success. All optional parameters were called with Null, returning current settings in a 3 Element Array with values in order of function parameters.
;                  Failure: 0 and sets @Error and @Extended to non-zero.
;                  --Input Errors--
;                  @Error: 1, @Extended: 1 = $oShape not an Object.
;                  @Error: 1, @Extended: 2 = $iWidth not an Integer, or less than 51.
;                  @Error: 1, @Extended: 3 = $iHeight not an Integer, or less than 51.
;                  @Error: 1, @Extended: 4 = $bProtectSize not a Boolean.
;                  --Processing Errors--
;                  @Error: 3, @Extended: 1 = Failed to retrieve Shape Structure.
;                  --Property Setting Errors--
;                  @Error: 4, @Extended: ? = Some settings were not successfully set. Use BitAND to test @Extended for the following values:
;                  |                               1 = Error setting $iWidth
;                  |                               2 = Error setting $iHeight
;                  |                               4 = Error setting $bProtectSize
; Author ........: donnyh13
; Modified ......:
; Remarks .......: To retrieve the current value(s): Omit all optional parameters, or pass Null for each parameter.
;                  To skip parameters: Pass the Null keyword to any optional parameter.
;                  I have skipped "Keep Ratio", as currently it seems unable to be set for shapes.
; Related .......: _LO_UnitConvert, _LOCalc_ShapeTypePosition, _LOCalc_ShapePosition
; Link ..........:
; Example .......: Yes
; ===============================================================================================================================
Func _LOCalc_ShapeSize(ByRef $oShape, $iWidth = Null, $iHeight = Null, $bProtectSize = Null)
	Local $oCOM_ErrorHandler = ObjEvent("AutoIt.Error", __LOCalc_InternalComErrorHandler)
	#forceref $oCOM_ErrorHandler

	Local $iError = 0
	Local $avSize[3]
	Local $tSize

	If Not IsObj($oShape) Then Return SetError($__LO_STATUS_INPUT_ERROR, 1, 0)

	$tSize = $oShape.Size()
	If Not IsObj($tSize) Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 1, 0)

	If __LO_VarsAreNull($iWidth, $iHeight, $bProtectSize) Then
		__LO_ArrayFill($avSize, $tSize.Width(), $tSize.Height(), $oShape.SizeProtect())

		Return SetError($__LO_STATUS_SUCCESS, 1, $avSize)
	EndIf

	If ($iWidth <> Null) Or ($iHeight <> Null) Then
		If ($iWidth <> Null) Then ; Min 51
			If Not __LO_IntIsBetween($iWidth, 51) Then Return SetError($__LO_STATUS_INPUT_ERROR, 2, 0)

			$tSize.Width = $iWidth
		EndIf

		If ($iHeight <> Null) Then
			If Not __LO_IntIsBetween($iHeight, 51) Then Return SetError($__LO_STATUS_INPUT_ERROR, 3, 0)

			$tSize.Height = $iHeight
		EndIf

		$oShape.Size = $tSize

		$iError = (__LO_VarsAreNull($iWidth)) ? ($iError) : ((__LO_IntIsBetween($oShape.Size.Width(), $iWidth - 1, $iWidth + 1)) ? ($iError) : (BitOR($iError, 1)))
		$iError = (__LO_VarsAreNull($iHeight)) ? ($iError) : ((__LO_IntIsBetween($oShape.Size.Height(), $iHeight - 1, $iHeight + 1)) ? ($iError) : (BitOR($iError, 2)))
	EndIf

	If ($bProtectSize <> Null) Then
		If Not IsBool($bProtectSize) Then Return SetError($__LO_STATUS_INPUT_ERROR, 4, 0)

		$oShape.SizeProtect = $bProtectSize
		$iError = ($oShape.SizeProtect() = $bProtectSize) ? ($iError) : (BitOR($iError, 4))
	EndIf

	Return ($iError > 0) ? (SetError($__LO_STATUS_PROP_SETTING_ERROR, $iError, 0)) : (SetError($__LO_STATUS_SUCCESS, 0, 1))
EndFunc   ;==>_LOCalc_ShapeSize

; #FUNCTION# ====================================================================================================================
; Name ..........: _LOCalc_ShapeTextBox
; Description ...: Activate, Set, and Retrieve Shape TextBox settings.
; Syntax ........: _LOCalc_ShapeTextBox(ByRef $oShape[, $sContent = Null]])
; Parameters ....: $oShape              - A Shape object returned by a previous _LOCalc_ShapeInsert, or _LOCalc_ShapeGetObjByName function.
;                  $sContent            - [optional] Default is Null. The Text content of the Shape's TextBox.
; Return values .: Success: 1 or String.
;                  @Error: 0, @Extended: 0, Return: 1 = Success. Settings were successfully set.
;                  @Error: 0, @Extended: 1, Return: String = Success. All optional parameters were called with Null, returning current value as a String.
;                  Failure: 0 and sets @Error and @Extended to non-zero.
;                  --Input Errors--
;                  @Error: 1, @Extended: 1 = $oShape not an Object.
;                  @Error: 1, @Extended: 2 = $sContent not a String.
;                  --Processing Errors--
;                  @Error: 3, @Extended: 1 = Shape called in $oShape does not support "com.sun.star.drawing.CustomShape", and does not support adding a TextBox.
;                  @Error: 3, @Extended: 2 = Failed to retrieve current Shape string value.
;                  --Property Setting Errors--
;                  @Error: 4, @Extended: ? = Some settings were not successfully set. Use BitAND to test @Extended for following values:
;                  |                               1 = Error setting $sContent
; Author ........: donnyh13
; Modified ......:
; Remarks .......: The following shapes do not support adding a TextBox:
;                  - $LOC_SHAPE_TYPE_LINE_LINE, $LOC_SHAPE_TYPE_LINE_FREEFORM_LINE, $LOC_SHAPE_TYPE_LINE_FREEFORM_LINE_FILLED, $LOC_SHAPE_TYPE_LINE_CURVE, $LOC_SHAPE_TYPE_LINE_CURVE_FILLED, $LOC_SHAPE_TYPE_LINE_POLYGON, $LOC_SHAPE_TYPE_LINE_POLYGON_45, $LOC_SHAPE_TYPE_LINE_POLYGON_45_FILLED.
;                  - $LOC_SHAPE_TYPE_BASIC_CIRCLE_SEGMENT, $LOC_SHAPE_TYPE_BASIC_ARC.
;                  To prevent accidental and unwanted newlines, @CRLF is automatically replaced with @CR to match LibreOffice's newline style.
;                  To retrieve the current value(s): Omit all optional parameters, or pass Null for each parameter.
; Related .......:
; Link ..........:
; Example .......: Yes
; ===============================================================================================================================
Func _LOCalc_ShapeTextBox(ByRef $oShape, $sContent = Null)
	Local $oCOM_ErrorHandler = ObjEvent("AutoIt.Error", __LOCalc_InternalComErrorHandler)
	#forceref $oCOM_ErrorHandler

	Local $iError = 0
	Local $sCurrVal

	If Not IsObj($oShape) Then Return SetError($__LO_STATUS_INPUT_ERROR, 1, 0)
	If ($oShape.ShapeType <> "com.sun.star.drawing.CustomShape") Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 1, 0)

	If __LO_VarsAreNull($sContent) Then
		$sCurrVal = $oShape.String()
		If Not IsString($sCurrVal) Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 2, 0)

		Return SetError($__LO_STATUS_SUCCESS, 1, $sCurrVal)
	EndIf

	If Not IsString($sContent) Then Return SetError($__LO_STATUS_INPUT_ERROR, 2, 0)

	; Exchange CRLF for CR to prevent errors.
	$sContent = StringRegExpReplace($sContent, @CRLF, @CR)

	$oShape.String = $sContent

	; Strip @CR / @LF from both to compare, otherwise they don't match.
	$iError = (StringRegExpReplace($oShape.String(), @CR & "|" & @LF, "") = StringRegExpReplace($sContent, @CR & "|" & @LF, "")) ? ($iError) : (BitOR($iError, 1))

	Return ($iError > 0) ? (SetError($__LO_STATUS_PROP_SETTING_ERROR, $iError, 0)) : (SetError($__LO_STATUS_SUCCESS, 0, 1))
EndFunc   ;==>_LOCalc_ShapeTextBox

; #FUNCTION# ====================================================================================================================
; Name ..........: _LOCalc_ShapeTextColumns
; Description ...: Set or Retrieve Shape Text Column settings.
; Syntax ........: _LOCalc_ShapeTextColumns(ByRef $oDoc, ByRef $oShape[, $iColumns = Null[, $iSpacing = Null]])
; Parameters ....: $oShape              - A Shape object returned by a previous _LOCalc_ShapeInsert, or _LOCalc_ShapeGetObjByName function.
;                  $iColumns            - [optional] (1-16) Default is Null. The number of columns to break the text area into.
;                  $iSpacing            - [optional] Default is Null. The amount of spacing between the columns, in Hundredths of a Millimeter (HMM).
; Return values .: Success: 1 or Array
;                  @Error: 0, @Extended: 0, Return: 1 = Success. Settings were successfully set.
;                  @Error: 0, @Extended: 1, Return: Array = Success. All optional parameters were called with Null, returning current settings in a 2 Element Array with values in order of function parameters.
;                  Failure: 0 and sets @Error and @Extended to non-zero.
;                  --Input Errors--
;                  @Error: 1, @Extended: 1 = $oShape not an Object.
;                  @Error: 1, @Extended: 2 = $iColumns not an Integer, less than 0 or greater than 16.
;                  @Error: 1, @Extended: 3 = $iSpacing not an Integer, or less than 0.
;                  --Initialization Errors--
;                  @Error: 2, @Extended: 1 = Failed to create "com.sun.star.text.TextColumns" Object.
;                  --Processing Errors--
;                  @Error: 3, @Extended: 1 = Failed to retrieve parent DrawPage Object.
;                  @Error: 3, @Extended: 2 = Failed to retrieve parent Document Object.
;                  @Error: 3, @Extended: 3 = Retrieved Document Object isn't the expected type of Object.
;                  @Error: 3, @Extended: 4 = Failed to retrieve Sheet Object.
;                  @Error: 3, @Extended: 5 = Failed to identify parent Sheet.
;                  @Error: 3, @Extended: 6 = Failed to retrieve Text Columns Object.
;                  --Property Setting Errors--
;                  @Error: 4, @Extended: ? = Some settings were not successfully set. Use BitAND to test @Extended for following values:
;                  |                               1 = Error setting $iColumns
;                  |                               2 = Error setting $iSpacing
; Author ........: donnyh13
; Modified ......:
; Remarks .......: To retrieve the current value(s): Omit all optional parameters, or pass Null for each parameter.
;                  To skip parameters: Pass the Null keyword to any optional parameter.
; Related .......: _LO_UnitConvert
; Link ..........:
; Example .......: Yes
; ===============================================================================================================================
Func _LOCalc_ShapeTextColumns(ByRef $oShape, $iColumns = Null, $iSpacing = Null)
	Local $oCOM_ErrorHandler = ObjEvent("AutoIt.Error", __LOCalc_InternalComErrorHandler)
	#forceref $oCOM_ErrorHandler

	Local $oTextColumns, $oDrawPage, $oSheet, $oParentSheet, $oDoc
	Local $aiColumn[2]
	Local $iError = 0

	If Not IsObj($oShape) Then Return SetError($__LO_STATUS_INPUT_ERROR, 1, 0)

	$oTextColumns = $oShape.TextColumns()

	If ($oTextColumns = "") Then ; If Columns haven't been set before, Text Columns is Null/empty string, I have to create a Text Columns Object and then insert it.

		$oDrawPage = $oShape.getParent() ; Identify the parent document. Also need to identify parent sheet. Obtain the draw page Object, and then cycle through the sheets in the doc till I find the same draw page Object to identify the parent sheet.
		If Not IsObj($oDrawPage) Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 1, 0)

		$oDoc = $oDrawPage.Forms.getParent()
		If Not IsObj($oDoc) Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 2, 0)
		If Not $oDoc.supportsService("com.sun.star.sheet.SpreadsheetDocument") Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 3, 0)

		For $i = 0 To $oDoc.Sheets.getCount() - 1
			$oSheet = $oDoc.Sheets.getByIndex($i)
			If Not IsObj($oSheet) Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 4, 0)

			If ($oDrawPage = $oSheet.DrawPage()) Then ; This sheet contains the same draw page Object, so it is the parent Sheet.
				$oParentSheet = $oSheet
				ExitLoop
			EndIf
		Next

		If Not IsObj($oParentSheet) Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 5, 0)

		$oTextColumns = $oDoc.createInstance("com.sun.star.text.TextColumns")
		If Not IsObj($oTextColumns) Then Return SetError($__LO_STATUS_INIT_ERROR, 1, 0)

		$oTextColumns.ColumnCount = 1
		$oShape.TextColumns = $oTextColumns
		$oTextColumns = $oShape.TextColumns()
	EndIf

	If Not IsObj($oTextColumns) Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 6, 0)

	If __LO_VarsAreNull($iColumns, $iSpacing) Then
		__LO_ArrayFill($aiColumn, $oTextColumns.ColumnCount(), $oTextColumns.AutomaticDistance())

		Return SetError($__LO_STATUS_SUCCESS, 1, $aiColumn)
	EndIf

	If ($iColumns <> Null) Then
		If Not __LO_IntIsBetween($iColumns, 1, 16) Then Return SetError($__LO_STATUS_INPUT_ERROR, 2, 0)

		$oTextColumns.ColumnCount = $iColumns
	EndIf

	If ($iSpacing <> Null) Then
		If Not __LO_IntIsBetween($iSpacing, 0, $iSpacing) Then Return SetError($__LO_STATUS_INPUT_ERROR, 3, 0)

		$oTextColumns.AutomaticDistance = $iSpacing
	EndIf

	$oShape.TextColumns = $oTextColumns

	$iError = (__LO_VarsAreNull($iColumns)) ? ($iError) : (($oShape.TextColumns.ColumnCount() = $iColumns) ? ($iError) : (BitOR($iError, 1)))
	$iError = (__LO_VarsAreNull($iSpacing)) ? ($iError) : ((__LO_IntIsBetween($oShape.TextColumns.AutomaticDistance(), $iSpacing - 1, $iSpacing + 1)) ? ($iError) : (BitOR($iError, 1)))

	Return ($iError > 0) ? (SetError($__LO_STATUS_PROP_SETTING_ERROR, $iError, 0)) : (SetError($__LO_STATUS_SUCCESS, 0, 1))
EndFunc   ;==>_LOCalc_ShapeTextColumns

; #FUNCTION# ====================================================================================================================
; Name ..........: _LOCalc_ShapeTextSettings
; Description ...: Set or Retrieve Shape Text settings.
; Syntax ........: _LOCalc_ShapeTextSettings(ByRef $oShape[, $bWordWrap = Null[, $bResizeShape = Null[, $iLeft = Null[, $iRight = Null[, $iTop = Null[, $iBottom = Null]]]]]])
; Parameters ....: $oShape              - A Shape object returned by a previous _LOCalc_ShapeInsert, or _LOCalc_ShapeGetObjByName function.
;                  $bWordWrap           - [optional] Default is Null. If True, Wraps the text to fit inside the shape.
;                  $bResizeShape        - [optional] Default is Null. If True, Resizes a custom shape to fit the text that you enter.
;                  $iLeft               - [optional] Default is Null. The amount of space between the left edge of the Shape and the text. Set in Hundredths of a Millimeter (HMM).
;                  $iRight              - [optional] Default is Null. The amount of space between the Right edge of the Shape and the text. Set in Hundredths of a Millimeter (HMM).
;                  $iTop                - [optional] Default is Null. The amount of space between the Top edge of the Shape and the text. Set in Hundredths of a Millimeter (HMM).
;                  $iBottom             - [optional] Default is Null. The amount of space between the Bottom edge of the Shape and the text. Set in Hundredths of a Millimeter (HMM).
; Return values .: Success: 1 or Array
;                  @Error: 0, @Extended: 0, Return: 1 = Success. Settings were successfully set.
;                  @Error: 0, @Extended: 1, Return: Array = Success. All optional parameters were called with Null, returning current settings in a 6 Element Array with values in order of function parameters.
;                  Failure: 0 and sets @Error and @Extended to non-zero.
;                  --Input Errors--
;                  @Error: 1, @Extended: 1 = $oShape not an Object.
;                  @Error: 1, @Extended: 2 = $bWordWrap not a Boolean.
;                  @Error: 1, @Extended: 3 = $bResizeShape not a Boolean.
;                  @Error: 1, @Extended: 4 = $iLeft not an Integer.
;                  @Error: 1, @Extended: 5 = $iRight not an Integer.
;                  @Error: 1, @Extended: 6 = $iTop not an Integer.
;                  @Error: 1, @Extended: 7 = $iBottom not an Integer.
;                  --Property Setting Errors--
;                  @Error: 4, @Extended: ? = Some settings were not successfully set. Use BitAND to test @Extended for the following values:
;                  |                               1 = Error setting $bWordWrap
;                  |                               2 = Error setting $bResizeShape
;                  |                               4 = Error setting $iLeft
;                  |                               8 = Error setting $iRight
;                  |                               16 = Error setting $iTop
;                  |                               32 = Error setting $iBottom
; Author ........: donnyh13
; Modified ......:
; Remarks .......: To retrieve the current value(s): Omit all optional parameters, or pass Null for each parameter.
;                  To skip parameters: Pass the Null keyword to any optional parameter.
; Related .......: _LO_UnitConvert
; Link ..........:
; Example .......: Yes
; ===============================================================================================================================
Func _LOCalc_ShapeTextSettings(ByRef $oShape, $bWordWrap = Null, $bResizeShape = Null, $iLeft = Null, $iRight = Null, $iTop = Null, $iBottom = Null)
	Local $oCOM_ErrorHandler = ObjEvent("AutoIt.Error", __LOCalc_InternalComErrorHandler)
	#forceref $oCOM_ErrorHandler

	Local $iError = 0
	Local $avWrap[6]

	If Not IsObj($oShape) Then Return SetError($__LO_STATUS_INPUT_ERROR, 1, 0)

	If __LO_VarsAreNull($bWordWrap, $bResizeShape, $iLeft, $iRight, $iTop, $iBottom) Then
		__LO_ArrayFill($avWrap, $oShape.TextWordWrap(), $oShape.TextAutoGrowHeight(), $oShape.TextLeftDistance(), $oShape.TextRightDistance(), $oShape.TextUpperDistance(), $oShape.TextLowerDistance())

		Return SetError($__LO_STATUS_SUCCESS, 1, $avWrap)
	EndIf

	If ($bWordWrap <> Null) Then
		If Not IsBool($bWordWrap) Then Return SetError($__LO_STATUS_INPUT_ERROR, 2, 0)

		$oShape.TextWordWrap = $bWordWrap
		$iError = ($oShape.TextWordWrap() = $bWordWrap) ? ($iError) : (BitOR($iError, 1))
	EndIf

	If ($bResizeShape <> Null) Then
		If Not IsBool($bResizeShape) Then Return SetError($__LO_STATUS_INPUT_ERROR, 3, 0)

		$oShape.TextAutoGrowHeight = $bResizeShape
		$iError = ($oShape.TextAutoGrowHeight() = $bResizeShape) ? ($iError) : (BitOR($iError, 2))
	EndIf

	If ($iLeft <> Null) Then
		If Not IsInt($iLeft) Then Return SetError($__LO_STATUS_INPUT_ERROR, 4, 0)

		$oShape.TextLeftDistance = $iLeft
		$iError = (__LO_IntIsBetween($oShape.TextLeftDistance(), $iLeft - 1, $iLeft + 1)) ? ($iError) : (BitOR($iError, 4))
	EndIf

	If ($iRight <> Null) Then
		If Not IsInt($iRight) Then Return SetError($__LO_STATUS_INPUT_ERROR, 5, 0)

		$oShape.TextRightDistance = $iRight
		$iError = (__LO_IntIsBetween($oShape.TextRightDistance(), $iRight - 1, $iRight + 1)) ? ($iError) : (BitOR($iError, 8))
	EndIf

	If ($iTop <> Null) Then
		If Not IsInt($iTop) Then Return SetError($__LO_STATUS_INPUT_ERROR, 6, 0)

		$oShape.TextUpperDistance = $iTop
		$iError = (__LO_IntIsBetween($oShape.TextUpperDistance(), $iTop - 1, $iTop + 1)) ? ($iError) : (BitOR($iError, 16))
	EndIf

	If ($iBottom <> Null) Then
		If Not IsInt($iBottom) Then Return SetError($__LO_STATUS_INPUT_ERROR, 7, 0)

		$oShape.TextLowerDistance = $iBottom
		$iError = (__LO_IntIsBetween($oShape.TextLowerDistance(), $iBottom - 1, $iBottom + 1)) ? ($iError) : (BitOR($iError, 32))
	EndIf

	Return ($iError > 0) ? (SetError($__LO_STATUS_PROP_SETTING_ERROR, $iError, 0)) : (SetError($__LO_STATUS_SUCCESS, 0, 1))
EndFunc   ;==>_LOCalc_ShapeTextSettings
