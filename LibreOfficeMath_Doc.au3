#AutoIt3Wrapper_Au3Check_Parameters=-d -w 1 -w 2 -w 3 -w 4 -w 5 -w 6 -w 7

#Tidy_Parameters=/sf /reel /tcl=1
#include-once

; Main LibreOffice Includes
#include "LibreOffice_Constants.au3"
#include "LibreOffice_Helper.au3"
#include "LibreOffice_Internal.au3"

; Common includes for Math
#include "LibreOfficeMath_Internal.au3"
#include "LibreOfficeMath_Constants.au3"

; Other includes for Math

; #INDEX# =======================================================================================================================
; Title .........: LibreOffice UDF
; AutoIt Version : v3.3.16.1
; Description ...: Provides basic functionality through AutoIt for Creating, Modifying, Closing, Saving, etc. L.O. Math documents.
; Author(s) .....: donnyh13, mLipok
; Dll ...........:
;
; ===============================================================================================================================

; #CURRENT# =====================================================================================================================
; _LOMath_DocClose
; _LOMath_DocConnect
; _LOMath_DocCreate
; _LOMath_DocEvents
; _LOMath_DocExecuteDispatch
; _LOMath_DocExport
; _LOMath_DocGetName
; _LOMath_DocGetPath
; _LOMath_DocHasPath
; _LOMath_DocIsActive
; _LOMath_DocIsModified
; _LOMath_DocIsReadOnly
; _LOMath_DocMaximize
; _LOMath_DocMinimize
; _LOMath_DocOpen
; _LOMath_DocPosAndSize
; _LOMath_DocRedo
; _LOMath_DocRedoClear
; _LOMath_DocRedoCurActionTitle
; _LOMath_DocRedoGetAllActionTitles
; _LOMath_DocRedoIsPossible
; _LOMath_DocSave
; _LOMath_DocSaveAs
; _LOMath_DocToFront
; _LOMath_DocUndo
; _LOMath_DocUndoClear
; _LOMath_DocUndoCurActionTitle
; _LOMath_DocUndoGetAllActionTitles
; _LOMath_DocUndoIsPossible
; _LOMath_DocVisible
; ===============================================================================================================================

; #FUNCTION# ====================================================================================================================
; Name ..........: _LOMath_DocClose
; Description ...: Close an existing Math Document, returning its save path if applicable.
; Syntax ........: _LOMath_DocClose(ByRef $oDoc[, $bSaveChanges = True[, $sSaveName = ""[, $bDeliverOwnership = True]]])
; Parameters ....: $oDoc                - A Document object returned by a previous _LOMath_DocOpen, _LOMath_DocConnect, or _LOMath_DocCreate function.
;                  $bSaveChanges        - [optional] Default is True. If True, saves changes if any were made before closing. See remarks.
;                  $sSaveName           - [optional] Default is "". The file name to save the file as, if the file hasn't been saved before. See Remarks.
;                  $bDeliverOwnership   - [optional] Default is True. If True, deliver ownership of the document Object from the script to LibreOffice, recommended is True.
; Return values .: Success: String
;                  @Error: 0, @Extended: 1, Return: String = Success, Document was successfully closed, and was saved to the returned file Path.
;                  @Error: 0, @Extended: 2, Return: String = Success, Document was successfully closed, document's changes were saved to its existing location.
;                  @Error: 0, @Extended: 3, Return: String = Success, Document was successfully closed, document either had no changes to save, or $bSaveChanges was called with False. If document had a save location, or if document was saved to a location, it is returned, else an empty string is returned.
;                  Failure: 0 and sets @Error and @Extended to non-zero.
;                  --Input Errors--
;                  @Error: 1, @Extended: 1 = $oDoc not an Object.
;                  @Error: 1, @Extended: 2 = $bSaveChanges not a Boolean.
;                  @Error: 1, @Extended: 3 = $sSaveName not a String.
;                  @Error: 1, @Extended: 4 = $bDeliverOwnership not a Boolean.
;                  --Initialization Errors--
;                  @Error: 2, @Extended: 1 = Error while creating Filter Name properties.
;                  --Processing Errors--
;                  @Error: 3, @Extended: 1 = Path Conversion to L.O. URL Failed.
;                  @Error: 3, @Extended: 2 = Error while retrieving FilterName.
;                  @Error: 3, @Extended: 3 = Failed to close Document.
; Author ........: donnyh13
; Modified ......:
; Remarks .......: If $bSaveChanges is True and the document hasn't been saved yet, the document is saved to the desktop.
;                  If $sSaveName is undefined, it is saved as an .odf document to the desktop, named Year-Month-Day_Hour-Minute-Second.odf. $sSaveName may be a name only without an extension, in which case the file will be saved in .odf format. Or you may define your own format by including an extension, such as "Test.mml"
; Related .......: _LOMath_DocOpen, _LOMath_DocConnect, _LOMath_DocCreate, _LOMath_DocSaveAs, _LOMath_DocSave
; Link ..........:
; Example .......: Yes
; ===============================================================================================================================
Func _LOMath_DocClose(ByRef $oDoc, $bSaveChanges = True, $sSaveName = "", $bDeliverOwnership = True)
	Local $oCOM_ErrorHandler = ObjEvent("AutoIt.Error", __LOMath_InternalComErrorHandler)
	#forceref $oCOM_ErrorHandler

	Local $sDocPath = "", $sSavePath, $sFilterName
	Local $aArgs[1]

	If Not IsObj($oDoc) Then Return SetError($__LO_STATUS_INPUT_ERROR, 1, 0)
	If Not IsBool($bSaveChanges) Then Return SetError($__LO_STATUS_INPUT_ERROR, 2, 0)
	If Not IsString($sSaveName) Then Return SetError($__LO_STATUS_INPUT_ERROR, 3, 0)
	If Not IsBool($bDeliverOwnership) Then Return SetError($__LO_STATUS_INPUT_ERROR, 4, 0)

	If Not $oDoc.hasLocation() And ($bSaveChanges = True) Then
		$sSavePath = @DesktopDir & "\"
		If ($sSaveName = "") Or ($sSaveName = " ") Then
			$sSaveName = @YEAR & "-" & @MON & "-" & @MDAY & "_" & @HOUR & "-" & @MIN & "-" & @SEC & ".odf"
			$sFilterName = "math8"
		EndIf

		$sSavePath = _LO_PathConvert($sSavePath & $sSaveName, 1)
		If @error Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 1, 0)

		If $sFilterName = "" Then $sFilterName = __LOMath_FilterNameGet($sSavePath)
		If @error Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 2, 0)

		$aArgs[0] = __LO_SetPropertyValue("FilterName", $sFilterName)
		If @error Then Return SetError($__LO_STATUS_INIT_ERROR, 1, 0)
	EndIf

	If ($bSaveChanges = True) Then
		If $oDoc.hasLocation() Then
			$oDoc.store()
			$sDocPath = _LO_PathConvert($oDoc.getURL(), $LO_PATHCONV_PCPATH_RETURN)
			$oDoc.Close($bDeliverOwnership)

			If Not __LO_IsObjInvalid($oDoc) Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 3, 0)

			$oDoc = Null

			Return SetError($__LO_STATUS_SUCCESS, 2, $sDocPath)

		Else
			$oDoc.storeAsURL($sSavePath, $aArgs)
			$oDoc.Close($bDeliverOwnership)

			If Not __LO_IsObjInvalid($oDoc) Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 3, 0)

			$oDoc = Null

			Return SetError($__LO_STATUS_SUCCESS, 1, _LO_PathConvert($sSavePath, $LO_PATHCONV_PCPATH_RETURN))
		EndIf
	EndIf

	If $oDoc.hasLocation() Then $sDocPath = _LO_PathConvert($oDoc.getURL(), $LO_PATHCONV_PCPATH_RETURN)

	$oDoc.Close($bDeliverOwnership)

	If Not __LO_IsObjInvalid($oDoc) Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 3, 0)

	$oDoc = Null

	Return SetError($__LO_STATUS_SUCCESS, 3, $sDocPath)
EndFunc   ;==>_LOMath_DocClose

; #FUNCTION# ====================================================================================================================
; Name ..........: _LOMath_DocConnect
; Description ...: Connect to an already opened instance of LibreOffice Math.
; Syntax ........: _LOMath_DocConnect([$iMode = $LO_DOC_CONNECT_MODE_CURRENT[, $sSearch = ""[, $bCaseless = False]]])
; Parameters ....: $iMode               - [optional] (0-4) Default is $LO_DOC_CONNECT_MODE_CURRENT. The Connect mode. See Constants, $LO_DOC_CONNECT_MODE_* as defined in LibreOffice_Constants.au3.
;                  $sSearch             - [optional] Default is "". The Name, Title or Path of the Document to search for. See remarks.
;                  $bCaseless           - [optional] Default is False. If True, searches are caseless when using $LO_DOC_CONNECT_MODE_SEARCH_* flags.
; Return values .: Success: Object or Array.
;                  @Error: 0, @Extended: 1, Return: Object = Success, The Object for the current, or last active Math document is returned.
;                  @Error: 0, @Extended: 1, Return: Object = Success, The Object for the found Document with matching Name, Title or Path.
;                  @Error: 0, @Extended: ?, Return: Array = Success, An Array of all open LibreOffice Math Documents. @Extended is set to number of results. See remarks.
;                  Failure: 0 and sets @Error and @Extended to non-zero.
;                  --Input Errors--
;                  @Error: 1, @Extended: 1 = $iMode not an Integer, less than 0 or greater than 4. See Constants, $LO_DOC_CONNECT_MODE_* as defined in LibreOffice_Constants.au3.
;                  @Error: 1, @Extended: 2 = $sSearch not a String.
;                  @Error: 1, @Extended: 3 = $bCaseless not a Boolean.
;                  --Initialization Errors--
;                  @Error: 2, @Extended: 1 = Error creating ServiceManager object.
;                  @Error: 2, @Extended: 2 = Error creating Desktop object.
;                  @Error: 2, @Extended: 3 = Error creating enumeration of open documents.
;                  --Processing Errors--
;                  @Error: 3, @Extended: 1 = No open LibreOffice documents.
;                  @Error: 3, @Extended: 2 = Failed to retrieve Document Object.
;                  @Error: 3, @Extended: 3 = Failed to identify Document type.
;                  @Error: 3, @Extended: 4 = Error converting path to LibreOffice URL.
;                  @Error: 3, @Extended: 5 = Current Document not a Math Document.
;                  @Error: 3, @Extended: 6 = No matches found.
; Author ........: donnyh13
; Modified ......:
; Remarks .......: Only Math documents are searched or returned using any of the flags.
;                  The value used for $sSearch depends on the flag called in $iMode. It is ignored except for the $LO_DOC_CONNECT_MODE_SEARCH_* flags.
;                  If $iMode is called with $LO_DOC_CONNECT_MODE_SEARCH_TITLE, $sSearch must be the full Title with Office and Component name; e.g: "Test.odf — LibreOffice Math". This will be the same Title AutoIt would match or return from functions like WinGetTitle.
;                  If $iMode is called with $LO_DOC_CONNECT_MODE_SEARCH_NAME, $sSearch must be the Document's full name, without the extension; e.g: "Test".
;                  If $iMode is called with $LO_DOC_CONNECT_MODE_SEARCH_NAME_WITH_EXT, $sSearch must be the Document's name, with the extension; e.g: "Test.odf". If the Document hasn't been saved, just the name will work, e.g., "Untitled 1".
;                  If $iMode is called with $LO_DOC_CONNECT_MODE_SEARCH_PATH, $sSearch must be the full Path of the document (Name and extension included); e.g: "C:\file\Test.odf."
;                  The Connect All option returns a single columned array. ($aArray[0]), each result is stored in a separate row.
;                  -Row 1 contains the Object for that document. e.g. $aArray[0] = $oDoc
;                  -Row 2 contains the Object for the next document. e.g. $aArray[1] = $oDoc2. And so on.
; Related .......: _LOMath_DocOpen, _LOMath_DocClose, _LOMath_DocCreate
; Link ..........:
; Example .......: Yes
; ===============================================================================================================================
Func _LOMath_DocConnect($iMode = $LO_DOC_CONNECT_MODE_CURRENT, $sSearch = "", $bCaseless = False)
	Local $oCOM_ErrorHandler = ObjEvent("AutoIt.Error", __LOMath_InternalComErrorHandler)
	#forceref $oCOM_ErrorHandler

	Local $iCount = 0, $iDocType
	Local $aoConnectAll[0]
	Local $sCaseless = ""
	Local $oEnumDoc, $oDoc, $oServiceManager, $oDesktop

	If Not __LO_IntIsBetween($iMode, $LO_DOC_CONNECT_MODE_ALL, $LO_DOC_CONNECT_MODE_SEARCH_PATH) Then Return SetError($__LO_STATUS_INPUT_ERROR, 1, 0)
	If Not IsString($sSearch) Then Return SetError($__LO_STATUS_INPUT_ERROR, 2, 0)
	If Not IsBool($bCaseless) Then Return SetError($__LO_STATUS_INPUT_ERROR, 3, 0)

	$oServiceManager = __LO_ServiceManager()
	If Not IsObj($oServiceManager) Then Return SetError($__LO_STATUS_INIT_ERROR, 1, 0)

	$oDesktop = $oServiceManager.createInstance("com.sun.star.frame.Desktop")
	If Not IsObj($oDesktop) Then Return SetError($__LO_STATUS_INIT_ERROR, 2, 0)
	If Not $oDesktop.getComponents.hasElements() Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 1, 0) ; no L.O open

	Switch $iMode
		Case $LO_DOC_CONNECT_MODE_ALL
			$oEnumDoc = $oDesktop.getComponents.createEnumeration()
			If Not IsObj($oEnumDoc) Then Return SetError($__LO_STATUS_INIT_ERROR, 3, 0)

			While $oEnumDoc.hasMoreElements()
				$oDoc = $oEnumDoc.nextElement()
				If Not IsObj($oDoc) Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 2, 0)

				$iDocType = _LO_DocGetType($oDoc)
				If @error Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 3, 0) ; Failed to identify Doc type.

				If ($iDocType = $LO_DOC_TYPE_MATH) Then
					If (UBound($aoConnectAll) <= $iCount) Then ReDim $aoConnectAll[$iCount + 1]
					$aoConnectAll[$iCount] = $oDoc
					$iCount += 1
				EndIf
				Sleep((IsInt($iCount / $__LOMCONST_SLEEP_DIV) ? (10) : (0)))
			WEnd

			Return SetError($__LO_STATUS_SUCCESS, $iCount, $aoConnectAll)

		Case $LO_DOC_CONNECT_MODE_CURRENT
			$oDoc = $oDesktop.currentComponent()
			If Not IsObj($oDoc) Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 2, 0)

			$iDocType = _LO_DocGetType($oDoc)
			If @error Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 3, 0) ; Failed to identify Doc type.
			If ($iDocType <> $LO_DOC_TYPE_MATH) Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 5, 0) ; Not a Math Doc.

			Return SetError($__LO_STATUS_SUCCESS, 1, $oDoc)

		Case $LO_DOC_CONNECT_MODE_SEARCH_TITLE, $LO_DOC_CONNECT_MODE_SEARCH_NAME, $LO_DOC_CONNECT_MODE_SEARCH_NAME_WITH_EXT, $LO_DOC_CONNECT_MODE_SEARCH_PATH
			$sSearch = StringRegExpReplace($sSearch, "(^\s*|\s*$)", "") ; Strip leading and trailing spaces

			If $bCaseless Then $sCaseless = "(?i)"

			If ($iMode = $LO_DOC_CONNECT_MODE_SEARCH_PATH) Then
				$sSearch = _LO_PathConvert($sSearch, $LO_PATHCONV_OFFICE_RETURN) ; Convert to L.O File path.
				If @error Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 4, 0)
			EndIf

			$oEnumDoc = $oDesktop.getComponents.createEnumeration()
			If Not IsObj($oEnumDoc) Then Return SetError($__LO_STATUS_INIT_ERROR, 3, 0)

			While $oEnumDoc.hasMoreElements()
				$oDoc = $oEnumDoc.nextElement()
				If Not IsObj($oDoc) Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 2, 0)

				$iDocType = _LO_DocGetType($oDoc)
				If @error Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 3, 0) ; Failed to identify Doc type.

				If ($iDocType = $LO_DOC_TYPE_MATH) Then
					Switch $iMode
						Case $LO_DOC_CONNECT_MODE_SEARCH_TITLE
							; First make sure Current Controller is available (It wont be if Document is opened Hidden, in some Components.).
							If IsObj($oDoc.CurrentController()) And StringRegExp($oDoc.CurrentController.Frame.Title(), $sCaseless & "\Q" & $sSearch & "\E") Then

								Return SetError($__LO_STATUS_SUCCESS, 1, $oDoc)
							EndIf

						Case $LO_DOC_CONNECT_MODE_SEARCH_NAME
							; Allow space(s) after name in case user put some in the Document name.
							; Add additional capture for Extension to just match the name the user put in, else force match at end of String for unsaved Documents.
							If StringRegExp($oDoc.Title(), $sCaseless & "\Q" & $sSearch & "\E\s*(\.\w+)?$") Then

								Return SetError($__LO_STATUS_SUCCESS, 1, $oDoc)
							EndIf

						Case $LO_DOC_CONNECT_MODE_SEARCH_NAME_WITH_EXT
							If StringRegExp($oDoc.Title(), $sCaseless & "\Q" & $sSearch & "\E") Then

								Return SetError($__LO_STATUS_SUCCESS, 1, $oDoc)
							EndIf

						Case $LO_DOC_CONNECT_MODE_SEARCH_PATH
							If StringRegExp($oDoc.getURL(), $sCaseless & "\Q" & $sSearch & "\E") Then

								Return SetError($__LO_STATUS_SUCCESS, 1, $oDoc)
							EndIf
					EndSwitch
				EndIf
			WEnd
	EndSwitch

	Return SetError($__LO_STATUS_PROCESSING_ERROR, 6, 0) ; No matches
EndFunc   ;==>_LOMath_DocConnect

; #FUNCTION# ====================================================================================================================
; Name ..........: _LOMath_DocCreate
; Description ...: Open a new LibreOffice Math Document or Connect to an existing blank, unsaved, writable document.
; Syntax ........: _LOMath_DocCreate([$bForceNew = True[, $bHidden = False]])
; Parameters ....: $bForceNew           - [optional] Default is True. If True, force opening a new Math Document instead of checking for a usable blank.
;                  $bHidden             - [optional] Default is False. If True opens the new document invisible or changes the existing document to invisible.
; Return values .: Success: Object
;                  @Error: 0, @Extended: 1, Return: Object = Successfully connected to an existing Document. Returning Document's Object
;                  @Error: 0, @Extended: 2, Return: Object = Successfully created a new document. Returning Document's Object
;                  Failure: 0 and sets @Error and @Extended to non-zero.
;                  --Input Errors--
;                  @Error: 1, @Extended: 1 = $bForceNew not a Boolean.
;                  @Error: 1, @Extended: 2 = $bHidden not a Boolean.
;                  --Initialization Errors--
;                  @Error: 2, @Extended: 1 = Failure Creating Object com.sun.star.ServiceManager.
;                  @Error: 2, @Extended: 2 = Failure Creating Object com.sun.star.frame.Desktop.
;                  @Error: 2, @Extended: 3 = Failed to enumerate available documents.
;                  @Error: 2, @Extended: 4 = Failure Creating New Document.
;                  --Property Setting Errors--
;                  @Error: 4, @Extended: ? = Some settings were not successfully set. Document Object is still returned. Use BitAND to test @Extended for the following values:
;                  |                               1 = Error setting $bHidden
; Author ........: donnyh13
; Modified ......:
; Remarks .......:
; Related .......: _LOMath_DocOpen, _LOMath_DocClose, _LOMath_DocConnect
; Link ..........:
; Example .......: Yes
; ===============================================================================================================================
Func _LOMath_DocCreate($bForceNew = True, $bHidden = False)
	Local $oCOM_ErrorHandler = ObjEvent("AutoIt.Error", __LOMath_InternalComErrorHandler)
	#forceref $oCOM_ErrorHandler

	Local Const $iURLFrameCreate = 8 ; Frame will be created if not found
	Local $aArgs[1]
	Local $iError = 0
	Local $oServiceManager, $oDesktop, $oDoc, $oEnumDoc
	Local $sServiceName = "com.sun.star.formula.FormulaProperties"

	If Not IsBool($bForceNew) Then Return SetError($__LO_STATUS_INPUT_ERROR, 1, 0)
	If Not IsBool($bHidden) Then Return SetError($__LO_STATUS_INPUT_ERROR, 2, 0)

	$aArgs[0] = __LO_SetPropertyValue("Hidden", $bHidden)
	$oServiceManager = __LO_ServiceManager()
	If Not IsObj($oServiceManager) Then Return SetError($__LO_STATUS_INIT_ERROR, 1, 0)

	$oDesktop = $oServiceManager.createInstance("com.sun.star.frame.Desktop")
	If Not IsObj($oDesktop) Then Return SetError($__LO_STATUS_INIT_ERROR, 2, 0)

	; If not force new, and L.O pages exist then see if there are any blank Math documents to use.
	If Not $bForceNew And $oDesktop.getComponents.hasElements() Then
		$oEnumDoc = $oDesktop.getComponents.createEnumeration()
		If Not IsObj($oEnumDoc) Then Return SetError($__LO_STATUS_INIT_ERROR, 3, 0)

		While $oEnumDoc.hasMoreElements()
			$oDoc = $oEnumDoc.nextElement()
			If $oDoc.supportsService($sServiceName) _
					And Not ($oDoc.hasLocation() And Not $oDoc.isReadOnly()) And Not ($oDoc.isModified() = 0) Then
				$oDoc.CurrentController.Frame.ContainerWindow.Visible = ($bHidden) ? (False) : (True) ; opposite value of $bHidden.
				$iError = ($oDoc.CurrentController.Frame.isHidden() = $bHidden) ? ($iError) : (BitOR($iError, 1))

				Return ($iError > 0) ? (SetError($__LO_STATUS_PROP_SETTING_ERROR, $iError, $oDoc)) : (SetError($__LO_STATUS_SUCCESS, 1, $oDoc))
			EndIf
		WEnd
	EndIf

	If Not IsObj($aArgs[0]) Then $iError = BitOR($iError, 1)
	$oDoc = $oDesktop.loadComponentFromURL("private:factory/smath", "_blank", $iURLFrameCreate, $aArgs)
	If Not IsObj($oDoc) Then Return SetError($__LO_STATUS_INIT_ERROR, 4, 0)

	Return ($iError > 0) ? (SetError($__LO_STATUS_PROP_SETTING_ERROR, $iError, $oDoc)) : (SetError($__LO_STATUS_SUCCESS, 2, $oDoc))
EndFunc   ;==>_LOMath_DocCreate

; #FUNCTION# ====================================================================================================================
; Name ..........: _LOMath_DocEvents
; Description ...: Set or Retrieve Events for a Document.
; Syntax ........: _LOMath_DocEvents(ByRef $oDoc[, $asEvents = Null])
; Parameters ....: $oDoc                - A Document object returned by a previous _LOMath_DocOpen, _LOMath_DocConnect, or _LOMath_DocCreate function.
;                  $asEvents            - [optional] Default is Null. A two columned array of event settings. See remarks.
; Return values .: Success: 1 or Array.
;                  @Error: 0, @Extended: 0, Return: 1 = Success. Settings were successfully set.
;                  @Error: 0, @Extended: ?, Return: Array = Success. All optional parameters were called with Null, returning current events as a two columned Array. @Extended set to number of events.
;                  Failure: 0 and sets @Error and @Extended to non-zero.
;                  --Input Errors--
;                  @Error: 1, @Extended: 1 = $oDoc not an Object.
;                  @Error: 1, @Extended: 2 = $asEvents not an array.
;                  @Error: 1, @Extended: 3 = $asEvents does not contain 2 columns.
;                  @Error: 1, @Extended: 4 = Event type value in $asEvents not a String. Returning problem element's index.
;                  @Error: 1, @Extended: 5 = Event type in $asEvents not supported. Returning problem element's index.
;                  @Error: 1, @Extended: 6 = Macro execution link in $asEvents not a String. Returning problem element's index.
;                  --Processing Errors--
;                  @Error: 3, @Extended: 1 = Failed to retrieve Events Object.
;                  @Error: 3, @Extended: 2 = Failed to retrieve array of event names.
;                  @Error: 3, @Extended: 3 = Failed to retrieve event array.
;                  --Property Setting Errors--
;                  @Error: 4, @Extended: ? = Some settings were not successfully set. Use BitAND to test @Extended for following values:
;                  |                               1 = Error setting $asEvents
; Author ........: donnyh13
; Modified ......:
; Remarks .......: This function temporarily inserts a macro into the document in order to modify Event values.
;                  The expected array must contain two columns, with values in the following order:
;                  - $aArray[0][0] is the event type name as a string.
;                  - $aArray[0][1] is the macro execution string returned by a previous _LOBasic_MacroExecuteLinkCreate function. Pass an empty string to disable an event.
;                  To retrieve the current value(s): Omit all optional parameters, or pass Null for each parameter.
; Related .......: _LO_Events
; Link ..........:
; Example .......: Yes
; ===============================================================================================================================
Func _LOMath_DocEvents(ByRef $oDoc, $asEvents = Null)
	Local $oCOM_ErrorHandler = ObjEvent("AutoIt.Error", __LOMath_InternalComErrorHandler)
	#forceref $oCOM_ErrorHandler

	Local Const $__UBOUND_COLUMNS = 2
	Local $iError = 0
	Local $oEvents
	Local $sCurrEvent
	Local $asEventNames, $asCurrEvents[0][2]
	Local $atEvent, $atProps[2]

	If Not IsObj($oDoc) Then Return SetError($__LO_STATUS_INPUT_ERROR, 1, 0)

	$oEvents = $oDoc.getEvents()
	If Not IsObj($oEvents) Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 1, 0)

	If __LO_VarsAreNull($asEvents) Then
		$asEventNames = $oEvents.getElementNames()
		If Not IsArray($asEventNames) Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 2, 0)

		ReDim $asCurrEvents[UBound($asEventNames)][2]

		For $i = 0 To UBound($asCurrEvents) - 1
			Sleep((IsInt($i / $__LOMCONST_SLEEP_DIV) ? (10) : (0)))

			$asCurrEvents[$i][0] = $asEventNames[$i]

			$atEvent = $oEvents.getByName($asEventNames[$i])
			If Not IsArray($atEvent) Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 3, 0)

			For $j = 0 To UBound($atEvent) - 1
				If ($atEvent[$j].Name() = "Script") Then
					$asCurrEvents[$i][1] = $atEvent[$j].Value()
					ContinueLoop 2
				EndIf
			Next

			$asCurrEvents[$i][1] = "" ; Set macro value to an empty string if no macro was found.
		Next

		Return SetError($__LO_STATUS_SUCCESS, UBound($asCurrEvents), $asCurrEvents)
	EndIf

	If Not IsArray($asEvents) Then Return SetError($__LO_STATUS_INPUT_ERROR, 2, 0)
	If (UBound($asEvents, $__UBOUND_COLUMNS) <> 2) Then Return SetError($__LO_STATUS_INPUT_ERROR, 3, 0)

	$atProps[0] = __LO_SetPropertyValue("EventType", "Script")
	$atProps[1] = __LO_SetPropertyValue("Script", "")

	For $i = 0 To UBound($asEvents) - 1
		Sleep((IsInt($i / $__LOMCONST_SLEEP_DIV) ? (10) : (0)))

		If Not IsString($asEvents[$i][0]) Then Return SetError($__LO_STATUS_INPUT_ERROR, 4, $i)
		If Not $oEvents.hasByName($asEvents[$i][0]) Then Return SetError($__LO_STATUS_INPUT_ERROR, 5, $i)
		If Not IsString($asEvents[$i][1]) Then Return SetError($__LO_STATUS_INPUT_ERROR, 6, $i)

		$atEvent = $oEvents.getByName($asEvents[$i][0])
		If Not IsArray($atEvent) Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 3, 0)

		$sCurrEvent = ""

		For $j = 0 To UBound($atEvent) - 1
			If ($atEvent[$j].Name() = "Script") Then
				$sCurrEvent = $atEvent[$j].Value()
				ExitLoop
			EndIf
		Next

		If ($asEvents[$i][1] = "") And (UBound($atEvent) = 0) Then ; No macro is to be assigned, and none are currently assigned. Skip.
			ContinueLoop

		Else ; Have to remove a macro, replace it, or a macro is to be assigned.
			If ($asEvents[$i][1] = $sCurrEvent) Then ; Macro to assign and the current macro are the same, skip it.
				ContinueLoop

			Else
				$atProps[1].Value = $asEvents[$i][1]
				If ($asEvents[$i][1] = "") Then
					$atProps[0].Value = ""

				Else
					$atProps[0].Value = "Script"
				EndIf
			EndIf
			; This should work, but throws a COM illegal argument error. It seems properties contained in an array don't work with ReplaceByName/ReplaceByIndex.
;~ 				$oEvents.replaceByName($asEvents[$i][0], $atProps)

			__LO_EventReplaceScript($oEvents, $asEvents[$i][0], $atProps, $oDoc)

			$atEvent = $oEvents.getByName($asEvents[$i][0])
			If Not IsArray($atEvent) Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 3, 0)

			$sCurrEvent = ""

			For $j = 0 To UBound($atEvent) - 1
				If ($atEvent[$j].Name() = "Script") Then
					$sCurrEvent = $atEvent[$j].Value()
					ExitLoop
				EndIf
			Next
			$iError = ($asEvents[$i][1] = $sCurrEvent) ? ($iError) : (BitOR($iError, 1))
		EndIf
	Next

	Return ($iError > 0) ? (SetError($__LO_STATUS_PROP_SETTING_ERROR, $iError, 0)) : (SetError($__LO_STATUS_SUCCESS, 0, 1))
EndFunc   ;==>_LOMath_DocEvents

; #FUNCTION# ====================================================================================================================
; Name ..........: _LOMath_DocExecuteDispatch
; Description ...: Executes a command for a document.
; Syntax ........: _LOMath_DocExecuteDispatch(ByRef $oDoc, $sDispatch)
; Parameters ....: $oDoc                - A Document object returned by a previous _LOMath_DocOpen, _LOMath_DocConnect, or _LOMath_DocCreate function.
;                  $sDispatch           - The Dispatch command to execute. See List of commands below.
; Return values .: Success: 1
;                  @Error: 0, @Extended: 0, Return: 1 = Success. Successfully executed dispatch command.
;                  Failure: 0 and sets @Error and @Extended to non-zero.
;                  --Input Errors--
;                  @Error: 1, @Extended: 1 = $oDoc not an Object.
;                  @Error: 1, @Extended: 2 = $sDispatch not a String.
;                  --Initialization Errors--
;                  @Error: 2, @Extended: 1 = Error creating "com.sun.star.ServiceManager" Object.
;                  @Error: 2, @Extended: 2 = Error creating "com.sun.star.frame.DispatchHelper" Object.
; Author ........: donnyh13
; Modified ......:
; Remarks .......: A Dispatch is essentially a simulation of the user performing an action, such as pressing Ctrl+A to select all, etc.
;                  Dispatch Commands:
;                  - uno:CommandWindow -- Toggle the command window.
;                  - uno:ElementsDockingWindow -- Toggle the Elements window.
;                  - uno:Draw -- Update the Formula.
;                  - uno:RedrawAutomatic -- Toggle automatic update.
;                  - uno:FormelCursor -- Toggle the formula cursor.
;                  - uno:FullScreen -- Toggles full screen mode.
;                  - uno:Delete -- Simulates pressing the Delete key.
;                  - uno:Paste -- Pastes the data out of the clipboard. Simulating Ctrl+V.
;                  - uno:Copy -- Simulates Ctrl+C, copies selected data to the clipboard. Text must be selected with the Cursor.
;                  - uno:Cut -- Simulates Ctrl+X, cuts selected data, placing it into the clipboard. Text must be selected with the Cursor.
;                  - uno:ImportMathMLClipboard -- Import MathML from Clipboard.
;                  - uno:NextError -- Go to the next error.
;                  - uno:PrevError -- Go to the previous error.
;                  - uno:NextMark -- Go to the next marker.
;                  - uno:PrevMark -- Go to the previous marker.
;                  - uno:Textmode -- Toggle TextMode.
;                  - uno:ZoomIn -- Zoom in.
;                  - uno:ZoomOptimal -- Zoom to optimal level.
;                  - uno:ZoomOut -- Zoom out.
; Related .......:
; Link ..........:
; Example .......: Yes
; ===============================================================================================================================
Func _LOMath_DocExecuteDispatch(ByRef $oDoc, $sDispatch)
	Local $oCOM_ErrorHandler = ObjEvent("AutoIt.Error", __LOMath_InternalComErrorHandler)
	#forceref $oCOM_ErrorHandler

	Local $aArray[0]
	Local $oServiceManager, $oDispatcher

	If Not IsObj($oDoc) Then Return SetError($__LO_STATUS_INPUT_ERROR, 1, 0)
	If Not IsString($sDispatch) Then Return SetError($__LO_STATUS_INPUT_ERROR, 2, 0)

	$oServiceManager = __LO_ServiceManager()
	If Not IsObj($oServiceManager) Then Return SetError($__LO_STATUS_INIT_ERROR, 1, 0)

	$oDispatcher = $oServiceManager.createInstance("com.sun.star.frame.DispatchHelper")
	If Not IsObj($oDispatcher) Then Return SetError($__LO_STATUS_INIT_ERROR, 2, 0)

	$sDispatch = StringRegExpReplace($sDispatch, "^\s*\.", "") ; Remove any leading dots to prevent errors.

	$oDispatcher.executeDispatch($oDoc.CurrentController(), "." & $sDispatch, "", 0, $aArray)

	Return SetError($__LO_STATUS_SUCCESS, 0, 1)
EndFunc   ;==>_LOMath_DocExecuteDispatch

; #FUNCTION# ====================================================================================================================
; Name ..........: _LOMath_DocExport
; Description ...: Export a Document with the specified file name to the path specified, with any parameters used.
; Syntax ........: _LOMath_DocExport(ByRef $oDoc, $sFilePath[, $bSamePath = False[, $sFilterName = ""[, $bOverwrite = Null[, $sPassword = Null]]]])
; Parameters ....: $oDoc                - A Document object returned by a previous _LOMath_DocOpen, _LOMath_DocConnect, or _LOMath_DocCreate function.
;                  $sFilePath           - Full path to save the document to, including Filename and extension. See Remarks.
;                  $bSamePath           - [optional] Default is False. If True, uses the path of the current document to export to. See Remarks
;                  $sFilterName         - [optional] Default is "". Filter name. If called with "" (blank string), Filter is chosen automatically based on the file extension. If no extension is present, or if not matched to the list of extensions in this UDF, the .odf extension is used instead, with the filter name of "math8".
;                  $bOverwrite          - [optional] Default is Null. If True, file will be overwritten.
;                  $sPassword           - [optional] Default is Null. Password String to set for the document. (Not all file formats can have a Password set). "" (blank string) or Null = No Password.
; Return values .: Success: String
;                  @Error: 0, @Extended: 0, Return: String = Success. Returning save path for exported document.
;                  Failure: 0 and sets @Error and @Extended to non-zero.
;                  --Input Errors--
;                  @Error: 1, @Extended: 1 = $oDoc not an Object.
;                  @Error: 1, @Extended: 2 = $sFilePath not a String.
;                  @Error: 1, @Extended: 3 = $bSamePath not a Boolean.
;                  @Error: 1, @Extended: 4 = $sFilterName not a String.
;                  @Error: 1, @Extended: 5 = $bOverwrite not a Boolean.
;                  @Error: 1, @Extended: 6 = $sPassword not a String.
;                  --Initialization Errors--
;                  @Error: 2, @Extended: 1 = Error creating FilterName Property
;                  @Error: 2, @Extended: 2 = Error creating Overwrite Property
;                  @Error: 2, @Extended: 3 = Error creating Password Property
;                  --Processing Errors--
;                  @Error: 3, @Extended: 1 = Error Converting Path to/from L.O. URL
;                  @Error: 3, @Extended: 2 = Document has no save path, and $bSamePath is called with True.
;                  @Error: 3, @Extended: 3 = Error retrieving FilterName.
; Author ........: donnyh13
; Modified ......:
; Remarks .......: Does not alter the original save path (if there was one), saves a copy of the document to the new path, in the new file format if one is chosen.
;                  If $bSamePath is called with True, the same save path as the current document is used. You must still fill in "$sFilePath" with the desired File Name and new extension, but you do not need to enter the file path.
; Related .......: _LOMath_DocSave, _LOMath_DocSaveAs
; Link ..........:
; Example .......: Yes
; ===============================================================================================================================
Func _LOMath_DocExport(ByRef $oDoc, $sFilePath, $bSamePath = False, $sFilterName = "", $bOverwrite = Null, $sPassword = Null)
	Local $oCOM_ErrorHandler = ObjEvent("AutoIt.Error", __LOMath_InternalComErrorHandler)
	#forceref $oCOM_ErrorHandler

	Local $aProperties[3]
	Local $sOriginalPath, $sSavePath

	If Not IsObj($oDoc) Then Return SetError($__LO_STATUS_INPUT_ERROR, 1, 0)
	If Not IsString($sFilePath) Then Return SetError($__LO_STATUS_INPUT_ERROR, 2, 0)
	If Not IsBool($bSamePath) Then Return SetError($__LO_STATUS_INPUT_ERROR, 3, 0)
	If Not IsString($sFilterName) Then Return SetError($__LO_STATUS_INPUT_ERROR, 4, 0)

	If $bSamePath Then
		If $oDoc.hasLocation() Then
			$sOriginalPath = $oDoc.getURL()
			$sOriginalPath = StringLeft($sOriginalPath, StringInStr($sOriginalPath, "/", 0, -1)) ; Cut the original name off.
			If StringInStr($sFilePath, "\") Then $sFilePath = _LO_PathConvert($sFilePath, $LO_PATHCONV_OFFICE_RETURN) ; Convert to L.O. URL
			If @error Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 1, 0)

			$sFilePath = $sOriginalPath & $sFilePath ; combine the path with the new name.

		Else

			Return SetError($__LO_STATUS_PROCESSING_ERROR, 2, 0)
		EndIf
	EndIf

	If Not $bSamePath Then $sFilePath = _LO_PathConvert($sFilePath, $LO_PATHCONV_OFFICE_RETURN)
	If @error Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 1, 0)

	If ($sFilterName = "") Or ($sFilterName = " ") Then $sFilterName = __LOMath_FilterNameGet($sFilePath, True)
	If @error Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 3, 0)

	$aProperties[0] = __LO_SetPropertyValue("FilterName", $sFilterName)
	If @error Then Return SetError($__LO_STATUS_INIT_ERROR, 1, 0)

	If ($bOverwrite <> Null) Then
		If Not IsBool($bOverwrite) Then Return SetError($__LO_STATUS_INPUT_ERROR, 5, 0)

		ReDim $aProperties[UBound($aProperties) + 1]
		$aProperties[UBound($aProperties) - 1] = __LO_SetPropertyValue("Overwrite", $bOverwrite)
		If @error Then Return SetError($__LO_STATUS_INIT_ERROR, 2, 0)
	EndIf

	If ($sPassword <> Null) Then
		If Not IsString($sPassword) Then Return SetError($__LO_STATUS_INPUT_ERROR, 6, 0)

		ReDim $aProperties[UBound($aProperties) + 1]
		$aProperties[UBound($aProperties) - 1] = __LO_SetPropertyValue("Password", $sPassword)
		If @error Then Return SetError($__LO_STATUS_INIT_ERROR, 3, 0)
	EndIf

	$oDoc.storeToURL($sFilePath, $aProperties)

	$sSavePath = _LO_PathConvert($sFilePath, $LO_PATHCONV_PCPATH_RETURN)
	If @error Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 1, 0)

	Return SetError($__LO_STATUS_SUCCESS, 0, $sSavePath)
EndFunc   ;==>_LOMath_DocExport

; #FUNCTION# ====================================================================================================================
; Name ..........: _LOMath_DocGetName
; Description ...: Retrieve the document's name.
; Syntax ........: _LOMath_DocGetName(ByRef $oDoc[, $bReturnFull = False])
; Parameters ....: $oDoc                - A Document object returned by a previous _LOMath_DocOpen, _LOMath_DocConnect, or _LOMath_DocCreate function.
;                  $bReturnFull         - [optional] Default is False. If True, the full window title is returned, such as is used by AutoIt window related functions.
; Return values .: Success: String
;                  @Error: 0, @Extended: 0, Return: String = Success. Returning the document's Name as a String.
;                  Failure: 0 and sets @Error and @Extended to non-zero.
;                  --Input Errors--
;                  @Error: 1, @Extended: 1 = $oDoc not an Object.
;                  @Error: 1, @Extended: 2 = $bReturnFull not a Boolean.
;                  --Processing Errors--
;                  @Error: 3, @Extended: 1 = Failed to retrieve Document's name. See remarks.
; Author ........: donnyh13
; Modified ......:
; Remarks .......: If $bReturnFull is True, the return value will be like: "<Math Doc name>.<extension> — LibreOffice Math" e.g. "Testing.odf — LibreOffice Math".
;                  Else the return value will be like: "<Math Doc name>.<extension>", e.g. "Testing.odf"
; Related .......:
; Link ..........:
; Example .......: Yes
; ===============================================================================================================================
Func _LOMath_DocGetName(ByRef $oDoc, $bReturnFull = False)
	Local $oCOM_ErrorHandler = ObjEvent("AutoIt.Error", __LOMath_InternalComErrorHandler)
	#forceref $oCOM_ErrorHandler

	Local $sName

	If Not IsObj($oDoc) Then Return SetError($__LO_STATUS_INPUT_ERROR, 1, 0)
	If Not IsBool($bReturnFull) Then Return SetError($__LO_STATUS_INPUT_ERROR, 2, 0)

	If $bReturnFull Then
		$sName = $oDoc.CurrentController.Frame.Title()
		If Not IsString($sName) Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 1, 0)

	Else
		$sName = $oDoc.Title()
		If Not IsString($sName) Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 1, 0)
	EndIf

	Return SetError($__LO_STATUS_SUCCESS, 0, $sName)
EndFunc   ;==>_LOMath_DocGetName

; #FUNCTION# ====================================================================================================================
; Name ..........: _LOMath_DocGetPath
; Description ...: Returns a Document's current save path.
; Syntax ........: _LOMath_DocGetPath(ByRef $oDoc[, $bReturnLibreURL = False])
; Parameters ....: $oDoc                - A Document object returned by a previous _LOMath_DocOpen, _LOMath_DocConnect, or _LOMath_DocCreate function.
;                  $bReturnLibreURL     - [optional] Default is False. If True, returns a path in LibreOffice URL format, else False returns a regular Windows path.
; Return values .: Success: String
;                  @Error: 0, @Extended: 0, Return: String = Success. Returning the document's save path as a String.
;                  Failure: 0 and sets @Error and @Extended to non-zero.
;                  --Input Errors--
;                  @Error: 1, @Extended: 1 = $oDoc not an Object.
;                  @Error: 1, @Extended: 2 = $bReturnLibreURL not a Boolean.
;                  @Error: 1, @Extended: 3 = Document has no save path.
;                  --Processing Errors--
;                  @Error: 3, @Extended: 1 = Error converting LibreOffice URL to Computer path format.
; Author ........: donnyh13
; Modified ......:
; Remarks .......:
; Related .......: _LO_PathConvert, _LOMath_DocHasPath
; Link ..........:
; Example .......: Yes
; ===============================================================================================================================
Func _LOMath_DocGetPath(ByRef $oDoc, $bReturnLibreURL = False)
	Local $oCOM_ErrorHandler = ObjEvent("AutoIt.Error", __LOMath_InternalComErrorHandler)
	#forceref $oCOM_ErrorHandler

	Local $sPath

	If Not IsObj($oDoc) Then Return SetError($__LO_STATUS_INPUT_ERROR, 1, 0)
	If Not IsBool($bReturnLibreURL) Then Return SetError($__LO_STATUS_INPUT_ERROR, 2, 0)
	If Not $oDoc.hasLocation() Then Return SetError($__LO_STATUS_INPUT_ERROR, 3, 0)

	$sPath = $oDoc.URL()

	If Not $bReturnLibreURL Then
		$sPath = _LO_PathConvert($sPath, $LO_PATHCONV_PCPATH_RETURN)
		If (@error > 0) Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 1, 0)
	EndIf

	Return SetError($__LO_STATUS_SUCCESS, 0, $sPath)
EndFunc   ;==>_LOMath_DocGetPath

; #FUNCTION# ====================================================================================================================
; Name ..........: _LOMath_DocHasPath
; Description ...: Returns whether a document has been saved to a location already or not.
; Syntax ........: _LOMath_DocHasPath(ByRef $oDoc)
; Parameters ....: $oDoc                - A Document object returned by a previous _LOMath_DocOpen, _LOMath_DocConnect, or _LOMath_DocCreate function.
; Return values .: Success: Boolean
;                  @Error: 0, @Extended: 0, Return: Boolean = Success. Returning True if the document has a save location. Else False.
;                  Failure: 0 and sets @Error and @Extended to non-zero.
;                  --Input Errors--
;                  @Error: 1, @Extended: 1 = $oDoc not an Object.
;                  --Processing Errors--
;                  @Error: 3, @Extended: 1 = Failed to query Document whether it has a path.
; Author ........: donnyh13
; Modified ......:
; Remarks .......:
; Related .......: _LOMath_DocClose, _LOMath_DocGetPath, _LOMath_DocSaveAs
; Link ..........:
; Example .......: Yes
; ===============================================================================================================================
Func _LOMath_DocHasPath(ByRef $oDoc)
	Local $oCOM_ErrorHandler = ObjEvent("AutoIt.Error", __LOMath_InternalComErrorHandler)
	#forceref $oCOM_ErrorHandler

	Local $bHasPath

	If Not IsObj($oDoc) Then Return SetError($__LO_STATUS_INPUT_ERROR, 1, 0)

	$bHasPath = $oDoc.hasLocation()
	If Not IsBool($bHasPath) Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 1, 0)

	Return SetError($__LO_STATUS_SUCCESS, 0, $bHasPath)
EndFunc   ;==>_LOMath_DocHasPath

; #FUNCTION# ====================================================================================================================
; Name ..........: _LOMath_DocIsActive
; Description ...: Tests if called document is the active document of other LibreOffice windows.
; Syntax ........: _LOMath_DocIsActive(ByRef $oDoc)
; Parameters ....: $oDoc                - A Document object returned by a previous _LOMath_DocOpen, _LOMath_DocConnect, or _LOMath_DocCreate function.
; Return values .: Success: Boolean
;                  @Error: 0, @Extended: 0, Return: Boolean = Success. Returning True if document is the currently active LibreOffice window. See remarks.
;                  Failure: 0 and sets @Error and @Extended to non-zero.
;                  --Input Errors--
;                  @Error: 1, @Extended: 1 = $oDoc not an Object.
;                  --Processing Errors--
;                  @Error: 3, @Extended: 1 = Failed to query Document whether it is active.
; Author ........: donnyh13
; Modified ......:
; Remarks .......: This does NOT test if the document is the current active window in Windows, it only tests if the document is the current active document among other LibreOffice documents.
; Related .......: _LOMath_DocToFront
; Link ..........:
; Example .......: Yes
; ===============================================================================================================================
Func _LOMath_DocIsActive(ByRef $oDoc)
	Local $oCOM_ErrorHandler = ObjEvent("AutoIt.Error", __LOMath_InternalComErrorHandler)
	#forceref $oCOM_ErrorHandler

	Local $bIsActive

	If Not IsObj($oDoc) Then Return SetError($__LO_STATUS_INPUT_ERROR, 1, 0)

	$bIsActive = $oDoc.CurrentController.Frame.isActive()
	If Not IsBool($bIsActive) Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 1, 0)

	Return SetError($__LO_STATUS_SUCCESS, 0, $bIsActive)
EndFunc   ;==>_LOMath_DocIsActive

; #FUNCTION# ====================================================================================================================
; Name ..........: _LOMath_DocIsModified
; Description ...: Set or Retrieve the document's modified status.
; Syntax ........: _LOMath_DocIsModified(ByRef $oDoc[, $bModified = Null])
; Parameters ....: $oDoc                - A Document object returned by a previous _LOMath_DocOpen, _LOMath_DocConnect, or _LOMath_DocCreate function.
;                  $bModified           - [optional] Default is Null. If True, sets the Document's modified status to True.
; Return values .: Success: Boolean
;                  @Error: 0, @Extended: 0, Return: 1 = Success. Document modified status was successfully set.
;                  @Error: 0, @Extended: 1, Return: Boolean = Success. Returning True if the document has been modified since last being saved, else False.
;                  Failure: 0 and sets @Error and @Extended to non-zero.
;                  --Input Errors--
;                  @Error: 1, @Extended: 1 = $oDoc not an Object.
;                  @Error: 1, @Extended: 2 = $bModified not a Boolean.
;                  --Processing Errors--
;                  @Error: 3, @Extended: 1 = Failed to query Document whether it has been modified.
;                  --Property Setting Errors--
;                  @Error: 4, @Extended: ? = Some settings were not successfully set. Use BitAND to test @Extended for the following values:
;                  |                               1 = Error setting $bModified
; Author ........: donnyh13
; Modified ......:
; Remarks .......:
; Related .......: _LOMath_DocIsReadOnly, _LOMath_DocSave
; Link ..........:
; Example .......: Yes
; ===============================================================================================================================
Func _LOMath_DocIsModified(ByRef $oDoc, $bModified = Null)
	Local $oCOM_ErrorHandler = ObjEvent("AutoIt.Error", __LOMath_InternalComErrorHandler)
	#forceref $oCOM_ErrorHandler

	Local $bIsMod
	Local $iError = 0

	If Not IsObj($oDoc) Then Return SetError($__LO_STATUS_INPUT_ERROR, 1, 0)

	If __LO_VarsAreNull($bModified) Then
		$bIsMod = $oDoc.isModified()
		If Not IsBool($bIsMod) Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 1, 0)

		Return SetError($__LO_STATUS_SUCCESS, 1, $bIsMod)
	EndIf

	If Not IsBool($bModified) Then Return SetError($__LO_STATUS_INPUT_ERROR, 2, 0)

	$oDoc.Modified = $bModified
	$iError = ($oDoc.isModified() = $bModified) ? ($iError) : (BitOR($iError, 1))

	Return ($iError > 0) ? (SetError($__LO_STATUS_PROP_SETTING_ERROR, $iError, 0)) : (SetError($__LO_STATUS_SUCCESS, 0, 1))
EndFunc   ;==>_LOMath_DocIsModified

; #FUNCTION# ====================================================================================================================
; Name ..........: _LOMath_DocIsReadOnly
; Description ...: Tests whether a document is opened in Read Only mode.
; Syntax ........: _LOMath_DocIsReadOnly(ByRef $oDoc)
; Parameters ....: $oDoc                - A Document object returned by a previous _LOMath_DocOpen, _LOMath_DocConnect, or _LOMath_DocCreate function.
; Return values .: Success: Boolean
;                  @Error: 0, @Extended: 0, Return: Boolean = Success. Returning True is document is currently Read Only, else False.
;                  Failure: 0 and sets @Error and @Extended to non-zero.
;                  --Input Errors--
;                  @Error: 1, @Extended: 1 = $oDoc not an Object.
;                  --Processing Errors--
;                  @Error: 3, @Extended: 1 = Failed to query whether Document is Read-Only.
; Author ........: donnyh13
; Modified ......:
; Remarks .......: Only documents that have been saved to a location, will ever be "ReadOnly".
; Related .......: _LOMath_DocIsModified, _LOMath_DocClose, _LOMath_DocOpen
; Link ..........:
; Example .......: Yes
; ===============================================================================================================================
Func _LOMath_DocIsReadOnly(ByRef $oDoc)
	Local $oCOM_ErrorHandler = ObjEvent("AutoIt.Error", __LOMath_InternalComErrorHandler)
	#forceref $oCOM_ErrorHandler

	Local $bIsReadOnly

	If Not IsObj($oDoc) Then Return SetError($__LO_STATUS_INPUT_ERROR, 1, 0)

	$bIsReadOnly = $oDoc.isReadOnly()
	If Not IsBool($bIsReadOnly) Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 1, 0)

	Return SetError($__LO_STATUS_SUCCESS, 0, $bIsReadOnly)
EndFunc   ;==>_LOMath_DocIsReadOnly

; #FUNCTION# ====================================================================================================================
; Name ..........: _LOMath_DocMaximize
; Description ...: Maximize or restore a document.
; Syntax ........: _LOMath_DocMaximize(ByRef $oDoc[, $bMaximize = Null])
; Parameters ....: $oDoc                - A Document object returned by a previous _LOMath_DocOpen, _LOMath_DocConnect, or _LOMath_DocCreate function.
;                  $bMaximize           - [optional] Default is Null. If True, document window is maximized, else if False, document is restored to its previous size and location.
; Return values .: Success: 1 or Boolean.
;                  @Error: 0, @Extended: 0, Return: 1 = Success. Document was successfully maximized.
;                  @Error: 0, @Extended: 1, Return: Boolean = Success. $bMaximize called with Null, returning boolean indicating if Document is currently maximized (True) or not (False).
;                  Failure: 0 and sets @Error and @Extended to non-zero.
;                  --Input Errors--
;                  @Error: 1, @Extended: 1 = $oDoc not an Object.
;                  @Error: 1, @Extended: 2 = $bMaximize not a Boolean.
;                  --Processing Errors--
;                  @Error: 3, @Extended: 1 = Failed to query whether Document is Maximized.
;                  --Property Setting Errors--
;                  @Error: 4, @Extended: ? = Some settings were not successfully set. Use BitAND to test @Extended for the following values:
;                  |                               1 = Error setting $bMaximize
; Author ........: donnyh13
; Modified ......:
; Remarks .......: To retrieve the current value(s): Omit all optional parameters, or pass Null for each parameter.
; Related .......: _LOMath_DocMinimize, _LOMath_DocPosAndSize
; Link ..........:
; Example .......: Yes
; ===============================================================================================================================
Func _LOMath_DocMaximize(ByRef $oDoc, $bMaximize = Null)
	Local $oCOM_ErrorHandler = ObjEvent("AutoIt.Error", __LOMath_InternalComErrorHandler)
	#forceref $oCOM_ErrorHandler

	Local $bIsMax
	Local $iError = 0

	If Not IsObj($oDoc) Then Return SetError($__LO_STATUS_INPUT_ERROR, 1, 0)

	If __LO_VarsAreNull($bMaximize) Then
		$bIsMax = $oDoc.CurrentController.Frame.ContainerWindow.IsMaximized()
		If Not IsBool($bIsMax) Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 1, 0)

		Return SetError($__LO_STATUS_SUCCESS, 1, $bIsMax)
	EndIf

	If Not IsBool($bMaximize) Then Return SetError($__LO_STATUS_INPUT_ERROR, 2, 0)

	$oDoc.CurrentController.Frame.ContainerWindow.IsMaximized = $bMaximize
	$iError = ($oDoc.CurrentController.Frame.ContainerWindow.IsMaximized() = $bMaximize) ? ($iError) : (BitOR($iError, 1))

	Return ($iError > 0) ? (SetError($__LO_STATUS_PROP_SETTING_ERROR, $iError, 0)) : (SetError($__LO_STATUS_SUCCESS, 0, 1))
EndFunc   ;==>_LOMath_DocMaximize

; #FUNCTION# ====================================================================================================================
; Name ..........: _LOMath_DocMinimize
; Description ...: Minimize or restore a document.
; Syntax ........: _LOMath_DocMinimize(ByRef $oDoc[, $bMinimize = Null])
; Parameters ....: $oDoc                - A Document object returned by a previous _LOMath_DocOpen, _LOMath_DocConnect, or _LOMath_DocCreate function.
;                  $bMinimize           - [optional] Default is Null. If True, document window is minimized, else if False, document is restored to its previous size and location.
; Return values .: Success: 1 or Boolean
;                  @Error: 0, @Extended: 0, Return: 1 = Success. Document was successfully minimized.
;                  @Error: 0, @Extended: 1, Return: Boolean = Success. $bMinimize called with Null, returning boolean indicating if Document is currently minimized (True) or not (False).
;                  Failure: 0 and sets @Error and @Extended to non-zero.
;                  --Input Errors--
;                  @Error: 1, @Extended: 1 = $oDoc not an Object.
;                  @Error: 1, @Extended: 2 = $bMinimize not a Boolean.
;                  --Processing Errors--
;                  @Error: 3, @Extended: 1 = Failed to query whether Document is Minimized.
;                  --Property Setting Errors--
;                  @Error: 4, @Extended: ? = Some settings were not successfully set. Use BitAND to test @Extended for the following values:
;                  |                               1 = Error setting $bMinimize
; Author ........: donnyh13
; Modified ......:
; Remarks .......: To retrieve the current value(s): Omit all optional parameters, or pass Null for each parameter.
; Related .......: _LOMath_DocMaximize, _LOMath_DocToFront, _LOMath_DocPosAndSize
; Link ..........:
; Example .......: Yes
; ===============================================================================================================================
Func _LOMath_DocMinimize(ByRef $oDoc, $bMinimize = Null)
	Local $oCOM_ErrorHandler = ObjEvent("AutoIt.Error", __LOMath_InternalComErrorHandler)
	#forceref $oCOM_ErrorHandler

	Local $bIsMin
	Local $iError = 0

	If Not IsObj($oDoc) Then Return SetError($__LO_STATUS_INPUT_ERROR, 1, 0)

	If __LO_VarsAreNull($bMinimize) Then
		$bIsMin = $oDoc.CurrentController.Frame.ContainerWindow.IsMinimized()
		If Not IsBool($bIsMin) Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 1, 0)

		Return SetError($__LO_STATUS_SUCCESS, 1, $bIsMin)
	EndIf

	If Not IsBool($bMinimize) Then Return SetError($__LO_STATUS_INPUT_ERROR, 2, 0)

	$oDoc.CurrentController.Frame.ContainerWindow.IsMinimized = $bMinimize
	$iError = ($oDoc.CurrentController.Frame.ContainerWindow.IsMinimized() = $bMinimize) ? ($iError) : (BitOR($iError, 1))

	Return ($iError > 0) ? (SetError($__LO_STATUS_PROP_SETTING_ERROR, $iError, 0)) : (SetError($__LO_STATUS_SUCCESS, 0, 1))
EndFunc   ;==>_LOMath_DocMinimize

; #FUNCTION# ====================================================================================================================
; Name ..........: _LOMath_DocOpen
; Description ...: Open an existing Math Document, returning its object identifier.
; Syntax ........: _LOMath_DocOpen($sFilePath[, $bConnectIfOpen = True[, $bHidden = Null[, $bReadOnly = Null[, $sPassword = Null[, $bLoadAsTemplate = Null[, $sFilterName = Null]]]]]])
; Parameters ....: $sFilePath           - Full path and filename of the file to be opened.
;                  $bConnectIfOpen      - [optional] Default is True. If True, connect to the requested document if it is already open. See remarks.
;                  $bHidden             - [optional] Default is Null. If True, opens the document invisibly.
;                  $bReadOnly           - [optional] Default is Null. If True, opens the document as read-only.
;                  $sPassword           - [optional] Default is Null. The password that was used to read-protect the document, if any.
;                  $bLoadAsTemplate     - [optional] Default is Null. If True, opens the document as a Template, i.e. an untitled copy of the specified document is made instead of modifying the original document.
;                  $sFilterName         - [optional] Default is Null. Name of a LibreOffice filter to use to load the specified document. LibreOffice automatically selects which to use by default.
; Return values .: Success: Object.
;                  @Error: 0, @Extended: 1, Return: Object = Successfully connected to requested Document without requested parameters. Returning Document's Object.
;                  @Error: 0, @Extended: 2, Return: Object = Successfully opened requested Document with requested parameters. Returning Document's Object.
;                  Failure: 0 and sets @Error and @Extended to non-zero.
;                  --Input Errors--
;                  @Error: 1, @Extended: 1 = $sFilePath not string, or file not found.
;                  @Error: 1, @Extended: 2 = Error converting file path to URL path.
;                  @Error: 1, @Extended: 3 = $bConnectIfOpen not a Boolean.
;                  @Error: 1, @Extended: 4 = $bHidden not a Boolean.
;                  @Error: 1, @Extended: 5 = $bReadOnly not a Boolean.
;                  @Error: 1, @Extended: 6 = $sPassword not a string.
;                  @Error: 1, @Extended: 7 = $bLoadAsTemplate not a Boolean.
;                  @Error: 1, @Extended: 8 = $sFilterName not a string.
;                  --Initialization Errors--
;                  @Error: 2, @Extended: 1 = Failed to create ServiceManager Object
;                  @Error: 2, @Extended: 2 = Failed to create Desktop Object
;                  @Error: 2, @Extended: 3 = Failed opening or connecting to document.
;                  --Property Setting Errors--
;                  @Error: 4, @Extended: ? = Some settings were not successfully set. Use BitAND to test @Extended for the following values:
;                  |                               1 = Error setting $bHidden
;                  |                               2 = Error setting $bReadOnly
;                  |                               4 = Error setting $sPassword
;                  |                               8 = Error setting $bLoadAsTemplate
;                  |                               16 = Error setting $sFilterName
; Author ........: donnyh13
; Modified ......:
; Remarks .......: Any parameters (Hidden, template etc.,) will not be applied when connecting to a document.
; Related .......: _LOMath_DocCreate, _LOMath_DocClose, _LOMath_DocConnect
; Link ..........:
; Example .......: Yes
; ===============================================================================================================================
Func _LOMath_DocOpen($sFilePath, $bConnectIfOpen = True, $bHidden = Null, $bReadOnly = Null, $sPassword = Null, $bLoadAsTemplate = Null, $sFilterName = Null)
	Local $oCOM_ErrorHandler = ObjEvent("AutoIt.Error", __LOMath_InternalComErrorHandler)
	#forceref $oCOM_ErrorHandler

	Local Const $iURLFrameCreate = 8 ; Frame will be created if not found
	Local $iError = 0
	Local $oDoc, $oServiceManager, $oDesktop
	Local $aoProperties[0]
	Local $vProperty
	Local $sFileURL

	If Not IsString($sFilePath) Or Not FileExists($sFilePath) Then Return SetError($__LO_STATUS_INPUT_ERROR, 1, 0)

	$sFileURL = _LO_PathConvert($sFilePath, $LO_PATHCONV_OFFICE_RETURN)
	If @error Then Return SetError($__LO_STATUS_INPUT_ERROR, 2, 0)
	If Not IsBool($bConnectIfOpen) Then Return SetError($__LO_STATUS_INPUT_ERROR, 3, 0)

	$oServiceManager = __LO_ServiceManager()
	If Not IsObj($oServiceManager) Then Return SetError($__LO_STATUS_INIT_ERROR, 1, 0)

	$oDesktop = $oServiceManager.createInstance("com.sun.star.frame.Desktop")
	If Not IsObj($oDesktop) Then Return SetError($__LO_STATUS_INIT_ERROR, 2, 0)

	If Not __LO_VarsAreNull($bHidden, $bReadOnly, $sPassword, $bLoadAsTemplate, $sFilterName) Then
		If ($bHidden <> Null) Then
			If Not IsBool($bHidden) Then Return SetError($__LO_STATUS_INPUT_ERROR, 4, 0)

			$vProperty = __LO_SetPropertyValue("Hidden", $bHidden)
			If @error Then $iError = BitOR($iError, 1)
			If Not BitAND($iError, 1) Then __LO_AddTo1DArray($aoProperties, $vProperty)
		EndIf

		If ($bReadOnly <> Null) Then
			If Not IsBool($bReadOnly) Then Return SetError($__LO_STATUS_INPUT_ERROR, 5, 0)

			$vProperty = __LO_SetPropertyValue("ReadOnly", $bReadOnly)
			If @error Then $iError = BitOR($iError, 2)
			If Not BitAND($iError, 2) Then __LO_AddTo1DArray($aoProperties, $vProperty)
		EndIf

		If ($sPassword <> Null) Then
			If Not IsString($sPassword) Then Return SetError($__LO_STATUS_INPUT_ERROR, 6, 0)

			$vProperty = __LO_SetPropertyValue("Password", $sPassword)
			If @error Then $iError = BitOR($iError, 4)
			If Not BitAND($iError, 4) Then __LO_AddTo1DArray($aoProperties, $vProperty)
		EndIf

		If ($bLoadAsTemplate <> Null) Then
			If Not IsBool($bLoadAsTemplate) Then Return SetError($__LO_STATUS_INPUT_ERROR, 7, 0)

			$vProperty = __LO_SetPropertyValue("AsTemplate", $bLoadAsTemplate)
			If @error Then $iError = BitOR($iError, 8)
			If Not BitAND($iError, 8) Then __LO_AddTo1DArray($aoProperties, $vProperty)
		EndIf

		If ($sFilterName <> Null) Then
			If Not IsString($sFilterName) Then Return SetError($__LO_STATUS_INPUT_ERROR, 8, 0)

			$vProperty = __LO_SetPropertyValue("FilterName", $sFilterName)
			If @error Then $iError = BitOR($iError, 16)
			If Not BitAND($iError, 16) Then __LO_AddTo1DArray($aoProperties, $vProperty)
		EndIf
	EndIf

	If $bConnectIfOpen Then $oDoc = _LOMath_DocConnect($LO_DOC_CONNECT_MODE_SEARCH_PATH, $sFilePath, True)
	If IsObj($oDoc) Then Return ($iError > 0) ? (SetError($__LO_STATUS_PROP_SETTING_ERROR, $iError, $oDoc)) : (SetError($__LO_STATUS_SUCCESS, 1, $oDoc))

	$oDoc = $oDesktop.loadComponentFromURL($sFileURL, "_default", $iURLFrameCreate, $aoProperties)
	If Not IsObj($oDoc) Then Return SetError($__LO_STATUS_INIT_ERROR, 3, 0)

	Return ($iError > 0) ? (SetError($__LO_STATUS_PROP_SETTING_ERROR, $iError, $oDoc)) : (SetError($__LO_STATUS_SUCCESS, 2, $oDoc))
EndFunc   ;==>_LOMath_DocOpen

; #FUNCTION# ====================================================================================================================
; Name ..........: _LOMath_DocPosAndSize
; Description ...: Reposition and resize a document window.
; Syntax ........: _LOMath_DocPosAndSize(ByRef $oDoc[, $iX = Null[, $iY = Null[, $iWidth = Null[, $iHeight = Null]]]])
; Parameters ....: $oDoc                - A Document object returned by a previous _LOMath_DocOpen, _LOMath_DocConnect, or _LOMath_DocCreate function.
;                  $iX                  - [optional] Default is Null. The X coordinate of the window.
;                  $iY                  - [optional] Default is Null. The Y coordinate of the window.
;                  $iWidth              - [optional] Default is Null. The width of the window, in pixels(?).
;                  $iHeight             - [optional] Default is Null. The height of the window, in pixels(?).
; Return values .: Success: 1 or Array.
;                  @Error: 0, @Extended: 0, Return: 1 = Success. Settings were successfully set.
;                  @Error: 0, @Extended: 1, Return: Array = Success. All optional parameters were called with Null, returning current settings in a 4 Element Array with values in order of function parameters.
;                  Failure: 0 and sets @Error and @Extended to non-zero.
;                  --Input Errors--
;                  @Error: 1, @Extended: 1 = $oDoc not an Object.
;                  @Error: 1, @Extended: 2 = $iX not an Integer.
;                  @Error: 1, @Extended: 3 = $iY not an Integer.
;                  @Error: 1, @Extended: 4 = $iWidth not an Integer.
;                  @Error: 1, @Extended: 5 = $iHeight not an Integer.
;                  --Processing Errors--
;                  @Error: 3, @Extended: 1 = Error retrieving Position and Size Structure Object.
;                  @Error: 3, @Extended: 2 = Error retrieving Position and Size Structure Object for error checking.
;                  --Property Setting Errors--
;                  @Error: 4, @Extended: ? = Some settings were not successfully set. Use BitAND to test @Extended for the following values:
;                  |                               1 = Error setting $iX
;                  |                               2 = Error setting $iY
;                  |                               4 = Error setting $iWidth
;                  |                               8 = Error setting $iHeight
; Author ........: donnyh13
; Modified ......:
; Remarks .......: X & Y, on my computer at least, seem to go no lower than 8(X) and 30(Y), if you enter lower than this, it will cause a "property setting Error".
;                  If you want more accurate functionality, use the "WinMove" AutoIt function.
;                  To retrieve the current value(s): Omit all optional parameters, or pass Null for each parameter.
;                  To skip parameters: Pass the Null keyword to any optional parameter.
; Related .......: _LOMath_DocMaximize, _LOMath_DocMinimize, _LOMath_DocToFront
; Link ..........:
; Example .......: Yes
; ===============================================================================================================================
Func _LOMath_DocPosAndSize(ByRef $oDoc, $iX = Null, $iY = Null, $iWidth = Null, $iHeight = Null)
	Local $oCOM_ErrorHandler = ObjEvent("AutoIt.Error", __LOMath_InternalComErrorHandler)
	#forceref $oCOM_ErrorHandler

	Local $tWindowSize
	Local Const $iPosSize = 15 ; adjust both size and position.
	Local $iError = 0
	Local $aiWinPosSize[4]

	If Not IsObj($oDoc) Then Return SetError($__LO_STATUS_INPUT_ERROR, 1, 0)

	$tWindowSize = $oDoc.CurrentController.Frame.ContainerWindow.getPosSize()
	If Not IsObj($tWindowSize) Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 1, 0)

	If __LO_VarsAreNull($iX, $iY, $iWidth, $iHeight) Then
		__LO_ArrayFill($aiWinPosSize, $tWindowSize.X(), $tWindowSize.Y(), $tWindowSize.Width(), $tWindowSize.Height())

		Return SetError($__LO_STATUS_SUCCESS, 2, $aiWinPosSize)
	EndIf

	If ($iX <> Null) Then
		If Not IsInt($iX) Then Return SetError($__LO_STATUS_INPUT_ERROR, 2, 0)

		$tWindowSize.X = $iX
	EndIf

	If ($iY <> Null) Then
		If Not IsInt($iY) Then Return SetError($__LO_STATUS_INPUT_ERROR, 3, 0)

		$tWindowSize.Y = $iY
	EndIf

	If ($iWidth <> Null) Then
		If Not IsInt($iWidth) Then Return SetError($__LO_STATUS_INPUT_ERROR, 4, 0)

		$tWindowSize.Width = $iWidth
	EndIf

	If ($iHeight <> Null) Then
		If Not IsInt($iHeight) Then Return SetError($__LO_STATUS_INPUT_ERROR, 5, 0)

		$tWindowSize.Height = $iHeight
	EndIf

	$oDoc.CurrentController.Frame.ContainerWindow.setPosSize($tWindowSize.X, $tWindowSize.Y, $tWindowSize.Width, $tWindowSize.Height, $iPosSize)

	$tWindowSize = $oDoc.CurrentController.Frame.ContainerWindow.getPosSize()
	If Not IsObj($tWindowSize) Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 2, 0)

	$iError = (__LO_VarsAreNull($iX)) ? ($iError) : (($tWindowSize.X() = $iX) ? ($iError) : (BitOR($iError, 1)))
	$iError = (__LO_VarsAreNull($iY)) ? ($iError) : (($tWindowSize.Y() = $iY) ? ($iError) : (BitOR($iError, 2)))
	$iError = (__LO_VarsAreNull($iWidth)) ? ($iError) : (($tWindowSize.Width() = $iWidth) ? ($iError) : (BitOR($iError, 4)))
	$iError = (__LO_VarsAreNull($iHeight)) ? ($iError) : (($tWindowSize.Height() = $iHeight) ? ($iError) : (BitOR($iError, 8)))

	Return ($iError > 0) ? (SetError($__LO_STATUS_PROP_SETTING_ERROR, $iError, 0)) : (SetError($__LO_STATUS_SUCCESS, 0, 1))
EndFunc   ;==>_LOMath_DocPosAndSize

; #FUNCTION# ====================================================================================================================
; Name ..........: _LOMath_DocRedo
; Description ...: Perform one Redo action for a document.
; Syntax ........: _LOMath_DocRedo(ByRef $oDoc)
; Parameters ....: $oDoc                - A Document object returned by a previous _LOMath_DocOpen, _LOMath_DocConnect, or _LOMath_DocCreate function.
; Return values .: Success: 1
;                  @Error: 0, @Extended: 0, Return: 1 = Successfully performed a redo action.
;                  Failure: 0 and sets @Error and @Extended to non-zero.
;                  --Input Errors--
;                  @Error: 1, @Extended: 1 = $oDoc not an Object.
;                  --Processing Errors--
;                  @Error: 3, @Extended: 1 = Document does not have a redo action to perform.
; Author ........: donnyh13
; Modified ......:
; Remarks .......: Warning: The Undo/Redo stack does not seem to currently contain actions performed using the API. It only contains user actions.
; Related .......: _LOMath_DocRedoIsPossible, _LOMath_DocRedoGetAllActionTitles, _LOMath_DocRedoCurActionTitle, _LOMath_DocUndo
; Link ..........:
; Example .......: Yes
; ===============================================================================================================================
Func _LOMath_DocRedo(ByRef $oDoc)
	Local $oCOM_ErrorHandler = ObjEvent("AutoIt.Error", __LOMath_InternalComErrorHandler)
	#forceref $oCOM_ErrorHandler

	If Not IsObj($oDoc) Then Return SetError($__LO_STATUS_INPUT_ERROR, 1, 0)

	If ($oDoc.UndoManager.isRedoPossible()) Then
		$oDoc.UndoManager.Redo()

		_LOMath_DocExecuteDispatch($oDoc, "uno:Draw") ; Cause the Formula to be updated so the Redo will appear. Otherwise it works, but is invisible.

		Return SetError($__LO_STATUS_SUCCESS, 1, 0)

	Else

		Return SetError($__LO_STATUS_PROCESSING_ERROR, 1, 0)
	EndIf
EndFunc   ;==>_LOMath_DocRedo

; #FUNCTION# ====================================================================================================================
; Name ..........: _LOMath_DocRedoClear
; Description ...: Clear all Redo Actions in the Redo Action List.
; Syntax ........: _LOMath_DocRedoClear(ByRef $oDoc)
; Parameters ....: $oDoc                - A Document object returned by a previous _LOMath_DocOpen, _LOMath_DocConnect, or _LOMath_DocCreate function.
; Return values .: Success: 1
;                  @Error: 0, @Extended: 0, Return: 1 = Success. Successfully cleared all Redo Actions.
;                  Failure: 0 and sets @Error and @Extended to non-zero.
;                  --Input Errors--
;                  @Error: 1, @Extended: 1 = $oDoc not an Object.
; Author ........: donnyh13
; Modified ......:
; Remarks .......:
; Related .......: _LOMath_DocUndoClear
; Link ..........:
; Example .......: Yes
; ===============================================================================================================================
Func _LOMath_DocRedoClear(ByRef $oDoc)
	Local $oCOM_ErrorHandler = ObjEvent("AutoIt.Error", __LOMath_InternalComErrorHandler)
	#forceref $oCOM_ErrorHandler

	If Not IsObj($oDoc) Then Return SetError($__LO_STATUS_INPUT_ERROR, 1, 0)

	$oDoc.UndoManager.clearRedo()

	Return SetError($__LO_STATUS_SUCCESS, 0, 1)
EndFunc   ;==>_LOMath_DocRedoClear

; #FUNCTION# ====================================================================================================================
; Name ..........: _LOMath_DocRedoCurActionTitle
; Description ...: Retrieve the current Redo action Title.
; Syntax ........: _LOMath_DocRedoCurActionTitle(ByRef $oDoc)
; Parameters ....: $oDoc                - A Document object returned by a previous _LOMath_DocOpen, _LOMath_DocConnect, or _LOMath_DocCreate function.
; Return values .: Success: String
;                  @Error: 0, @Extended: 0, Return: String = Returning the current available redo action title as a String. Will be an empty String if no action is available.
;                  Failure: 0 and sets @Error and @Extended to non-zero.
;                  --Input Errors--
;                  @Error: 1, @Extended: 1 = $oDoc not an Object.
;                  --Processing Errors--
;                  @Error: 3, @Extended: 1 = Failed to retrieve current Redo Action.
; Author ........: donnyh13
; Modified ......:
; Remarks .......: Warning: The Undo/Redo stack does not seem to currently contain actions performed using the API. It only contains user actions.
; Related .......: _LOMath_DocRedo, _LOMath_DocRedoGetAllActionTitles, _LOMath_DocRedoIsPossible, _LOMath_DocUndoCurActionTitle
; Link ..........:
; Example .......: Yes
; ===============================================================================================================================
Func _LOMath_DocRedoCurActionTitle(ByRef $oDoc)
	Local $oCOM_ErrorHandler = ObjEvent("AutoIt.Error", __LOMath_InternalComErrorHandler)
	#forceref $oCOM_ErrorHandler

	Local $sRedoAction

	If Not IsObj($oDoc) Then Return SetError($__LO_STATUS_INPUT_ERROR, 1, 0)

	$sRedoAction = $oDoc.UndoManager.getCurrentRedoActionTitle()
	If ($sRedoAction = Null) Then $sRedoAction = ""
	If Not IsString($sRedoAction) Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 1, 0)

	Return SetError($__LO_STATUS_SUCCESS, 0, $sRedoAction)
EndFunc   ;==>_LOMath_DocRedoCurActionTitle

; #FUNCTION# ====================================================================================================================
; Name ..........: _LOMath_DocRedoGetAllActionTitles
; Description ...: Retrieve all available Redo action Titles.
; Syntax ........: _LOMath_DocRedoGetAllActionTitles(ByRef $oDoc)
; Parameters ....: $oDoc                - A Document object returned by a previous _LOMath_DocOpen, _LOMath_DocConnect, or _LOMath_DocCreate function.
; Return values .: Success: Array.
;                  @Error: 0, @Extended: ?, Return: Array = Returning all available redo action Titles in an array of Strings. @Extended set to number of results.
;                  Failure: 0 and sets @Error and @Extended to non-zero.
;                  --Input Errors--
;                  @Error: 1, @Extended: 1 = $oDoc not an Object.
;                  --Processing Errors--
;                  @Error: 3, @Extended: 1 = Failed to retrieve an array of Redo action titles.
; Author ........: donnyh13
; Modified ......:
; Remarks .......: Warning: The Undo/Redo stack does not seem to currently contain actions performed using the API. It only contains user actions.
; Related .......: _LOMath_DocRedo, _LOMath_DocRedoCurActionTitle, _LOMath_DocUndoGetAllActionTitles
; Link ..........:
; Example .......: Yes
; ===============================================================================================================================
Func _LOMath_DocRedoGetAllActionTitles(ByRef $oDoc)
	Local $oCOM_ErrorHandler = ObjEvent("AutoIt.Error", __LOMath_InternalComErrorHandler)
	#forceref $oCOM_ErrorHandler

	Local $asTitles[0]

	If Not IsObj($oDoc) Then Return SetError($__LO_STATUS_INPUT_ERROR, 1, 0)

	$asTitles = $oDoc.UndoManager.getAllRedoActionTitles()
	If Not IsArray($asTitles) Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 1, 0)

	Return SetError($__LO_STATUS_SUCCESS, UBound($asTitles), $asTitles)
EndFunc   ;==>_LOMath_DocRedoGetAllActionTitles

; #FUNCTION# ====================================================================================================================
; Name ..........: _LOMath_DocRedoIsPossible
; Description ...: Test whether a Redo action is available to perform for a document.
; Syntax ........: _LOMath_DocRedoIsPossible(ByRef $oDoc)
; Parameters ....: $oDoc                - A Document object returned by a previous _LOMath_DocOpen, _LOMath_DocConnect, or _LOMath_DocCreate function.
; Return values .: Success: Boolean
;                  @Error: 0, @Extended: 0, Return: Boolean = Returning True if the document has a redo action to perform, else False.
;                  Failure: 0 and sets @Error and @Extended to non-zero.
;                  --Input Errors--
;                  @Error: 1, @Extended: 1 = $oDoc not an Object.
;                  --Processing Errors--
;                  @Error: 3, @Extended: 1 = Failed to query whether a Redo is possible.
; Author ........: donnyh13
; Modified ......:
; Remarks .......: Warning: The Undo/Redo stack does not seem to currently contain actions performed using the API. It only contains user actions.
; Related .......: _LOMath_DocRedo, _LOMath_DocRedoCurActionTitle, _LOMath_DocRedoGetAllActionTitles, _LOMath_DocUndoIsPossible
; Link ..........:
; Example .......: Yes
; ===============================================================================================================================
Func _LOMath_DocRedoIsPossible(ByRef $oDoc)
	Local $oCOM_ErrorHandler = ObjEvent("AutoIt.Error", __LOMath_InternalComErrorHandler)
	#forceref $oCOM_ErrorHandler

	Local $bIsRedoPoss

	If Not IsObj($oDoc) Then Return SetError($__LO_STATUS_INPUT_ERROR, 1, 0)

	$bIsRedoPoss = $oDoc.UndoManager.isRedoPossible()
	If Not IsBool($bIsRedoPoss) Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 1, 0)

	Return SetError($__LO_STATUS_SUCCESS, 1, $bIsRedoPoss)
EndFunc   ;==>_LOMath_DocRedoIsPossible

; #FUNCTION# ====================================================================================================================
; Name ..........: _LOMath_DocSave
; Description ...: Save any changes made to a Document.
; Syntax ........: _LOMath_DocSave(ByRef $oDoc)
; Parameters ....: $oDoc                - A Document object returned by a previous _LOMath_DocOpen, _LOMath_DocConnect, or _LOMath_DocCreate function.
; Return values .: Success: 1
;                  @Error: 0, @Extended: 0, Return: 1 = Document Successfully saved.
;                  Failure: 0 and sets @Error and @Extended to non-zero.
;                  --Input Errors--
;                  @Error: 1, @Extended: 1 = $oDoc not an Object.
;                  --Processing Errors--
;                  @Error: 3, @Extended: 1 = Document is Read Only or Document has no save location, try SaveAs.
; Author ........: donnyh13
; Modified ......:
; Remarks .......:
; Related .......: _LOMath_DocExport, _LOMath_DocSaveAs, _LOMath_DocIsModified, _LOMath_DocIsReadOnly, _LOMath_DocHasPath
; Link ..........:
; Example .......: Yes
; ===============================================================================================================================
Func _LOMath_DocSave(ByRef $oDoc)
	Local $oCOM_ErrorHandler = ObjEvent("AutoIt.Error", __LOMath_InternalComErrorHandler)
	#forceref $oCOM_ErrorHandler

	If Not IsObj($oDoc) Then Return SetError($__LO_STATUS_INPUT_ERROR, 1, 0)
	If Not $oDoc.hasLocation Or $oDoc.isReadOnly Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 1, 0)

	$oDoc.store()

	Return SetError($__LO_STATUS_SUCCESS, 0, 1)
EndFunc   ;==>_LOMath_DocSave

; #FUNCTION# ====================================================================================================================
; Name ..........: _LOMath_DocSaveAs
; Description ...: Save a Document with the specified file name to the path specified with any parameters called.
; Syntax ........: _LOMath_DocSaveAs(ByRef $oDoc, $sFilePath[, $sFilterName = ""[, $bOverwrite = Null[, $sPassword = Null]]])
; Parameters ....: $oDoc                - A Document object returned by a previous _LOMath_DocOpen, _LOMath_DocConnect, or _LOMath_DocCreate function.
;                  $sFilePath           - Full path to save the document to, including Filename and extension.
;                  $sFilterName         - [optional] Default is "". The filter name. Calling "" (blank string), means the filter is chosen automatically based on the file extension. If no extension is present, or if not matched to the list of extensions in this UDF, the .odf extension is used instead, with the filter name of "math8".
;                  $bOverwrite          - [optional] Default is Null. If True, the existing file will be overwritten.
;                  $sPassword           - [optional] Default is Null. Sets a password for the document. (Not all file formats can have a Password set). Null or "" (blank string) = No Password.
; Return values .: Success: String
;                  @Error: 0, @Extended: 0, Return: String = Successfully Saved the document. Returning document save path.
;                  Failure: 0 and sets @Error and @Extended to non-zero.
;                  --Input Errors--
;                  @Error: 1, @Extended: 1 = $oDoc not an Object.
;                  @Error: 1, @Extended: 2 = $sFilePath not a String.
;                  @Error: 1, @Extended: 3 = $sFilterName not a String.
;                  @Error: 1, @Extended: 4 = $bOverwrite not a Boolean.
;                  @Error: 1, @Extended: 5 = $sPassword not a String.
;                  --Initialization Errors--
;                  @Error: 2, @Extended: 1 = Error creating FilterName Property
;                  @Error: 2, @Extended: 2 = Error creating Overwrite Property
;                  @Error: 2, @Extended: 3 = Error creating Password Property
;                  --Processing Errors--
;                  @Error: 3, @Extended: 1 = Error Converting Path to/from L.O. URL
;                  @Error: 3, @Extended: 2 = Error retrieving FilterName.
; Author ........: donnyh13
; Modified ......:
; Remarks .......: Alters original save path (if there was one) to the new path.
; Related .......: _LOMath_DocExport, _LOMath_DocSave
; Link ..........:
; Example .......: Yes
; ===============================================================================================================================
Func _LOMath_DocSaveAs(ByRef $oDoc, $sFilePath, $sFilterName = "", $bOverwrite = Null, $sPassword = Null)
	Local $oCOM_ErrorHandler = ObjEvent("AutoIt.Error", __LOMath_InternalComErrorHandler)
	#forceref $oCOM_ErrorHandler

	Local $aProperties[1]
	Local $sSavePath

	If Not IsObj($oDoc) Then Return SetError($__LO_STATUS_INPUT_ERROR, 1, 0)
	If Not IsString($sFilePath) Then Return SetError($__LO_STATUS_INPUT_ERROR, 2, 0)
	If Not IsString($sFilterName) Then Return SetError($__LO_STATUS_INPUT_ERROR, 3, 0)

	$sFilePath = _LO_PathConvert($sFilePath, $LO_PATHCONV_OFFICE_RETURN)
	If @error Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 1, 0)

	If ($sFilterName = "") Or ($sFilterName = " ") Then $sFilterName = __LOMath_FilterNameGet($sFilePath)
	If @error Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 2, 0)

	$aProperties[0] = __LO_SetPropertyValue("FilterName", $sFilterName)
	If @error Then Return SetError($__LO_STATUS_INIT_ERROR, 1, 0)

	If ($bOverwrite <> Null) Then
		If Not IsBool($bOverwrite) Then Return SetError($__LO_STATUS_INPUT_ERROR, 4, 0)

		ReDim $aProperties[UBound($aProperties) + 1]
		$aProperties[UBound($aProperties) - 1] = __LO_SetPropertyValue("Overwrite", $bOverwrite)
		If @error Then Return SetError($__LO_STATUS_INIT_ERROR, 2, 0)
	EndIf

	If $sPassword <> Null Then
		If Not IsString($sPassword) Then Return SetError($__LO_STATUS_INPUT_ERROR, 5, 0)

		ReDim $aProperties[UBound($aProperties) + 1]
		$aProperties[UBound($aProperties) - 1] = __LO_SetPropertyValue("Password", $sPassword)
		If @error Then Return SetError($__LO_STATUS_INIT_ERROR, 3, 0)
	EndIf

	$oDoc.storeAsURL($sFilePath, $aProperties)

	$sSavePath = _LO_PathConvert($sFilePath, $LO_PATHCONV_PCPATH_RETURN)
	If @error Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 1, 0)

	Return SetError($__LO_STATUS_SUCCESS, 0, $sSavePath)
EndFunc   ;==>_LOMath_DocSaveAs

; #FUNCTION# ====================================================================================================================
; Name ..........: _LOMath_DocToFront
; Description ...: Bring the called document to the front of the other windows.
; Syntax ........: _LOMath_DocToFront(ByRef $oDoc)
; Parameters ....: $oDoc                - A Document object returned by a previous _LOMath_DocOpen, _LOMath_DocConnect, or _LOMath_DocCreate function.
; Return values .: Success: 1
;                  @Error: 0, @Extended: 0, Return: 1 = Success. Window was successfully brought to the front of the open windows.
;                  Failure: 0 and sets @Error and @Extended to non-zero.
;                  --Input Errors--
;                  @Error: 1, @Extended: 1 = $oDoc not an Object.
; Author ........: donnyh13
; Modified ......:
; Remarks .......: If minimized, the document is restored and brought to the front of the visible pages. Generally only brings the document to the front of other LibreOffice windows.
; Related .......: _LOMath_DocIsActive, _LOMath_DocMinimize
; Link ..........:
; Example .......: Yes
; ===============================================================================================================================
Func _LOMath_DocToFront(ByRef $oDoc)
	Local $oCOM_ErrorHandler = ObjEvent("AutoIt.Error", __LOMath_InternalComErrorHandler)
	#forceref $oCOM_ErrorHandler

	If Not IsObj($oDoc) Then Return SetError($__LO_STATUS_INPUT_ERROR, 1, 0)

	$oDoc.CurrentController.Frame.ContainerWindow.toFront()

	Return SetError($__LO_STATUS_SUCCESS, 0, 1)
EndFunc   ;==>_LOMath_DocToFront

; #FUNCTION# ====================================================================================================================
; Name ..........: _LOMath_DocUndo
; Description ...: Perform one Undo action for a document.
; Syntax ........: _LOMath_DocUndo(ByRef $oDoc)
; Parameters ....: $oDoc                - A Document object returned by a previous _LOMath_DocOpen, _LOMath_DocConnect, or _LOMath_DocCreate function.
; Return values .: Success: 1
;                  @Error: 0, @Extended: 0, Return: 1 = Successfully performed an undo action.
;                  Failure: 0 and sets @Error and @Extended to non-zero.
;                  --Input Errors--
;                  @Error: 1, @Extended: 1 = $oDoc not an Object.
;                  --Processing Errors--
;                  @Error: 3, @Extended: 1 = Document does not have an undo action to perform.
; Author ........: donnyh13
; Modified ......:
; Remarks .......: Warning: The Undo/Redo stack does not seem to currently contain actions performed using the API. It only contains user actions.
; Related .......: _LOMath_DocUndoIsPossible, _LOMath_DocUndoGetAllActionTitles, _LOMath_DocUndoCurActionTitle, _LOMath_DocRedo
; Link ..........:
; Example .......: Yes
; ===============================================================================================================================
Func _LOMath_DocUndo(ByRef $oDoc)
	Local $oCOM_ErrorHandler = ObjEvent("AutoIt.Error", __LOMath_InternalComErrorHandler)
	#forceref $oCOM_ErrorHandler

	If Not IsObj($oDoc) Then Return SetError($__LO_STATUS_INPUT_ERROR, 1, 0)

	If ($oDoc.UndoManager.isUndoPossible()) Then
		$oDoc.UndoManager.Undo()

		_LOMath_DocExecuteDispatch($oDoc, "uno:Draw") ; Cause the Formula to be updated so the Undo will appear. Otherwise it works, but is invisible.

		Return SetError($__LO_STATUS_SUCCESS, 0, 1)

	Else

		Return SetError($__LO_STATUS_PROCESSING_ERROR, 1, 0)
	EndIf
EndFunc   ;==>_LOMath_DocUndo

; #FUNCTION# ====================================================================================================================
; Name ..........: _LOMath_DocUndoClear
; Description ...: Clear all Undo and Redo Actions in the Undo/Redo Action List.
; Syntax ........: _LOMath_DocUndoClear(ByRef $oDoc)
; Parameters ....: $oDoc                - A Document object returned by a previous _LOMath_DocOpen, _LOMath_DocConnect, or _LOMath_DocCreate function.
; Return values .: Success: 1
;                  @Error: 0, @Extended: 0, Return: 1 = Success. Successfully cleared all Undo and Redo Actions.
;                  Failure: 0 and sets @Error and @Extended to non-zero.
;                  --Input Errors--
;                  @Error: 1, @Extended: 1 = $oDoc not an Object.
; Author ........: donnyh13
; Modified ......:
; Remarks .......:
; Related .......: _LOMath_DocRedoClear
; Link ..........:
; Example .......: Yes
; ===============================================================================================================================
Func _LOMath_DocUndoClear(ByRef $oDoc)
	Local $oCOM_ErrorHandler = ObjEvent("AutoIt.Error", __LOMath_InternalComErrorHandler)
	#forceref $oCOM_ErrorHandler

	If Not IsObj($oDoc) Then Return SetError($__LO_STATUS_INPUT_ERROR, 1, 0)

	$oDoc.UndoManager.clear()

	Return SetError($__LO_STATUS_SUCCESS, 0, 1)
EndFunc   ;==>_LOMath_DocUndoClear

; #FUNCTION# ====================================================================================================================
; Name ..........: _LOMath_DocUndoCurActionTitle
; Description ...: Retrieve the current Undo action Title.
; Syntax ........: _LOMath_DocUndoCurActionTitle(ByRef $oDoc)
; Parameters ....: $oDoc                - A Document object returned by a previous _LOMath_DocOpen, _LOMath_DocConnect, or _LOMath_DocCreate function.
; Return values .: Success: String
;                  @Error: 0, @Extended: 0, Return: String = Returning the current available Undo action title as a String. Will be an empty String if no action is available.
;                  Failure: 0 and sets @Error and @Extended to non-zero.
;                  --Input Errors--
;                  @Error: 1, @Extended: 1 = $oDoc not an Object.
;                  --Processing Errors--
;                  @Error: 3, @Extended: 1 = Failed to retrieve current Undo Action.
; Author ........: donnyh13
; Modified ......:
; Remarks .......: Warning: The Undo/Redo stack does not seem to currently contain actions performed using the API. It only contains user actions.
; Related .......: _LOMath_DocUndo, _LOMath_DocUndoGetAllActionTitles, _LOMath_DocUndoIsPossible, _LOMath_DocRedoCurActionTitle
; Link ..........:
; Example .......: Yes
; ===============================================================================================================================
Func _LOMath_DocUndoCurActionTitle(ByRef $oDoc)
	Local $oCOM_ErrorHandler = ObjEvent("AutoIt.Error", __LOMath_InternalComErrorHandler)
	#forceref $oCOM_ErrorHandler

	Local $sUndoAction
	If Not IsObj($oDoc) Then Return SetError($__LO_STATUS_INPUT_ERROR, 1, 0)

	$sUndoAction = $oDoc.UndoManager.getCurrentUndoActionTitle()
	If ($sUndoAction = Null) Then $sUndoAction = ""
	If Not IsString($sUndoAction) Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 1, 0)

	Return SetError($__LO_STATUS_SUCCESS, 0, $sUndoAction)
EndFunc   ;==>_LOMath_DocUndoCurActionTitle

; #FUNCTION# ====================================================================================================================
; Name ..........: _LOMath_DocUndoGetAllActionTitles
; Description ...: Retrieve all available Undo action Titles.
; Syntax ........: _LOMath_DocUndoGetAllActionTitles(ByRef $oDoc)
; Parameters ....: $oDoc                - A Document object returned by a previous _LOMath_DocOpen, _LOMath_DocConnect, or _LOMath_DocCreate function.
; Return values .: Success: Array.
;                  @Error: 0, @Extended: ?, Return: Array = Returning all available undo action Titles in an array of Strings. @Extended set to number of results.
;                  Failure: 0 and sets @Error and @Extended to non-zero.
;                  --Input Errors--
;                  @Error: 1, @Extended: 1 = $oDoc not an Object.
;                  --Processing Errors--
;                  @Error: 3, @Extended: 1 = Failed to retrieve an array of Undo action titles.
; Author ........: donnyh13
; Modified ......:
; Remarks .......: Warning: The Undo/Redo stack does not seem to currently contain actions performed using the API. It only contains user actions.
; Related .......: _LOMath_DocUndo, _LOMath_DocUndoCurActionTitle, _LOMath_DocRedoGetAllActionTitles
; Link ..........:
; Example .......: Yes
; ===============================================================================================================================
Func _LOMath_DocUndoGetAllActionTitles(ByRef $oDoc)
	Local $oCOM_ErrorHandler = ObjEvent("AutoIt.Error", __LOMath_InternalComErrorHandler)
	#forceref $oCOM_ErrorHandler

	Local $asTitles[0]

	If Not IsObj($oDoc) Then Return SetError($__LO_STATUS_INPUT_ERROR, 1, 0)

	$asTitles = $oDoc.UndoManager.getAllUndoActionTitles()
	If Not IsArray($asTitles) Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 1, 0)

	Return SetError($__LO_STATUS_SUCCESS, UBound($asTitles), $asTitles)
EndFunc   ;==>_LOMath_DocUndoGetAllActionTitles

; #FUNCTION# ====================================================================================================================
; Name ..........: _LOMath_DocUndoIsPossible
; Description ...: Test whether a Undo action is available to perform for a document.
; Syntax ........: _LOMath_DocUndoIsPossible(ByRef $oDoc)
; Parameters ....: $oDoc                - A Document object returned by a previous _LOMath_DocOpen, _LOMath_DocConnect, or _LOMath_DocCreate function.
; Return values .: Success: Boolean
;                  @Error: 0, @Extended: 0, Return: Boolean = Returning True if the document has an undo action to perform, else False.
;                  Failure: 0 and sets @Error and @Extended to non-zero.
;                  --Input Errors--
;                  @Error: 1, @Extended: 1 = $oDoc not an Object.
;                  --Processing Errors--
;                  @Error: 3, @Extended: 1 = Failed to query whether an Undo is possible.
; Author ........: donnyh13
; Modified ......:
; Remarks .......: Warning: The Undo/Redo stack does not seem to currently contain actions performed using the API. It only contains user actions.
; Related .......: _LOMath_DocUndo, _LOMath_DocRedoIsPossible
; Link ..........:
; Example .......: Yes
; ===============================================================================================================================
Func _LOMath_DocUndoIsPossible(ByRef $oDoc)
	Local $oCOM_ErrorHandler = ObjEvent("AutoIt.Error", __LOMath_InternalComErrorHandler)
	#forceref $oCOM_ErrorHandler

	Local $bIsUndoPoss

	If Not IsObj($oDoc) Then Return SetError($__LO_STATUS_INPUT_ERROR, 1, 0)

	$bIsUndoPoss = $oDoc.UndoManager.isUndoPossible()
	If Not IsBool($bIsUndoPoss) Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 1, 0)

	Return SetError($__LO_STATUS_SUCCESS, 1, $bIsUndoPoss)
EndFunc   ;==>_LOMath_DocUndoIsPossible

; #FUNCTION# ====================================================================================================================
; Name ..........: _LOMath_DocVisible
; Description ...: Set or retrieve the current visibility of a document.
; Syntax ........: _LOMath_DocVisible(ByRef $oDoc[, $bVisible = Null])
; Parameters ....: $oDoc                - A Document object returned by a previous _LOMath_DocOpen, _LOMath_DocConnect, or _LOMath_DocCreate function.
;                  $bVisible            - [optional] Default is Null. If True, the document is visible.
; Return values .: Success: 1 or Boolean.
;                  @Error: 0, @Extended: 0, Return: 1 = Success. $bVisible successfully set.
;                  @Error: 0, @Extended: 1, Return: Boolean = Success. Returning current visibility state of the Document, True if visible, False if invisible.
;                  Failure: 0 and sets @Error and @Extended to non-zero.
;                  --Input Errors--
;                  @Error: 1, @Extended: 1 = $oDoc not an Object.
;                  @Error: 1, @Extended: 2 = $bVisible not a Boolean.
;                  --Processing Errors--
;                  @Error: 3, @Extended: 1 = Failed to query whether Document is visible.
;                  --Property Setting Errors--
;                  @Error: 4, @Extended: ? = Some settings were not successfully set. Use BitAND to test @Extended for following values:
;                  |                               1 = Error setting $bVisible
; Author ........: donnyh13
; Modified ......:
; Remarks .......: To retrieve the current value(s): Omit all optional parameters, or pass Null for each parameter.
; Related .......: _LOMath_DocCreate, _LOMath_DocOpen
; Link ..........:
; Example .......: Yes
; ===============================================================================================================================
Func _LOMath_DocVisible(ByRef $oDoc, $bVisible = Null)
	Local $oCOM_ErrorHandler = ObjEvent("AutoIt.Error", __LOMath_InternalComErrorHandler)
	#forceref $oCOM_ErrorHandler

	Local $bIsVis
	Local $iError = 0

	If Not IsObj($oDoc) Then Return SetError($__LO_STATUS_INPUT_ERROR, 1, 0)

	If __LO_VarsAreNull($bVisible) Then
		$bIsVis = $oDoc.CurrentController.Frame.ContainerWindow.isVisible()
		If Not IsBool($bIsVis) Then Return SetError($__LO_STATUS_PROCESSING_ERROR, 1, 0)

		Return SetError($__LO_STATUS_SUCCESS, 1, $bIsVis)
	EndIf

	If Not IsBool($bVisible) Then Return SetError($__LO_STATUS_INPUT_ERROR, 2, 0)

	$oDoc.CurrentController.Frame.ContainerWindow.Visible = $bVisible
	$iError = ($oDoc.CurrentController.Frame.ContainerWindow.isVisible() = $bVisible) ? ($iError) : (BitOR($iError, 1))

	Return ($iError > 0) ? (SetError($__LO_STATUS_PROP_SETTING_ERROR, $iError, 0)) : (SetError($__LO_STATUS_SUCCESS, 0, 1))
EndFunc   ;==>_LOMath_DocVisible
