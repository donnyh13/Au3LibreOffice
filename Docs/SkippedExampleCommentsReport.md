# Report: Remaining Low-Value Comments in Examples

## Summary

At branch `docs/udf-documentation-audit` (HEAD `a3ba583`), a static scan of all 2,000 `Examples/*.au3` scripts found **933 high-confidence candidates** for removal or consolidation. These comments are not factually wrong; each is a repeated generic caption whose next executable line performs exactly the named operation. Their value is low because they add no rationale, parameter explanation, expected result, or behavioral caveat.

| Repeated comment | Instances | Files | Immediate code check |
| --- | ---: | ---: | --- |
| `Insert some text` | 416 | 306 | 416/416 following lines match the named operation |
| `Insert data into the statement` | 347 | 16 | 347/347 following lines match the named operation |
| `Execute the statement` | 62 | 16 | 62/62 following lines match the named operation |
| `Insert a Textbox` | 62 | 62 | 62/62 following lines match the named operation |
| `Insert a Column` | 46 | 46 | 46/46 following lines match the named operation |

**Recommendation:** Remove these captions when the following call is self-explanatory, or replace them with a comment that explains the reason for the setup or the expected result. Do not replace one generic caption with another. This is a report only; no example files were changed.

## Scope and method

- Scanned all 2,000 current `.au3` files under `Examples/` and matched five exact, repeated comment patterns (ignoring capitalization and an optional period).
- For each match, checked the next nonblank, non-comment line. All 933 matched lines call a corresponding insertion, prepared-statement setter, or execution API. Counts are comment instances, not unique functions or unique examples.
- The findings below are exhaustive for these five patterns. This is a targeted pattern-based pass, not a claim that every comment in all 2,000 files has been individually judged for usefulness. Other simple action captions may be similarly low-value; context-dependent captions were not automatically labeled pointless.

## Findings

### `Insert some text` — 416 instances

The comment is immediately followed by code whose API call directly performs the described action. The comment contributes no additional intent or explanation in these instances. Locations are listed in the appendix.

### `Insert data into the statement` — 347 instances

The comment is immediately followed by code whose API call directly performs the described action. The comment contributes no additional intent or explanation in these instances. Locations are listed in the appendix.

### `Execute the statement` — 62 instances

The comment is immediately followed by code whose API call directly performs the described action. The comment contributes no additional intent or explanation in these instances. Locations are listed in the appendix.

### `Insert a Textbox` — 62 instances

The comment is immediately followed by code whose API call directly performs the described action. The comment contributes no additional intent or explanation in these instances. Locations are listed in the appendix.

### `Insert a Column` — 46 instances

The comment is immediately followed by code whose API call directly performs the described action. The comment contributes no additional intent or explanation in these instances. Locations are listed in the appendix.

## Similar comments intentionally not classified as pointless

- `Retrieve the document view cursor to insert text with` appears 459 times in 458 files. Although it restates the getter, it also explains why the example obtains a view cursor; retain unless the setup is otherwise clear or the cursor is not used for text insertion.
- `Create a unique file name` (183 instances), `Delete the file` (206), and `Close the connection` (143) document collision avoidance or resource cleanup; these are useful lifecycle cues despite naming familiar operations.
- Comments describing returned array contents, units/conversions, exact sample values, or setup needed for a later demonstration were excluded.

## Appendix: locations

Line numbers refer to branch HEAD `a3ba583`. Each group lists every matching comment location as `Examples/path.au3:line` (comments are unchanged by this report).

### Insert some text

- `Examples/_LOCalc_CellStylesGetNames.au3`: 32, 71
- `Examples/_LOCalc_CommentCreateTextCursor.au3`: 33
- `Examples/_LOCalc_PageStylesGetNames.au3`: 28, 56
- `Examples/_LOCalc_TextCursorIsCollapsed.au3`: 26
- `Examples/_LOCalc_TextCursorMove.au3`: 25
- `Examples/_LODraw_CursorCharEffect.au3`: 26
- `Examples/_LODraw_CursorCharFont.au3`: 26
- `Examples/_LODraw_CursorCharFontColor.au3`: 26
- `Examples/_LODraw_CursorCharOverLine.au3`: 26
- `Examples/_LODraw_CursorCharPosition.au3`: 26
- `Examples/_LODraw_CursorCharScaling.au3`: 26
- `Examples/_LODraw_CursorCharSpacing.au3`: 26
- `Examples/_LODraw_CursorCharStrikeOut.au3`: 26
- `Examples/_LODraw_CursorCharUnderLine.au3`: 26
- `Examples/_LODraw_CursorGetString.au3`: 26
- `Examples/_LODraw_CursorGoToRange.au3`: 25, 39
- `Examples/_LODraw_CursorInsertString.au3`: 25, 37
- `Examples/_LODraw_CursorIsCollapsed.au3`: 26
- `Examples/_LODraw_CursorMove.au3`: 25, 29, 41, 51, 61, 79
- `Examples/_LODraw_CursorParAlignment.au3`: 26
- `Examples/_LODraw_CursorParIndent.au3`: 27
- `Examples/_LODraw_CursorParSpacing.au3`: 27
- `Examples/_LODraw_CursorParTabStopCreate.au3`: 26
- `Examples/_LODraw_CursorParTabStopDelete.au3`: 27
- `Examples/_LODraw_CursorParTabStopMod.au3`: 27
- `Examples/_LODraw_CursorParTabStopsGetList.au3`: 28
- `Examples/_LODraw_DocSave.au3`: 38
- `Examples/_LODraw_FieldDateTimeInsert.au3`: 26, 38
- `Examples/_LODraw_ShapeCharEffect.au3`: 26
- `Examples/_LODraw_ShapeCharFont.au3`: 26
- `Examples/_LODraw_ShapeCharFontColor.au3`: 26
- `Examples/_LODraw_ShapeCharOverLine.au3`: 26
- `Examples/_LODraw_ShapeCharPosition.au3`: 26
- `Examples/_LODraw_ShapeCharScaling.au3`: 26
- `Examples/_LODraw_ShapeCharSpacing.au3`: 26
- `Examples/_LODraw_ShapeCharStrikeOut.au3`: 26
- `Examples/_LODraw_ShapeCharUnderLine.au3`: 26
- `Examples/_LODraw_ShapeCreateTextCursor.au3`: 27, 43
- `Examples/_LODraw_ShapeParAlignment.au3`: 26
- `Examples/_LODraw_ShapeParIndent.au3`: 27
- `Examples/_LODraw_ShapeParSpacing.au3`: 27
- `Examples/_LODraw_ShapeParTabStopCreate.au3`: 26
- `Examples/_LODraw_ShapeParTabStopDelete.au3`: 27
- `Examples/_LODraw_ShapeParTabStopMod.au3`: 27
- `Examples/_LODraw_ShapeParTabStopsGetList.au3`: 28
- `Examples/_LODraw_ShapePosition.au3`: 27
- `Examples/_LODraw_ShapeStyleCharEffect.au3`: 30
- `Examples/_LODraw_ShapeStyleCharFont.au3`: 30
- `Examples/_LODraw_ShapeStyleCharFontColor.au3`: 30
- `Examples/_LODraw_ShapeStyleCharOverLine.au3`: 30
- `Examples/_LODraw_ShapeStyleCharStrikeOut.au3`: 30
- `Examples/_LODraw_ShapeStyleCharUnderLine.au3`: 30
- `Examples/_LODraw_ShapeStyleLineArrowStyles.au3`: 31
- `Examples/_LODraw_ShapeStyleLineProperties.au3`: 31
- `Examples/_LODraw_ShapeStyleParAlignment.au3`: 30
- `Examples/_LODraw_ShapeStyleParIndent.au3`: 31
- `Examples/_LODraw_ShapeStyleParSpacing.au3`: 31
- `Examples/_LODraw_ShapeStyleParTabStopCreate.au3`: 30
- `Examples/_LODraw_ShapeStyleParTabStopDelete.au3`: 31
- `Examples/_LODraw_ShapeStyleParTabStopMod.au3`: 31
- `Examples/_LODraw_ShapeStyleParTabStopsGetList.au3`: 32
- `Examples/_LODraw_ShapeStyleTextAttrAnimation.au3`: 30
- `Examples/_LODraw_ShapeStyleTextAttrFit.au3`: 30
- `Examples/_LODraw_ShapeStyleTextAttrSettings.au3`: 30
- `Examples/_LODraw_ShapeTextAttrAnimation.au3`: 26
- `Examples/_LODraw_ShapeTextAttrColumns.au3`: 26
- `Examples/_LODraw_ShapeTextAttrFit.au3`: 34
- `Examples/_LODraw_ShapeTextAttrSettings.au3`: 26
- `Examples/_LODraw_ShapesGetCount.au3`: 26
- `Examples/_LODraw_ShapesGetList.au3`: 27
- `Examples/_LODraw_TableCellCreateTextCursor.au3`: 29
- `Examples/_LOImpress_CursorCharEffect.au3`: 34
- `Examples/_LOImpress_CursorCharFont.au3`: 34
- `Examples/_LOImpress_CursorCharFontColor.au3`: 34
- `Examples/_LOImpress_CursorCharOverLine.au3`: 34
- `Examples/_LOImpress_CursorCharPosition.au3`: 34
- `Examples/_LOImpress_CursorCharScaling.au3`: 34
- `Examples/_LOImpress_CursorCharSpacing.au3`: 34
- `Examples/_LOImpress_CursorCharStrikeOut.au3`: 34
- `Examples/_LOImpress_CursorCharUnderLine.au3`: 34
- `Examples/_LOImpress_CursorGetString.au3`: 34
- `Examples/_LOImpress_CursorGoToRange.au3`: 33, 47
- `Examples/_LOImpress_CursorInsertString.au3`: 29, 41
- `Examples/_LOImpress_CursorIsCollapsed.au3`: 34
- `Examples/_LOImpress_CursorMove.au3`: 33, 37, 49, 59, 69, 87
- `Examples/_LOImpress_CursorParAlignment.au3`: 34
- `Examples/_LOImpress_CursorParIndent.au3`: 35
- `Examples/_LOImpress_CursorParSpacing.au3`: 35
- `Examples/_LOImpress_CursorParTabStopCreate.au3`: 34
- `Examples/_LOImpress_CursorParTabStopDelete.au3`: 35
- `Examples/_LOImpress_CursorParTabStopMod.au3`: 35
- `Examples/_LOImpress_CursorParTabStopsGetList.au3`: 36
- `Examples/_LOImpress_DocSave.au3`: 42, 54
- `Examples/_LOImpress_FieldDateTimeInsert.au3`: 30, 42
- `Examples/_LOImpress_ShapeCharEffect.au3`: 34
- `Examples/_LOImpress_ShapeCharFont.au3`: 34
- `Examples/_LOImpress_ShapeCharFontColor.au3`: 34
- `Examples/_LOImpress_ShapeCharOverLine.au3`: 34
- `Examples/_LOImpress_ShapeCharPosition.au3`: 34
- `Examples/_LOImpress_ShapeCharScaling.au3`: 34
- `Examples/_LOImpress_ShapeCharSpacing.au3`: 34
- `Examples/_LOImpress_ShapeCharStrikeOut.au3`: 34
- `Examples/_LOImpress_ShapeCharUnderLine.au3`: 34
- `Examples/_LOImpress_ShapeCreateTextCursor.au3`: 35, 51
- `Examples/_LOImpress_ShapeParAlignment.au3`: 34
- `Examples/_LOImpress_ShapeParIndent.au3`: 35
- `Examples/_LOImpress_ShapeParSpacing.au3`: 35
- `Examples/_LOImpress_ShapeParTabStopCreate.au3`: 34
- `Examples/_LOImpress_ShapeParTabStopDelete.au3`: 35
- `Examples/_LOImpress_ShapeParTabStopMod.au3`: 34
- `Examples/_LOImpress_ShapeParTabStopsGetList.au3`: 36
- `Examples/_LOImpress_ShapePresStyleCharEffect.au3`: 37
- `Examples/_LOImpress_ShapePresStyleCharFont.au3`: 37
- `Examples/_LOImpress_ShapePresStyleCharFontColor.au3`: 37
- `Examples/_LOImpress_ShapePresStyleCharOverLine.au3`: 37
- `Examples/_LOImpress_ShapePresStyleCharStrikeOut.au3`: 37
- `Examples/_LOImpress_ShapePresStyleCharUnderLine.au3`: 37
- `Examples/_LOImpress_ShapePresStyleLineArrowStyles.au3`: 38
- `Examples/_LOImpress_ShapePresStyleLineProperties.au3`: 38
- `Examples/_LOImpress_ShapePresStyleParAlignment.au3`: 37
- `Examples/_LOImpress_ShapePresStyleParIndent.au3`: 38
- `Examples/_LOImpress_ShapePresStyleParSpacing.au3`: 38
- `Examples/_LOImpress_ShapePresStyleParTabStopCreate.au3`: 38
- `Examples/_LOImpress_ShapePresStyleParTabStopDelete.au3`: 39
- `Examples/_LOImpress_ShapePresStyleParTabStopMod.au3`: 38
- `Examples/_LOImpress_ShapePresStyleParTabStopsGetList.au3`: 40
- `Examples/_LOImpress_ShapePresStyleTextAttrFit.au3`: 38
- `Examples/_LOImpress_ShapePresStyleTextAttrSettings.au3`: 38
- `Examples/_LOImpress_ShapeStyleCharEffect.au3`: 34
- `Examples/_LOImpress_ShapeStyleCharFont.au3`: 34
- `Examples/_LOImpress_ShapeStyleCharFontColor.au3`: 34
- `Examples/_LOImpress_ShapeStyleCharOverLine.au3`: 34
- `Examples/_LOImpress_ShapeStyleCharStrikeOut.au3`: 34
- `Examples/_LOImpress_ShapeStyleCharUnderLine.au3`: 34
- `Examples/_LOImpress_ShapeStyleLineArrowStyles.au3`: 35
- `Examples/_LOImpress_ShapeStyleLineProperties.au3`: 35
- `Examples/_LOImpress_ShapeStyleParAlignment.au3`: 34
- `Examples/_LOImpress_ShapeStyleParIndent.au3`: 35
- `Examples/_LOImpress_ShapeStyleParSpacing.au3`: 35
- `Examples/_LOImpress_ShapeStyleParTabStopCreate.au3`: 34
- `Examples/_LOImpress_ShapeStyleParTabStopDelete.au3`: 35
- `Examples/_LOImpress_ShapeStyleParTabStopMod.au3`: 35
- `Examples/_LOImpress_ShapeStyleParTabStopsGetList.au3`: 36
- `Examples/_LOImpress_ShapeStyleTextAttrAnimation.au3`: 34
- `Examples/_LOImpress_ShapeStyleTextAttrFit.au3`: 34
- `Examples/_LOImpress_ShapeStyleTextAttrSettings.au3`: 34
- `Examples/_LOImpress_ShapeTextAttrColumns.au3`: 30
- `Examples/_LOImpress_ShapeTextAttrFit.au3`: 38
- `Examples/_LOImpress_ShapeTextAttrSettings.au3`: 30
- `Examples/_LOImpress_TableCellCreateTextCursor.au3`: 33
- `Examples/_LOWriter_CharStylesGetNames.au3`: 29, 64
- `Examples/_LOWriter_CursorCreateTextCursor.au3`: 17
- `Examples/_LOWriter_CursorGetStatus.au3`: 19
- `Examples/_LOWriter_CursorGetStatus[2].au3`: 18
- `Examples/_LOWriter_CursorHyperlink.au3`: 19
- `Examples/_LOWriter_CursorMove.au3`: 17
- `Examples/_LOWriter_CursorParObjCopy.au3`: 18
- `Examples/_LOWriter_CursorParObjCreateList.au3`: 18
- `Examples/_LOWriter_CursorParObjDelete.au3`: 18
- `Examples/_LOWriter_CursorParObjPaste.au3`: 18
- `Examples/_LOWriter_CursorParObjSectionsGet.au3`: 19
- `Examples/_LOWriter_CursorViewCursorGetPosition.au3`: 18
- `Examples/_LOWriter_DateFormatKeysGetList.au3`: 28
- `Examples/_LOWriter_DirFrmtGetCurStyles.au3`: 18
- `Examples/_LOWriter_DirFrmtGetCurStyles[2].au3`: 19
- `Examples/_LOWriter_DocConvertTextToTable.au3`: 17
- `Examples/_LOWriter_DocExecuteDispatch.au3`: 20
- `Examples/_LOWriter_DocGetCounts.au3`: 18
- `Examples/_LOWriter_DocRedo.au3`: 17, 21
- `Examples/_LOWriter_DocRedoCurActionTitle.au3`: 18, 22
- `Examples/_LOWriter_DocRedoGetAllActionTitles.au3`: 19, 23
- `Examples/_LOWriter_DocRedoIsPossible.au3`: 17, 21
- `Examples/_LOWriter_DocSave.au3`: 30
- `Examples/_LOWriter_DocSelection.au3`: 17
- `Examples/_LOWriter_DocUndo.au3`: 17, 21
- `Examples/_LOWriter_DocUndoCurActionTitle.au3`: 18, 22
- `Examples/_LOWriter_DocUndoGetAllActionTitles.au3`: 19, 23
- `Examples/_LOWriter_DocUndoIsPossible.au3`: 17, 21
- `Examples/_LOWriter_EndnoteCreateTextCursor.au3`: 17
- `Examples/_LOWriter_EndnoteDelete.au3`: 17
- `Examples/_LOWriter_EndnoteGetAnchor.au3`: 17
- `Examples/_LOWriter_EndnoteInsert.au3`: 17
- `Examples/_LOWriter_EndnoteModifyAnchor.au3`: 18
- `Examples/_LOWriter_EndnoteSettingsAutoNumber.au3`: 18
- `Examples/_LOWriter_EndnoteSettingsStyles.au3`: 18
- `Examples/_LOWriter_EndnotesGetList.au3`: 18
- `Examples/_LOWriter_FieldAuthorInsert.au3`: 17
- `Examples/_LOWriter_FieldAuthorModify.au3`: 18
- `Examples/_LOWriter_FieldBookmarkDelete.au3`: 17
- `Examples/_LOWriter_FieldBookmarkExists.au3`: 17
- `Examples/_LOWriter_FieldBookmarkGetAnchor.au3`: 17, 35
- `Examples/_LOWriter_FieldBookmarkGetObjByName.au3`: 18, 34, 43
- `Examples/_LOWriter_FieldBookmarkInsert.au3`: 18, 30, 35
- `Examples/_LOWriter_FieldBookmarkModify.au3`: 18, 30, 39
- `Examples/_LOWriter_FieldBookmarksGetNames.au3`: 18, 42, 51
- `Examples/_LOWriter_FieldChapterInsert.au3`: 17
- `Examples/_LOWriter_FieldChapterModify.au3`: 18
- `Examples/_LOWriter_FieldCombCharInsert.au3`: 17
- `Examples/_LOWriter_FieldCombCharModify.au3`: 18
- `Examples/_LOWriter_FieldCommentInsert.au3`: 18
- `Examples/_LOWriter_FieldCommentModify.au3`: 20
- `Examples/_LOWriter_FieldCondTextInsert.au3`: 17
- `Examples/_LOWriter_FieldCondTextModify.au3`: 18
- `Examples/_LOWriter_FieldCurrentDisplayGet.au3`: 18, 26, 34, 48
- `Examples/_LOWriter_FieldDateTimeInsert.au3`: 19
- `Examples/_LOWriter_FieldDateTimeModify.au3`: 21
- `Examples/_LOWriter_FieldDelete.au3`: 17
- `Examples/_LOWriter_FieldDelete[2].au3`: 26
- `Examples/_LOWriter_FieldDocInfoCommentsInsert.au3`: 17
- `Examples/_LOWriter_FieldDocInfoCommentsModify.au3`: 18
- `Examples/_LOWriter_FieldDocInfoCreateAuthInsert.au3`: 17
- `Examples/_LOWriter_FieldDocInfoCreateAuthModify.au3`: 18
- `Examples/_LOWriter_FieldDocInfoCreateDateTimeInsert.au3`: 19
- `Examples/_LOWriter_FieldDocInfoCreateDateTimeModify.au3`: 28
- `Examples/_LOWriter_FieldDocInfoEditTimeInsert.au3`: 18
- `Examples/_LOWriter_FieldDocInfoEditTimeModify.au3`: 19
- `Examples/_LOWriter_FieldDocInfoKeywordsInsert.au3`: 17
- `Examples/_LOWriter_FieldDocInfoKeywordsModify.au3`: 19
- `Examples/_LOWriter_FieldDocInfoModAuthInsert.au3`: 17
- `Examples/_LOWriter_FieldDocInfoModAuthModify.au3`: 19
- `Examples/_LOWriter_FieldDocInfoModDateTimeInsert.au3`: 19
- `Examples/_LOWriter_FieldDocInfoModDateTimeModify.au3`: 28
- `Examples/_LOWriter_FieldDocInfoPrintAuthInsert.au3`: 17
- `Examples/_LOWriter_FieldDocInfoPrintAuthModify.au3`: 27
- `Examples/_LOWriter_FieldDocInfoPrintDateTimeInsert.au3`: 19
- `Examples/_LOWriter_FieldDocInfoPrintDateTimeModify.au3`: 28
- `Examples/_LOWriter_FieldDocInfoRevNumInsert.au3`: 17
- `Examples/_LOWriter_FieldDocInfoRevNumModify.au3`: 18
- `Examples/_LOWriter_FieldDocInfoSubjectInsert.au3`: 17
- `Examples/_LOWriter_FieldDocInfoSubjectModify.au3`: 18
- `Examples/_LOWriter_FieldDocInfoTitleInsert.au3`: 17
- `Examples/_LOWriter_FieldDocInfoTitleModify.au3`: 18
- `Examples/_LOWriter_FieldFileNameInsert.au3`: 26
- `Examples/_LOWriter_FieldFileNameModify.au3`: 27
- `Examples/_LOWriter_FieldFuncHiddenParInsert.au3`: 17, 25
- `Examples/_LOWriter_FieldFuncHiddenParModify.au3`: 19, 27
- `Examples/_LOWriter_FieldFuncHiddenTextInsert.au3`: 17, 25
- `Examples/_LOWriter_FieldFuncHiddenTextModify.au3`: 19, 27
- `Examples/_LOWriter_FieldFuncInputInsert.au3`: 17
- `Examples/_LOWriter_FieldFuncInputModify.au3`: 18
- `Examples/_LOWriter_FieldFuncPlaceholderInsert.au3`: 17
- `Examples/_LOWriter_FieldFuncPlaceholderModify.au3`: 18
- `Examples/_LOWriter_FieldGetAnchor.au3`: 17, 34
- `Examples/_LOWriter_FieldInputListInsert.au3`: 18
- `Examples/_LOWriter_FieldInputListModify.au3`: 20
- `Examples/_LOWriter_FieldMacroInsert.au3`: 31
- `Examples/_LOWriter_FieldMacroModify.au3`: 35
- `Examples/_LOWriter_FieldPageNumberInsert.au3`: 17
- `Examples/_LOWriter_FieldPageNumberModify.au3`: 25
- `Examples/_LOWriter_FieldRefBookMarkInsert.au3`: 17, 25
- `Examples/_LOWriter_FieldRefBookMarkModify.au3`: 18, 26
- `Examples/_LOWriter_FieldRefEndnoteInsert.au3`: 17, 25
- `Examples/_LOWriter_FieldRefEndnoteModify.au3`: 18, 26
- `Examples/_LOWriter_FieldRefFootnoteInsert.au3`: 17, 25
- `Examples/_LOWriter_FieldRefFootnoteModify.au3`: 18, 26
- `Examples/_LOWriter_FieldRefGetType.au3`: 17, 25
- `Examples/_LOWriter_FieldRefInsert.au3`: 17, 25, 33, 45
- `Examples/_LOWriter_FieldRefMarkDelete.au3`: 18, 26, 34
- `Examples/_LOWriter_FieldRefMarkGetAnchor.au3`: 17, 25, 33, 55
- `Examples/_LOWriter_FieldRefMarkSet.au3`: 18, 26, 34
- `Examples/_LOWriter_FieldRefMarksGetNames.au3`: 18, 26, 34
- `Examples/_LOWriter_FieldRefModify.au3`: 18, 26, 35, 43
- `Examples/_LOWriter_FieldSenderInsert.au3`: 17
- `Examples/_LOWriter_FieldSenderModify.au3`: 18
- `Examples/_LOWriter_FieldSetVarInsert.au3`: 25, 37
- `Examples/_LOWriter_FieldSetVarMasterFieldsGetList.au3`: 26
- `Examples/_LOWriter_FieldSetVarModify.au3`: 26
- `Examples/_LOWriter_FieldShowVarInsert.au3`: 25
- `Examples/_LOWriter_FieldShowVarModify.au3`: 26
- `Examples/_LOWriter_FieldStatCountInsert.au3`: 17, 26
- `Examples/_LOWriter_FieldStatCountModify.au3`: 18
- `Examples/_LOWriter_FieldStatTemplateInsert.au3`: 21
- `Examples/_LOWriter_FieldStatTemplateModify.au3`: 22
- `Examples/_LOWriter_FieldUpdate.au3`: 19
- `Examples/_LOWriter_FieldVarSetPageInsert.au3`: 17
- `Examples/_LOWriter_FieldVarSetPageModify.au3`: 18
- `Examples/_LOWriter_FieldVarShowPageInsert.au3`: 17
- `Examples/_LOWriter_FieldVarShowPageModify.au3`: 18
- `Examples/_LOWriter_FieldsAdvGetList.au3`: 21, 42, 55, 67, 79, 94
- `Examples/_LOWriter_FieldsDocInfoGetList.au3`: 21, 42, 55, 67, 79, 91
- `Examples/_LOWriter_FieldsGetList.au3`: 21, 42, 55, 67
- `Examples/_LOWriter_FootnoteCreateTextCursor.au3`: 17
- `Examples/_LOWriter_FootnoteDelete.au3`: 17
- `Examples/_LOWriter_FootnoteGetAnchor.au3`: 17
- `Examples/_LOWriter_FootnoteInsert.au3`: 17
- `Examples/_LOWriter_FootnoteModifyAnchor.au3`: 18
- `Examples/_LOWriter_FootnoteSettingsAutoNumber.au3`: 18
- `Examples/_LOWriter_FootnoteSettingsContinuation.au3`: 18
- `Examples/_LOWriter_FootnoteSettingsStyles.au3`: 18
- `Examples/_LOWriter_FootnotesGetList.au3`: 18
- `Examples/_LOWriter_FormatKeyExists.au3`: 54
- `Examples/_LOWriter_FormatKeysGetList.au3`: 32
- `Examples/_LOWriter_FrameCreateTextCursor.au3`: 25
- `Examples/_LOWriter_FrameStylesGetNames.au3`: 41, 80, 121
- `Examples/_LOWriter_FramesGetNames.au3`: 26
- `Examples/_LOWriter_ImagesGetNames.au3`: 27
- `Examples/_LOWriter_NumStyleCustomize.au3`: 26, 34, 42
- `Examples/_LOWriter_NumStylePosition.au3`: 27
- `Examples/_LOWriter_NumStyleSetLevel.au3`: 23, 31, 39, 47, 55, 61, 69, 77, 85, 93, 101
- `Examples/_LOWriter_NumStyleSetLevel[2].au3`: 22, 26, 30, 34, 38, 42, 46, 50, 54, 58
- `Examples/_LOWriter_NumStylesGetNames.au3`: 29, 68
- `Examples/_LOWriter_PageStylesGetNames.au3`: 29, 72
- `Examples/_LOWriter_ParStylesGetNames.au3`: 29, 64
- `Examples/_LOWriter_TableCellsGetNames.au3`: 26
- `Examples/_LOWriter_TableMargin.au3`: 35
- `Examples/_LOWriter_TablesGetNames.au3`: 34

### Insert data into the statement

- `Examples/_LOBase_FontsGetNames.au3`: 50, 54, 58, 62
- `Examples/_LOBase_FormatKeysGetList.au3`: 68, 72, 76
- `Examples/_LOBase_SQLResultColumnMetaDataQuery.au3`: 123, 127, 131, 135, 143, 147, 155, 159, 163, 167, 175, 179, 187, 191, 195, 199, 207, 211, 219, 223, 227, 231, 239, 243, 251, 255, 259, 263, 271, 275
- `Examples/_LOBase_SQLResultColumnsGetCount.au3`: 114, 118, 122, 126, 134, 138, 146, 150, 154, 158, 166, 170, 178, 182, 186, 190, 198, 202, 210, 214, 218, 222, 230, 234, 242, 246, 250, 254, 262, 266
- `Examples/_LOBase_SQLResultColumnsGetNames.au3`: 118, 122, 126, 130, 138, 142, 150, 154, 158, 162, 170, 174, 182, 186, 190, 194, 202, 206, 214, 218, 222, 226, 234, 238, 246, 250, 254, 258, 266, 270
- `Examples/_LOBase_SQLResultCursorMove.au3`: 157, 161, 165, 169, 177, 181, 189, 193, 197, 201, 209, 213, 221, 225, 229, 233, 241, 245, 253, 257, 261, 265, 273, 277, 285, 289, 293, 297, 305, 309
- `Examples/_LOBase_SQLResultCursorQuery.au3`: 127, 131, 135, 139, 147, 151, 159, 163, 167, 171, 179, 183, 191, 195, 199, 203, 211, 215, 223, 227, 231, 235, 243, 247, 255, 259, 263, 267, 275, 279
- `Examples/_LOBase_SQLResultRowModify.au3`: 200, 204, 208, 212, 220, 224, 232, 236, 240, 244, 252, 256, 264, 268, 272, 276, 284, 288, 296, 300, 304, 308, 316, 320, 328, 332, 336, 340, 348, 352
- `Examples/_LOBase_SQLResultRowQuery.au3`: 137, 141, 145, 149, 157, 161, 169, 173, 177, 181, 189, 193, 201, 205, 209, 213, 221, 225, 233, 237, 241, 245, 253, 257, 265, 269, 273, 277, 285, 289
- `Examples/_LOBase_SQLResultRowRead.au3`: 126, 130, 134, 138, 146, 150, 158, 162, 166, 170, 178, 182, 190, 194, 198, 202, 210, 214, 222, 226, 230, 234, 242, 246, 254, 258, 262, 266, 274, 278
- `Examples/_LOBase_SQLResultRowRefresh.au3`: 137, 141, 145, 149, 157, 161, 169, 173, 177, 181, 189, 193, 201, 205, 209, 213, 221, 225, 233, 237, 241, 245, 253, 257, 265, 269, 273, 277, 285, 289
- `Examples/_LOBase_SQLResultRowUpdate.au3`: 246, 250, 254, 258, 266, 270, 278, 282, 286, 290, 298, 302, 310, 314, 318, 322, 330, 334, 342, 346, 350, 354, 362, 366, 374, 378, 382, 386, 394, 398
- `Examples/_LOBase_SQLStatementCreate.au3`: 39, 43, 47, 55
- `Examples/_LOBase_SQLStatementExecuteQuery.au3`: 124, 128, 132, 140, 148, 152, 156, 164, 172, 176, 180, 188
- `Examples/_LOBase_SQLStatementExecuteUpdate.au3`: 119, 123, 127, 135, 143, 147, 151, 159, 167, 171, 175, 183
- `Examples/_LOBase_SQLStatementPreparedSetData.au3`: 39, 43, 47, 55, 63, 67, 71, 79, 87, 91, 95, 103

### Execute the statement

- `Examples/_LOBase_FontsGetNames.au3`: 66
- `Examples/_LOBase_FormatKeysGetList.au3`: 80
- `Examples/_LOBase_SQLResultColumnMetaDataQuery.au3`: 151, 183, 215, 247, 279
- `Examples/_LOBase_SQLResultColumnsGetCount.au3`: 142, 174, 206, 238, 270
- `Examples/_LOBase_SQLResultColumnsGetNames.au3`: 146, 178, 210, 242, 274
- `Examples/_LOBase_SQLResultCursorMove.au3`: 185, 217, 249, 281, 313
- `Examples/_LOBase_SQLResultCursorQuery.au3`: 155, 187, 219, 251, 283
- `Examples/_LOBase_SQLResultRowModify.au3`: 228, 260, 292, 324, 356
- `Examples/_LOBase_SQLResultRowQuery.au3`: 165, 197, 229, 261, 293
- `Examples/_LOBase_SQLResultRowRead.au3`: 154, 186, 218, 250, 282
- `Examples/_LOBase_SQLResultRowRefresh.au3`: 165, 197, 229, 261, 293
- `Examples/_LOBase_SQLResultRowUpdate.au3`: 274, 306, 338, 370, 402
- `Examples/_LOBase_SQLStatementCreate.au3`: 59
- `Examples/_LOBase_SQLStatementExecuteQuery.au3`: 144, 168, 192
- `Examples/_LOBase_SQLStatementExecuteUpdate.au3`: 139, 163, 187
- `Examples/_LOBase_SQLStatementPreparedSetData.au3`: 59, 83, 107

### Insert a Textbox

- `Examples/_LODraw_CursorCharEffect.au3`: 18
- `Examples/_LODraw_CursorCharFont.au3`: 18
- `Examples/_LODraw_CursorCharFontColor.au3`: 18
- `Examples/_LODraw_CursorCharOverLine.au3`: 18
- `Examples/_LODraw_CursorCharPosition.au3`: 18
- `Examples/_LODraw_CursorCharScaling.au3`: 18
- `Examples/_LODraw_CursorCharSpacing.au3`: 18
- `Examples/_LODraw_CursorCharStrikeOut.au3`: 18
- `Examples/_LODraw_CursorCharUnderLine.au3`: 18
- `Examples/_LODraw_CursorGetString.au3`: 18
- `Examples/_LODraw_CursorGoToRange.au3`: 17
- `Examples/_LODraw_CursorInsertString.au3`: 17
- `Examples/_LODraw_CursorIsCollapsed.au3`: 18
- `Examples/_LODraw_CursorMove.au3`: 17
- `Examples/_LODraw_CursorParAlignment.au3`: 18
- `Examples/_LODraw_CursorParIndent.au3`: 19
- `Examples/_LODraw_CursorParSpacing.au3`: 19
- `Examples/_LODraw_CursorParTabStopCreate.au3`: 18
- `Examples/_LODraw_CursorParTabStopDelete.au3`: 19
- `Examples/_LODraw_CursorParTabStopMod.au3`: 19
- `Examples/_LODraw_CursorParTabStopsGetList.au3`: 20
- `Examples/_LODraw_DocSave.au3`: 30
- `Examples/_LODraw_ShapeAreaColor.au3`: 18
- `Examples/_LODraw_ShapeAreaGradient.au3`: 43
- `Examples/_LODraw_ShapeCharEffect.au3`: 18
- `Examples/_LODraw_ShapeCharFont.au3`: 18
- `Examples/_LODraw_ShapeCharFontColor.au3`: 18
- `Examples/_LODraw_ShapeCharOverLine.au3`: 18
- `Examples/_LODraw_ShapeCharPosition.au3`: 18
- `Examples/_LODraw_ShapeCharScaling.au3`: 18
- `Examples/_LODraw_ShapeCharSpacing.au3`: 18
- `Examples/_LODraw_ShapeCharStrikeOut.au3`: 18
- `Examples/_LODraw_ShapeCharUnderLine.au3`: 18
- `Examples/_LODraw_ShapeCreateTextCursor.au3`: 19
- `Examples/_LODraw_ShapeGroupAdd.au3`: 19
- `Examples/_LODraw_ShapeGroupCreate.au3`: 18
- `Examples/_LODraw_ShapeGroupDelete.au3`: 18
- `Examples/_LODraw_ShapeGroupRemove.au3`: 20
- `Examples/_LODraw_ShapeGroupShapeGetObjByIndex.au3`: 19
- `Examples/_LODraw_ShapeGroupShapesGetCount.au3`: 19
- `Examples/_LODraw_ShapeGroupShapesGetList.au3`: 21
- `Examples/_LODraw_ShapeParAlignment.au3`: 18
- `Examples/_LODraw_ShapeParIndent.au3`: 19
- `Examples/_LODraw_ShapeParSpacing.au3`: 19
- `Examples/_LODraw_ShapeParTabStopCreate.au3`: 18
- `Examples/_LODraw_ShapeParTabStopDelete.au3`: 19
- `Examples/_LODraw_ShapeParTabStopMod.au3`: 19
- `Examples/_LODraw_ShapeParTabStopsGetList.au3`: 20
- `Examples/_LODraw_ShapePosition.au3`: 19
- `Examples/_LODraw_ShapeSize.au3`: 19
- `Examples/_LODraw_ShapeStyleCurrent.au3`: 22
- `Examples/_LODraw_ShapeTextAttrAnimation.au3`: 18
- `Examples/_LODraw_ShapeTextAttrFit.au3`: 18
- `Examples/_LODraw_ShapesGetCount.au3`: 18
- `Examples/_LODraw_ShapesGetList.au3`: 19
- `Examples/_LOImpress_ShapeGroupAdd.au3`: 23
- `Examples/_LOImpress_ShapeGroupCreate.au3`: 22
- `Examples/_LOImpress_ShapeGroupDelete.au3`: 22
- `Examples/_LOImpress_ShapeGroupRemove.au3`: 24
- `Examples/_LOImpress_ShapeGroupShapeGetObjByIndex.au3`: 23
- `Examples/_LOImpress_ShapeGroupShapesGetCount.au3`: 23
- `Examples/_LOImpress_ShapeGroupShapesGetList.au3`: 25

### Insert a Column

- `Examples/_LOCalc_FormConTableConCheckBoxData.au3`: 26
- `Examples/_LOCalc_FormConTableConCheckBoxGeneral.au3`: 27
- `Examples/_LOCalc_FormConTableConColumnAdd.au3`: 25
- `Examples/_LOCalc_FormConTableConColumnDelete.au3`: 25
- `Examples/_LOCalc_FormConTableConColumnsGetList.au3`: 27
- `Examples/_LOCalc_FormConTableConComboBoxData.au3`: 45
- `Examples/_LOCalc_FormConTableConComboBoxGeneral.au3`: 28
- `Examples/_LOCalc_FormConTableConCurrencyFieldData.au3`: 26
- `Examples/_LOCalc_FormConTableConCurrencyFieldGeneral.au3`: 27
- `Examples/_LOCalc_FormConTableConDateFieldData.au3`: 26
- `Examples/_LOCalc_FormConTableConDateFieldGeneral.au3`: 28
- `Examples/_LOCalc_FormConTableConFormattedFieldData.au3`: 26
- `Examples/_LOCalc_FormConTableConFormattedFieldGeneral.au3`: 28
- `Examples/_LOCalc_FormConTableConListBoxData.au3`: 47
- `Examples/_LOCalc_FormConTableConListBoxGeneral.au3`: 29
- `Examples/_LOCalc_FormConTableConNumericFieldData.au3`: 26
- `Examples/_LOCalc_FormConTableConNumericFieldGeneral.au3`: 27
- `Examples/_LOCalc_FormConTableConPatternFieldData.au3`: 26
- `Examples/_LOCalc_FormConTableConPatternFieldGeneral.au3`: 27
- `Examples/_LOCalc_FormConTableConTextBoxData.au3`: 26
- `Examples/_LOCalc_FormConTableConTextBoxGeneral.au3`: 27
- `Examples/_LOCalc_FormConTableConTimeFieldData.au3`: 26
- `Examples/_LOCalc_FormConTableConTimeFieldGeneral.au3`: 28
- `Examples/_LOWriter_FormConTableConCheckBoxData.au3`: 21
- `Examples/_LOWriter_FormConTableConCheckBoxGeneral.au3`: 22
- `Examples/_LOWriter_FormConTableConColumnAdd.au3`: 20
- `Examples/_LOWriter_FormConTableConColumnDelete.au3`: 20
- `Examples/_LOWriter_FormConTableConColumnsGetList.au3`: 22
- `Examples/_LOWriter_FormConTableConComboBoxData.au3`: 21
- `Examples/_LOWriter_FormConTableConComboBoxGeneral.au3`: 23
- `Examples/_LOWriter_FormConTableConCurrencyFieldData.au3`: 21
- `Examples/_LOWriter_FormConTableConCurrencyFieldGeneral.au3`: 22
- `Examples/_LOWriter_FormConTableConDateFieldData.au3`: 21
- `Examples/_LOWriter_FormConTableConDateFieldGeneral.au3`: 23
- `Examples/_LOWriter_FormConTableConFormattedFieldData.au3`: 21
- `Examples/_LOWriter_FormConTableConFormattedFieldGeneral.au3`: 23
- `Examples/_LOWriter_FormConTableConListBoxData.au3`: 23
- `Examples/_LOWriter_FormConTableConListBoxGeneral.au3`: 24
- `Examples/_LOWriter_FormConTableConNumericFieldData.au3`: 21
- `Examples/_LOWriter_FormConTableConNumericFieldGeneral.au3`: 22
- `Examples/_LOWriter_FormConTableConPatternFieldData.au3`: 21
- `Examples/_LOWriter_FormConTableConPatternFieldGeneral.au3`: 22
- `Examples/_LOWriter_FormConTableConTextBoxData.au3`: 21
- `Examples/_LOWriter_FormConTableConTextBoxGeneral.au3`: 22
- `Examples/_LOWriter_FormConTableConTimeFieldData.au3`: 21
- `Examples/_LOWriter_FormConTableConTimeFieldGeneral.au3`: 23
