VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "VarWriter"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

'@PredeclaredId
'@Folder("Sections")
'@ModuleDescription("Consolidated variable writer for HList, VList and CRF companion sheets")
'@IgnoreModule UnrecognizedAnnotation, UseMeaningfulName, HungarianNotation

Option Explicit

'@section Enumerations
'===============================================================================
'@description
'Sheet layers a variable is written to.
Public Enum VarWriterLayer
    VarWriterLayerHList = 1
    VarWriterLayerVList = 2
End Enum


'@class VarWriter
'@description
'Writes one dictionary variable onto the worksheets of a data entry. An
'HList writer reaches the main sheet, the printed companion and the CRF
'companion. On a VList there is only the main sheet. WriteVariable puts the
'label, the number format, the formula, the choices, the validation and the
'conditional formatting on the cell it resolves.
'
'ONE WRITER PER SHEET
'-------------------------------------------------------------------------------
'`SectionBuilder.Build` builds one writer per data entry sheet and hands it
'every variable of that sheet. The dictionary block, the column map, the hidden
'name store, the design format and the translated messages all cover the whole
'sheet, and the table anchor lands on the first variable handed over.
'

'@depends LinelistSpecs, LLdictionary, LLVariables, LLSheets, LLFormat,
'TranslationObject, FormulaData, Formulas, DropdownLists, LLGeo, HiddenNames,
'Checking, BetterArray, DataSheet
'@version 1.1 (2026-07-31)


Private Type TVarWriter
    layer As Long
    specs As LinelistSpecs
    wksh As Worksheet
    hn As HiddenNames
    printWksh As Worksheet
    crfWksh As Worksheet
    dropdown As DropdownLists
    customDropdown As DropdownLists
    varName As String
    cachedRange As Range
    cachedPrintRange As Range
    cachedCRFRange As Range
    cachedDict As LLdictionary
    cachedVars As LLVariables
    cachedSheets As LLSheets
    cachedFormat As LLFormat
    cachedTrans As TranslationObject
    cachedFormulaData As FormulaData
    calculatedMessage As String
    mandatoryMessage As String
    customChoiceMessage As String
    messagesLoaded As Boolean
    dataValues As Variant
    columnOffsets As Collection
    rowOfVariable As Collection
    columnCount As Long
    dataMapLoaded As Boolean
    rowValues As Variant
    rowLoaded As Boolean
    mainAnchorSet As Boolean
    printAnchorSet As Boolean
    scratchCell As Range
    hasChecks As Boolean
    variablesWritten As Long
    sealed As Boolean
End Type

Private this As TVarWriter
Private Const CLASS_NAME As String = "VarWriter"
Private Const HLIST_START_ROW As Long = 8
Private Const VLIST_START_COL As Long = 5

'What an automatic list adds to the name of the variable it collects from, so
'its table never lands on the one that variable already owns. An origin often
'carries a choice list too, and the two used to share one table: the first
'rebuild of the automatic list then wrote whatever had been typed in the column
'over the setup choices. EventLinelist rebuilds the table under this name.
Private Const LISTAUTO_SUFFIX As String = "_lauto"

'Column index the first variable of a sheet carries once `LLdictionary.Prepare`
'has numbered it. The anchor falls back on these. The first variable the writer
'is handed decides it.
Private Const HLIST_ANCHOR_INDEX As Long = 1
Private Const VLIST_ANCHOR_INDEX As Long = 4

'The problems of the sheet
Private internalChecks As Checking

'One entry per variable written. It is kept apart from internalChecks because
'the two travel elsewhere: the problems reach the __check worksheet, the
'milestones reach the run log record and the text file.
Private milestoneChecks As Checking

'@section Instantiation
'===============================================================================

'@label:create
'@sub-title Build a writer for one layer and one sheet
'@details
'The specs and the main worksheet are required. The companions and the two
'dropdown managers are optional, and only an HList writer uses the companions.
'@param layer Byte. VarWriterLayer member. Byte so the call passes on macOS.
'@param specs LinelistSpecs. Dictionary, format, translations and the rest.
'@param wksh Worksheet. The main worksheet.
'@param printWksh Optional Worksheet. The printed companion, HList only.
'@param crfWksh Optional Worksheet. The CRF companion, HList only.
'@param dropdownObj Optional DropdownLists. The dropdown manager.
'@param customDropdownObj Optional DropdownLists. The manager for choice_custom.
'@return VarWriter. The writer, sealed against further setup writes.
'@throws ProjectError.ObjectNotInitialized When specs or wksh is Nothing.
'@throws ProjectError.InvalidArgument When layer names neither VarWriterLayer member.
'@export
Public Function Create(ByVal layer As Byte, _
                       ByVal specs As LinelistSpecs, _
                       ByVal wksh As Worksheet, _
                       Optional ByVal printWksh As Worksheet = Nothing, _
                       Optional ByVal crfWksh As Worksheet = Nothing, _
                       Optional ByVal dropdownObj As DropdownLists = Nothing, _
                       Optional ByVal customDropdownObj As DropdownLists = Nothing) As VarWriter

    If specs Is Nothing Then ThrowError ProjectError.ObjectNotInitialized, "Specifications object is required"
    If wksh Is Nothing Then ThrowError ProjectError.ObjectNotInitialized, "Target worksheet is required"

    If (layer <> VarWriterLayerHList) And (layer <> VarWriterLayerVList) Then
        ThrowError ProjectError.InvalidArgument, _
                   "Layer should be VarWriterLayerHList or VarWriterLayerVList. Found: " & layer
    End If

    Dim newWriter As VarWriter
    Set newWriter = New VarWriter
    Set newWriter.InternalSpecs = specs
    Set newWriter.InternalWksh = wksh
    newWriter.InternalLayer = layer
    If Not printWksh Is Nothing Then Set newWriter.InternalPrintWksh = printWksh
    If Not crfWksh Is Nothing Then Set newWriter.InternalCRFWksh = crfWksh
    If Not dropdownObj Is Nothing Then Set newWriter.InternalDropdown = dropdownObj
    If Not customDropdownObj Is Nothing Then Set newWriter.InternalCustomDropdown = customDropdownObj
    newWriter.Seal
    Set Create = newWriter
End Function

'@section Instance Sealing
'===============================================================================

'@label:seal
'@sub-title Seal the instance against further setup writes
Public Sub Seal()
    this.sealed = True
End Sub

'@label:guard-not-sealed
'@sub-title Stop a setup-only setter once the writer is sealed
'@param propName String. The name to put in the error.
Private Sub GuardNotSealed(ByVal propName As String)
    If this.sealed Then _
        ThrowError ProjectError.SomethingWentWrong, propName & " is set at creation only"
End Sub

'@section Internal Setters
'@description The factory writes these at creation. Nothing else writes them.
'===============================================================================

'@label:internal-specs
'@prop-title Assign the linelist specifications object
Public Property Set InternalSpecs(ByVal specs As LinelistSpecs)
    GuardNotSealed "InternalSpecs"
    Set this.specs = specs
End Property

'@label:internal-wksh
'@prop-title Assign the target main worksheet
Public Property Set InternalWksh(ByVal wksh As Worksheet)
    GuardNotSealed "InternalWksh"
    Set this.wksh = wksh
    Set this.hn = HiddenNames.Create(this.wksh)
End Property

'@label:internal-layer
'@prop-title Assign the writer layer (HList or VList)
Public Property Let InternalLayer(ByVal layer As Long)
    GuardNotSealed "InternalLayer"
    this.layer = layer
End Property

'@label:internal-print-wksh
'@prop-title Assign the printed companion worksheet
Public Property Set InternalPrintWksh(ByVal wksh As Worksheet)
    GuardNotSealed "InternalPrintWksh"
    Set this.printWksh = wksh
End Property

'@label:internal-crf-wksh
'@prop-title Assign the CRF companion worksheet
Public Property Set InternalCRFWksh(ByVal wksh As Worksheet)
    GuardNotSealed "InternalCRFWksh"
    Set this.crfWksh = wksh
End Property

'@label:internal-dropdown
'@prop-title Assign the dropdown lists manager
Public Property Set InternalDropdown(ByVal dropdownObj As DropdownLists)
    GuardNotSealed "InternalDropdown"
    Set this.dropdown = dropdownObj
End Property

'@label:internal-custom-dropdown
'@prop-title Assign the custom dropdown lists manager
Public Property Set InternalCustomDropdown(ByVal dropdownObj As DropdownLists)
    GuardNotSealed "InternalCustomDropdown"
    Set this.customDropdown = dropdownObj
End Property

'@section Cached Accessors
'@description
'Each collaborator is resolved once and held. A pass-through to `this.specs` on
'every use was paid a few hundred times per sheet.
'===============================================================================

'@label:dictionary
'@prop-title Return the cached dictionary object
'@return LLdictionary. The linelist dictionary.
Private Property Get Dictionary() As LLdictionary
    If this.cachedDict Is Nothing Then
        Set this.cachedDict = this.specs.Dictionary()
    End If
    Set Dictionary = this.cachedDict
End Property

'@label:variables
'@prop-title Return the cached variables helper
'@details
'Kept for `Contains`, which the two conditional formatting routines call about
'a variable other than the one in hand. A column of the current variable goes
'through `ValueOf`.
'@return LLVariables. The variables helper object.
Private Property Get Variables() As LLVariables
    If this.cachedVars Is Nothing Then
        Set this.cachedVars = LLVariables.Create(Dictionary())
    End If
    Set Variables = this.cachedVars
End Property

'@label:sheets-object
'@prop-title Return the cached sheets helper
'@details
'Asked for the VariableAddress lookups the conditional formatting formulas
'are built from.
'@return LLSheets. The sheets helper object.
Private Property Get SheetsObject() As LLSheets
    If this.cachedSheets Is Nothing Then
        Set this.cachedSheets = LLSheets.Create(Dictionary())
    End If
    Set SheetsObject = this.cachedSheets
End Property

'@label:design-format
'@prop-title Return the design format object from specs
'@details
'Six routines here ask for it, so it is resolved once per writer.
'@return LLFormat. The design format provider.
Private Property Get DesignFormat() As LLFormat
    If this.cachedFormat Is Nothing Then
        Set this.cachedFormat = this.specs.DesignFormat()
    End If
    Set DesignFormat = this.cachedFormat
End Property

'@label:trans
'@prop-title Return the translation object from specs
'@return TranslationObject. The translation provider.
Private Property Get Trans() As TranslationObject
    If this.cachedTrans Is Nothing Then
        Set this.cachedTrans = this.specs.TransObject()
    End If
    Set Trans = this.cachedTrans
End Property

'@label:formula-data-obj
'@prop-title Return the formula data object from specs
'@details
'The lookup tables the Formulas parser reads.
'@return FormulaData. The formula data provider.
Private Property Get FormulaDataObj() As FormulaData
    If this.cachedFormulaData Is Nothing Then
        Set this.cachedFormulaData = this.specs.FormulaDataObject()
    End If
    Set FormulaDataObj = this.cachedFormulaData
End Property

'@label:ensure-messages
'@sub-title Read the three translated label messages once
'@details
'The three are constant for a whole build. `AddLabel` used to fetch all three
'per variable, twice over on an HList.
Private Sub EnsureMessages()
    Dim transObj As TranslationObject

    If this.messagesLoaded Then Exit Sub

    Set transObj = Trans()
    this.calculatedMessage = transObj.TranslatedValue("MSG_Calculated")
    this.mandatoryMessage = transObj.TranslatedValue("MSG_Mandatory")
    this.customChoiceMessage = transObj.TranslatedValue("MSG_CustomChoice")
    this.messagesLoaded = True
End Sub

'@section Dictionary Row Cache
'===============================================================================
'@description
'Read once per writer. Every `ValueOf` after that is an array read.

'@label:ensure-data-map
'@sub-title Read the dictionary block and build the two lookups
'@details
'Two crossings, the data block and the header row, give a header-to-column map
'and a name-to-row map. A repeated name keeps its first entry, the rule
'`LLVariables.HeaderColumn` and `LLVariables.RowIndex` already follow.
Private Sub EnsureDataMap()
    If this.dataMapLoaded Then Exit Sub
    RebuildDataMap
End Sub

'@label:rebuild-data-map
'@sub-title Read the dictionary block again
'@details
'Called on first use, and again on a column miss, which is how a column the
'dictionary gained after the writer was built resolves.
Private Sub RebuildDataMap()
    Dim dataSh As DataSheet
    Dim headerValues As Variant
    Dim nameOffset As Long
    Dim counter As Long
    Dim headerText As String
    Dim variableText As String

    Set dataSh = Dictionary().Data

    this.dataValues = BlockValues(dataSh.DataRange())
    headerValues = RowOfValues(dataSh.HeaderRange())

    Set this.columnOffsets = New Collection
    this.columnCount = 0
    If Not IsEmpty(headerValues) Then
        this.columnCount = UBound(headerValues)
        For counter = LBound(headerValues) To UBound(headerValues)
            headerText = CellText(headerValues(counter))
            If LenB(headerText) > 0 Then
                'A repeated header keeps its leftmost column. The duplicate key
                'is the only error Collection.Add can raise here.
                On Error Resume Next
                    this.columnOffsets.Add counter, headerText
                On Error GoTo 0
            End If
        Next counter
    End If

    Set this.rowOfVariable = New Collection
    nameOffset = ColumnOffset("variable name")

    If (nameOffset > 0) And (Not IsEmpty(this.dataValues)) Then
        For counter = LBound(this.dataValues, 1) To UBound(this.dataValues, 1)
            variableText = CellText(this.dataValues(counter, nameOffset))
            If LenB(variableText) > 0 Then
                'A repeated variable name keeps its first row.
                On Error Resume Next
                    this.rowOfVariable.Add counter, variableText
                On Error GoTo 0
            End If
        Next counter
    End If

    this.dataMapLoaded = True
    this.rowLoaded = False
End Sub

'@label:dictionary-grew-a-column
'@sub-title Test whether the dictionary is wider than the map was built from
'@details
'One property read where a rebuild reads the whole block. `AddLabel` asks every
'variable for `list auto`, and a dictionary that has not been through
'`LinelistSpecs.Prepare` carries no such column, so rebuilding on every miss
'bought a full re-read and two lookup rebuilds for an answer that was always
'empty.
'@return Boolean. True when the header row is wider than it was.
Private Function DictionaryGrewAColumn() As Boolean
    Dim dataSh As DataSheet
    Dim currentCount As Long

    Set dataSh = Dictionary().Data
    currentCount = dataSh.DataEndColumn() - dataSh.DataStartColumn() + 1

    DictionaryGrewAColumn = (currentCount > this.columnCount)
End Function

'@label:column-offset
'@sub-title Offset of a dictionary column inside a data row
'@details
'Whole string, case ignored, the way `LLVariables.HeaderColumn` matches. A
'Collection raises on a key it does not hold, and the raise is how a miss is
'read.
'@param colName String. The dictionary column header.
'@return Long. The 1-based offset, or 0 when the column is absent.
Private Function ColumnOffset(ByVal colName As String) As Long
    If this.columnOffsets Is Nothing Then Exit Function
    If LenB(colName) = 0 Then Exit Function

    On Error Resume Next
        ColumnOffset = this.columnOffsets.Item(colName)
    On Error GoTo 0
End Function

'@label:row-offset
'@sub-title Row of one variable inside the dictionary data block
'@param varName String. The variable name.
'@return Long. The 1-based row, or 0 when the variable is absent.
Private Function RowOffset(ByVal varName As String) As Long
    If this.rowOfVariable Is Nothing Then Exit Function
    If LenB(varName) = 0 Then Exit Function

    On Error Resume Next
        RowOffset = this.rowOfVariable.Item(varName)
    On Error GoTo 0
End Function

'@label:ensure-row-values
'@sub-title Hold the current variable's dictionary row in memory
Private Sub EnsureRowValues()
    Dim rowNumber As Long
    Dim counter As Long
    Dim rowLine() As Variant

    If this.rowLoaded Then Exit Sub

    EnsureDataMap

    this.rowValues = Empty
    this.rowLoaded = True

    rowNumber = RowOffset(this.varName)
    If rowNumber = 0 Then Exit Sub
    If IsEmpty(this.dataValues) Then Exit Sub

    ReDim rowLine(1 To UBound(this.dataValues, 2))
    For counter = 1 To UBound(this.dataValues, 2)
        rowLine(counter) = this.dataValues(rowNumber, counter)
    Next counter

    this.rowValues = rowLine
End Sub

'@label:block-values
'@sub-title Read a Range as a two-dimensional 1-based array
'@details
'`Range.Value` hands back a plain value for one cell and a two-dimensional
'array otherwise. This flattens both cases so callers see one shape.
'@param blockRng Range. The block to read.
'@return Variant. A 1-based two-dimensional array of cell values.
Private Function BlockValues(ByVal blockRng As Range) As Variant
    Dim singleCell() As Variant

    If blockRng Is Nothing Then Exit Function

    If blockRng.Cells.CountLarge = 1 Then
        ReDim singleCell(1 To 1, 1 To 1)
        singleCell(1, 1) = blockRng.Value
        BlockValues = singleCell
        Exit Function
    End If

    BlockValues = blockRng.Value
End Function

'@label:row-of-values
'@sub-title Read a one-row Range as a 1-based list of values
'@param rowRng Range. A single-row block.
'@return Variant. A 1-based one-dimensional array of cell values.
Private Function RowOfValues(ByVal rowRng As Range) As Variant
    Dim rawValues As Variant
    Dim flat() As Variant
    Dim counter As Long

    If rowRng Is Nothing Then Exit Function

    If rowRng.Cells.CountLarge = 1 Then
        ReDim flat(1 To 1)
        flat(1) = rowRng.Value
        RowOfValues = flat
        Exit Function
    End If

    rawValues = rowRng.Value
    ReDim flat(1 To UBound(rawValues, 2))
    For counter = 1 To UBound(rawValues, 2)
        flat(counter) = rawValues(1, counter)
    Next counter

    RowOfValues = flat
End Function

'@label:cell-text
'@sub-title Read one cell value as text
'@details
'A dictionary cell can hold an error or a Null, and `CStr` raises on both.
'Every read of the cached block goes through here.
'@param cellValue Variant. The raw cell value.
'@return String. The text, or an empty string when there is none.
Private Function CellText(ByVal cellValue As Variant) As String
    If IsError(cellValue) Then Exit Function
    If IsNull(cellValue) Then Exit Function
    If IsEmpty(cellValue) Then Exit Function
    CellText = CStr(cellValue)
End Function

'@section Value Lookup
'===============================================================================

'@label:value-of
'@prop-title Read a dictionary column value for the current variable
'@details
'Every other method reads its labels, types, formats and control values
'through here. An unknown column and an unknown variable both answer an empty
'string, which is what `LLVariables.Value` answers.
'@param colName String. The dictionary column name to look up.
'@return String. The column value for the current variable.
Public Property Get ValueOf(ByVal colName As String) As String
    Dim offset As Long

    If LenB(this.varName) = 0 Then Exit Property

    EnsureDataMap
    EnsureRowValues

    offset = ColumnOffset(colName)

    If offset = 0 Then
        'A column the dictionary gained after the map was built, as
        'LinelistSpecs.AddListAuto does. The width is measured first: a name the
        'dictionary never carried is asked for once per variable, and re-reading
        'the block for it would be paid every time.
        If Not DictionaryGrewAColumn() Then Exit Property

        RebuildDataMap
        EnsureRowValues
        offset = ColumnOffset(colName)
        If offset = 0 Then Exit Property
    End If

    If IsEmpty(this.rowValues) Then Exit Property
    If offset > UBound(this.rowValues) Then Exit Property

    ValueOf = CellText(this.rowValues(offset))
End Property

'@label:number-of
'@sub-title Read a dictionary column value as a whole number
'@details
'`column index` and `crf index` were read with a bare `CLng(ValueOf(...))` at
'eight sites, guarded at three. One rule holds now: empty or non-numeric
'answers 0, and every caller tests for 0.
'@param colName String. The dictionary column name to look up.
'@return Long. The stored number, or 0.
Private Function NumberOf(ByVal colName As String) As Long
    Dim storedText As String

    storedText = ValueOf(colName)
    If LenB(storedText) = 0 Then Exit Function
    If Not IsNumeric(storedText) Then Exit Function

    NumberOf = CLng(storedText)
End Function

'@section Cell Range Resolution
'===============================================================================

'@label:var-range
'@prop-title Resolve the main cell range for the current variable
'@details
'The `column index` of the variable against the start position of the layer. An
'HList cell sits on row HLIST_START_ROW + 1, a VList cell in column
'VLIST_START_COL. The range is held until WriteVariable clears it.
'@return Range. The main cell range, or Nothing when the index is missing.
Private Property Get VarRange() As Range
    If this.cachedRange Is Nothing Then
        Dim idx As Long
        idx = NumberOf("column index")
        If idx <= 0 Then Exit Property

        Select Case this.layer
        Case VarWriterLayerHList
            Set this.cachedRange = this.wksh.Cells(HLIST_START_ROW + 1, idx)
        Case VarWriterLayerVList
            Set this.cachedRange = this.wksh.Cells(idx, VLIST_START_COL)
        End Select
    End If
    Set VarRange = this.cachedRange
End Property

'@label:var-print-range
'@prop-title Resolve the printed companion cell range (HList only)
'@details
'The same column index as VarRange, on the printed companion. Nothing when no
'printed sheet is attached.
'@return Range. The printed companion cell range, or Nothing.
Private Property Get VarPrintRange() As Range
    If this.cachedPrintRange Is Nothing Then
        If Not this.printWksh Is Nothing Then
            Dim idx As Long
            idx = NumberOf("column index")
            If idx <= 0 Then Exit Property
            Set this.cachedPrintRange = this.printWksh.Cells(HLIST_START_ROW + 1, idx)
        End If
    End If
    Set VarPrintRange = this.cachedPrintRange
End Property

'@label:var-crf-range
'@prop-title Resolve the CRF companion cell range (HList only)
'@details
'Column 1 of the CRF companion, on the row `crf index` names. Nothing when no
'CRF sheet is attached or the index is missing.
'@return Range. The CRF companion cell range, or Nothing.
Private Property Get VarCRFRange() As Range
    If this.cachedCRFRange Is Nothing Then
        If Not this.crfWksh Is Nothing Then
            Dim crfLine As Long
            crfLine = NumberOf("crf index")

            If crfLine > 0 Then
                Set this.cachedCRFRange = this.crfWksh.Cells(crfLine, 1)
            End If
        End If
    End If
    Set VarCRFRange = this.cachedCRFRange
End Property

'@section Entry Point
'===============================================================================

'@label:write-variable
'@sub-title Write one variable to the target worksheet(s)
'@details
'Called once per variable. The name is stored, the row and the range caches are
'cleared, and the main sheet is written. An HList writer then writes the two
'companions. A variable the dictionary gives no column index is filed through
'Checking and skipped, since there is no cell to write it to.
'@param varName String. The variable name as it appears in the dictionary.
'@export
Public Sub WriteVariable(ByVal varName As String)
    this.varName = varName

    this.rowLoaded = False
    Set this.cachedRange = Nothing
    Set this.cachedPrintRange = Nothing
    Set this.cachedCRFRange = Nothing

    If VarRange() Is Nothing Then
        LogCheck "Variable " & varName & " carries no column index, so it was not written", _
                 checkingError
        Exit Sub
    End If

    WriteMainSheet

    If this.layer = VarWriterLayerHList Then
        WritePrintSheet
        WriteCRFSheet
    End If

    'The variable is on the sheet, so the milestone holds
    LogMilestone
    this.variablesWritten = this.variablesWritten + 1
End Sub

'@section Sheet Dispatch
'===============================================================================

'@label:write-main-sheet
'@sub-title Dispatch all writing steps for the main worksheet
'@details
'Label, formula, number format, choices, validation, then the conditional
'formatting the layer calls for: geo, standard and unique on an HList,
'standard alone on a VList.
Private Sub WriteMainSheet()
    AddLabel
    AddFormula
    AddType
    AddChoices

    On Error Resume Next
    AddValidation
    On Error GoTo 0

    'Each conditional formatting step gets its own suppression. Nothing here
    'carries a handler and SectionBuilder runs the sheet under On Error GoTo
    'BuildFailed, so one raise used to abandon the whole data entry sheet over
    'the formatting of a single variable. What a step cannot do it files through
    'Checking.
    If this.layer = VarWriterLayerHList Then

        On Error Resume Next
        AddGeoConditionalFormatting
        On Error GoTo 0

        On Error Resume Next
        AddConditionalFormatting
        On Error GoTo 0

        On Error Resume Next
        AddUniqueConditionalFormatting
        On Error GoTo 0
    End If

    If this.layer = VarWriterLayerVList Then
        On Error Resume Next
        AddConditionalFormatting
        On Error GoTo 0
    End If
End Sub

'@label:write-print-sheet
'@sub-title Write variable label to the printed companion sheet (HList only)
'@details
'AddLabel with usePrinted, which sends the label to the companion. A writer
'with no printed sheet does nothing.
Private Sub WritePrintSheet()
    If this.printWksh Is Nothing Then Exit Sub
    AddLabel usePrinted:=True
End Sub

'@label:write-crf-sheet
'@sub-title Write variable data to the CRF companion sheet (HList only)
'@details
'The CRF cell, then the label, the type and the choices on it. Nothing happens
'with no CRF sheet, or with no `crf index` to place the variable on.
Private Sub WriteCRFSheet()
    If this.crfWksh Is Nothing Then Exit Sub
    Dim crfRng As Range
    Set crfRng = VarCRFRange()
    If crfRng Is Nothing Then Exit Sub

    AddCRFLabel crfRng
    AddCRFType crfRng
    AddCRFChoices crfRng
End Sub

'@section Label Writing
'===============================================================================

'@label:add-label
'@sub-title Write the label, the name, the note and the header format
'@details
'The label and the sub label, the variable name, the note as a cell comment,
'the control values into hidden names, and the header format. An HList writes
'above the cell, the label two rows up and the name one row up, and also sets
'the table anchor, the geo format, the editable flag and the column hiding. A
'VList writes to the left of the cell and hides the row instead of the column.
'@param usePrinted Optional Boolean. True sends the label to the printed companion.
Private Sub AddLabel(Optional ByVal usePrinted As Boolean = False)
    Dim varMainLab As String
    Dim varName As String
    Dim varNote As String
    Dim varSubLab As String
    Dim varStatus As String
    Dim varListAutoOrigin As String
    Dim varControl As String
    Dim varIndex As Long
    Dim cellRng As Range
    Dim mainLabLength As Long
    Dim design As LLFormat
    Dim varToPrint As String
    Dim varEditLab As String

    EnsureMessages
    Set design = DesignFormat()

    varMainLab = ValueOf("main label")
    varName = ValueOf("variable name")
    varNote = ValueOf("note")
    varSubLab = ValueOf("sub label")
    varControl = ValueOf("control")
    varEditLab = ValueOf("editable label")
    varStatus = ValueOf("status")
    varListAutoOrigin = ValueOf("list auto")
    varIndex = NumberOf("column index")

    If this.layer = VarWriterLayerHList Then
        If usePrinted Then
            Set cellRng = VarPrintRange()
        Else
            Set cellRng = VarRange()
        End If
    Else
        Set cellRng = VarRange()
    End If

    If cellRng Is Nothing Then Exit Sub

    'A calculated variable and a custom choice variable say so in the sub label
    If (varControl = "formula") Or (varControl = "case_when") Or _
       (varControl = "choice_formula") Then
        varSubLab = varSubLab & Chr(10) & this.calculatedMessage
    End If

    If (varControl = "choice_custom") Then
        varSubLab = varSubLab & Chr(10) & "(" & this.customChoiceMessage & ")"
    End If

    mainLabLength = Len(varMainLab)
    If (varSubLab <> vbNullString) Then
        varMainLab = varMainLab & Chr(10) & varSubLab
    End If

    'A mandatory variable says so at the top of its note
    If varStatus = "mandatory" Then varNote = this.mandatoryMessage & Chr(10) & varNote

    '--- HList ---
    If this.layer = VarWriterLayerHList Then
        'The first variable handed over carries the table anchor. The canonical
        'column index stays as a fallback, so a writer given the variables out
        'of order still leaves the anchor on the right cell.
        If Not usePrinted Then
            If (Not this.mainAnchorSet) Or (varIndex = HLIST_ANCHOR_INDEX) Then
                cellRng.Offset(-1).Name = ValueOf("table name") & "_START"
                this.mainAnchorSet = True
            End If
        Else
            If (Not this.printAnchorSet) Or (varIndex = HLIST_ANCHOR_INDEX) Then
                cellRng.Offset(-1).Name = ValueOf("table name") & "_PRINTSTART"
                this.printAnchorSet = True
            End If
        End If

        If (varControl <> "choice_custom") Or usePrinted Then
            cellRng.Offset(-2).Value = varMainLab
            design.ApplyFormat cellRng.Offset(-2).Characters(Start:=1, Length:=mainLabLength), _
                scope:=HListMainLab
            design.ApplyFormat cellRng.Offset(-2).Characters(Start:=mainLabLength + 1), _
                scope:=HListSublab
        End If

        cellRng.Offset(-1).Value = varName
        If Not usePrinted Then cellRng.Offset(-2).Name = varName

        'Cleared first: Excel raises 1004 on AddComment when the cell already
        'carries a comment, and a rebuild reaches this twice.
        If varNote <> vbNullString And (Not usePrinted) Then
            cellRng.Offset(-2).ClearComments
            cellRng.Offset(-2).AddComment
            cellRng.Offset(-2).Comment.Text Text:=varNote
            cellRng.Offset(-2).Comment.Visible = False
        End If

        'The control values a running linelist reads back
        this.hn.EnsureName varName & " -- " & "control", varControl, HiddenNameTypeString
        this.hn.EnsureName varName & " -- " & "listauto", varListAutoOrigin, HiddenNameTypeString
        this.hn.EnsureName varName & " -- " & "address", cellRng.Address, HiddenNameTypeString

        'EventLinelist reads this to know the sheet carries an automatic list
        If varListAutoOrigin <> vbNullString Then
            this.hn.EnsureName "has_listauto", "yes", HiddenNameTypeString
        End If

        'A geo column takes its own header and cell format
        If (InStr(1, varControl, "geo") > 0) Or (varControl = "hf") Or _
            (InStr(1, varName, "pcode_adm") > 0) Then
            design.ApplyFormat cellRng.Offset(-2), scope:=HListGeoHeader
            design.ApplyFormat cellRng, scope:=HListGeo
        End If

        'An editable label is tagged and its header left unlocked
        If ((varEditLab = "yes") Or (varControl = "custom")) Then
            this.hn.EnsureName varName & " -- " & "editable", "yes", HiddenNameTypeString
            cellRng.Offset(-2).Locked = False
        End If

        varToPrint = ValueOf("register book")
        If ((varStatus = "hidden") Or (varStatus = "optional, hidden")) And _
           (Not usePrinted) And (cellRng.Column > 1) Then
            cellRng.EntireColumn.Hidden = True
        ElseIf (usePrinted And (varToPrint = "hidden" Or varStatus = "hidden" _
                                Or NeverPrinted(varControl))) Then
            cellRng.EntireColumn.Hidden = True
        ElseIf (usePrinted And (varToPrint = "print, vertical header")) Then
            cellRng.Offset(-2).Orientation = 90
            cellRng.Offset(-2).EntireColumn.AutoFit
        End If

        design.ApplyFormat cellRng.Offset(-2), scope:=HListSimpleHeaderCell
        cellRng.Locked = False

    '--- VList ---
    Else
        'The table anchor, on the same rule as the HList branch above
        If (Not this.mainAnchorSet) Or (varIndex = VLIST_ANCHOR_INDEX) Then
            cellRng.Name = ValueOf("table name") & "_START"
            this.mainAnchorSet = True
        End If

        cellRng.Offset(, -1).Value = varMainLab

        If varControl <> "choice_custom" Then
            design.ApplyFormat cellRng.Offset(, -1).Characters(Start:=1, Length:=mainLabLength), _
                scope:=VListMainLab
            design.ApplyFormat cellRng.Offset(, -1).Characters(Start:=mainLabLength + 1), _
                scope:=VListSublab
        End If

        this.hn.EnsureName varName & " -- " & "address", cellRng.Address, HiddenNameTypeString
        cellRng.Name = varName

        If varNote <> vbNullString Then
            cellRng.ClearComments
            cellRng.AddComment
            cellRng.Comment.Text Text:=varNote
            cellRng.Comment.Visible = False
        End If

        If (varStatus = "hidden") Or (varStatus = "optional, hidden") Then
            cellRng.EntireRow.Hidden = True
        End If

        If ((varEditLab = "yes") Or (varControl = "custom")) Then
            this.hn.EnsureName varName & " -- " & "editable", "yes", HiddenNameTypeString
            cellRng.Offset(, -1).Locked = False
        End If

        cellRng.Locked = False
        cellRng.Offset(, -2).Locked = True
        cellRng.Offset(, -3).Locked = True

    End If
End Sub

'@section Type Formatting
'===============================================================================

'@label:add-type
'@sub-title Apply Excel number format based on variable type and format
'@details
'The `variable type` and `variable format` columns decide the NumberFormat of
'the cell. round, percentage, euros and dollars are built in, and anything else
'goes over as a format string. A numeric variable whose format reads `text`
'keeps the format it has: Excel refuses an empty NumberFormat, and nothing in
'WriteMainSheet suppresses this method, so assigning one used to stop the sheet.
Private Sub AddType()
    Dim varTypes As String
    Dim varFormat As String
    Dim cellRng As Range
    Dim nbDecimals As Integer
    Dim zerosDecimals As String
    Dim formatText As String

    Set cellRng = VarRange()
    If cellRng Is Nothing Then Exit Sub

    varTypes = LCase(Trim$(ValueOf("variable type")))
    varFormat = LCase(Trim$(ValueOf("variable format")))
    nbDecimals = 1

    Select Case varTypes

    Case "text"
        cellRng.NumberFormat = "@"

    Case "date"
        cellRng.NumberFormat = "d-mmm-yyyy"
        On Error Resume Next
        If varFormat <> vbNullString Then cellRng.NumberFormat = varFormat
        On Error GoTo 0

    Case "decimal", "integer"
        If varFormat = vbNullString Then
            formatText = IIf(varTypes = "decimal", "#,##0.00;-#,##0.00;0.00;@", "###0;-###0;0;@")
        ElseIf varFormat = "integer" Then
            formatText = "###0;-###0;0;@"
        ElseIf varFormat = "round0" Then
            formatText = "#,##0;-#,##0;0;@"
        ElseIf varFormat = "percentage0" Then
            formatText = "0%"
        ElseIf (InStr(1, varFormat, "round") > 0) Then
            On Error Resume Next
            nbDecimals = CInt(Replace(varFormat, "round", vbNullString))
            On Error GoTo 0
            zerosDecimals = String(nbDecimals, "0")
            formatText = "#,###0." & zerosDecimals & ";-#,###0." & zerosDecimals & ";0." & zerosDecimals & ";@"
        ElseIf (InStr(1, varFormat, "percentage") > 0) Then
            On Error Resume Next
            nbDecimals = CInt(Replace(varFormat, "percentage", vbNullString))
            On Error GoTo 0
            zerosDecimals = String(nbDecimals, "0")
            formatText = "0." & zerosDecimals & "%"
        ElseIf varFormat = "euros" Then
            'ChrW reads 8364 as a code point on every machine. Chr is documented
            'for 0 to 255 and reads a byte position in the machine's codepage.
            formatText = "#,##0.00 [$" & ChrW$(8364) & "-x-euro1];-#,##0.00 [$" & ChrW$(8364) & _
                         "-x-euro1];0.00 [$" & ChrW$(8364) & "-x-euro1];@"
        ElseIf varFormat = "dollars" Then
            formatText = "[$$-en-US] #,##0.00;[$$-en-US] -#,##0.00;[$$-en-US] 0.00;@"
        ElseIf varFormat <> "text" Then
            formatText = "custom"
        End If

        If formatText = vbNullString Then Exit Sub

        If formatText <> "custom" Then
            cellRng.NumberFormat = formatText
        Else
            On Error Resume Next
            cellRng.NumberFormat = varFormat
            On Error GoTo 0
        End If

    End Select
End Sub

'@section Formula Application
'===============================================================================

'@label:add-formula
'@sub-title Parse and apply a formula to the variable cell
'@details
'The `control details` of a formula, case_when or choice_formula variable goes
'through the Formulas parser and the result goes into the cell.
'
'A formula the parser rejects leaves the cell alone, and the reason is filed
'through Checking. The styling and the lock sit under the same guard, so a cell
'that looks read-only is read-only. The styling used to go on whatever the
'parser answered, over a cell `AddLabel` had already unlocked, and users typed
'into greyed calculated cells and exported what they typed.
Private Sub AddFormula()
    Dim varForm As String
    Dim excelForm As String
    Dim cellRng As Range
    Dim varFormData As FormulaData
    Dim dict As LLdictionary
    Dim varFormObject As Formulas
    Dim design As LLFormat
    Dim varControl As String

    varControl = ValueOf("control")
    If (varControl <> "formula") And (varControl <> "case_when") And _
       (varControl <> "choice_formula") Then Exit Sub

    Set cellRng = VarRange()
    If cellRng Is Nothing Then Exit Sub

    Set dict = Dictionary()
    Set varFormData = FormulaDataObj()
    Set design = DesignFormat()
    varForm = ValueOf("control details")

    Set varFormObject = Formulas.Create(dict, varFormData, varForm)

    If varFormObject.Valid(formulaType:="linelist") Then
        excelForm = varFormObject.ParsedLinelistFormula()
        If FailedFormula(excelForm) Then
            excelForm = Chr(34) & "##== formula parsing failed :( ==##" & Chr(34)
        End If
        cellRng.formula = "= " & excelForm
        cellRng.Locked = True

        design.ApplyFormat cellRng, scope:=HListCalculatedFormulaCell
        If this.layer = VarWriterLayerHList Then
            design.ApplyFormat cellRng.Offset(-2), scope:=HListCalculatedFormulaHeader
        End If
    Else
        LogCheck "The formula of variable " & this.varName & " was rejected: " & varForm, _
                 checkingError
    End If

    If varFormObject.HasChecking Then
        HarvestCollaboratorCheckings varFormObject.CheckingValues
    End If
End Sub

'@label:never-printed
'@sub-title Whether a control has nothing to give on a printed sheet
'@details
'A calculated column reads cells nobody fills in on paper, and an automatic
'list only holds values typed somewhere else. Neither belongs on a register
'book, whatever `register book` says. The same four names decide the CRF:
'LLdictionary.AddVisibility writes `always hidden` into `crf status` for them,
'and ShowHide.IsLockedStatus keeps them hidden in a running linelist. Change
'the three lists together.
'@param controlValue String. The `control` column of the variable.
'@return Boolean. True when the column is hidden on a printed sheet.
Private Function NeverPrinted(ByVal controlValue As String) As Boolean
    Select Case controlValue
        Case "formula", "choice_formula", "case_when", "list_auto"
            NeverPrinted = True
    End Select
End Function

'@section Choice Setup
'===============================================================================

'@label:add-choices
'@sub-title Set up dropdown validation for choice, list, and geo variables
'@details
'choice_manual, choice_multiple, choice_custom, list_auto and geo1. Each one
'collects its categories, registers them with a dropdown manager and takes the
'validation on the cell. choice_custom also links the label cell to the
'dropdown sheet and back. geo1 fills admin1 and opens admin2 to admin4 empty
'for the cascade to fill.
'
'Both managers are optional at creation. A writer without the one a control
'needs files a checking and the variable goes without its dropdown, and a geo
'variable in a linelist with no geography goes the same way.
Private Sub AddChoices()
    Dim varControl As String
    Dim dropName As String
    Dim varAlert As String
    Dim varMessage As String
    Dim cat As BetterArray
    Dim drop As DropdownLists
    Dim cellRng As Range
    Dim geo As LLGeo
    Dim varMainLab As String
    Dim varSubLab As String
    Dim sh As Worksheet
    Dim labRng As Range
    Dim targetAddress As String
    Dim mainLabLength As Long
    Dim design As LLFormat

    varControl = ValueOf("control")

    'A control can carry its argument in brackets, as in choice_manual(list).
    'The bracket is tested first because VBA answers Split(vbNullString, "(")
    'with a zero-length array, and element 0 of that raises. A variable with no
    'control at all is the common case here.
    If InStr(1, varControl, "(") > 0 Then varControl = Split(varControl, "(")(0)

    If this.layer = VarWriterLayerHList Then
        If (varControl <> "choice_manual") And (varControl <> "list_auto") And _
           (varControl <> "geo1") And (varControl <> "choice_custom") And _
           (varControl <> "choice_multiple") Then Exit Sub
    Else
        'A VList carries no list_auto and no geo1
        If (varControl <> "choice_manual") And _
           (varControl <> "choice_custom") And (varControl <> "choice_multiple") Then Exit Sub
    End If

    Set cellRng = VarRange()
    If cellRng Is Nothing Then Exit Sub
    Set sh = cellRng.Parent

    If varControl = "choice_custom" Then
        Set drop = this.customDropdown
    Else
        Set drop = this.dropdown
    End If

    If drop Is Nothing Then
        LogCheck "Variable " & this.varName & " is a " & varControl & _
                 " and the writer was given no dropdown manager for it, so it has no dropdown", _
                 checkingError
        Exit Sub
    End If

    varAlert = ValueOf("alert")
    varMessage = ValueOf("message")

    Select Case varControl

    Case "choice_manual", "choice_multiple"
        dropName = this.varName
        Set cat = this.specs.Categories(dropName)
        drop.Add cat, dropName

    Case "choice_custom"
        EnsureMessages
        Set design = DesignFormat()
        varSubLab = ValueOf("sub label")
        varMainLab = ValueOf("main label")
        mainLabLength = Len(varMainLab)

        dropName = this.varName
        Set cat = this.specs.Categories(dropName)
        If cat.Length = 0 Then cat.Push vbNullString, vbNullString

        drop.Add cat, dropName, addLabel:=True, counterPrefix:=this.customChoiceMessage

        Set labRng = drop.LabelRange(dropName)
        targetAddress = "'" & labRng.Parent.Name & "'" & "!" & labRng.Address

        Dim anchorRng As Range
        If this.layer = VarWriterLayerHList Then
            Set anchorRng = cellRng.Offset(-2)
        Else
            Set anchorRng = cellRng.Offset(, -1)
        End If

        sh.Hyperlinks.Add _
            Anchor:=anchorRng, _
            Address:="", _
            SubAddress:=targetAddress, _
            TextToDisplay:=""

        anchorRng.Font.UnderLine = xlUnderlineStyleNone

        'The counter the manager wrote goes into the sub label
        varSubLab = varSubLab & Chr(10) & "(" & labRng.Value & ")"
        varMainLab = varMainLab & Chr(10) & varSubLab

        anchorRng.Value = varMainLab

        'The label was rewritten, so the character formats go back on
        If this.layer = VarWriterLayerHList Then
            design.ApplyFormat anchorRng.Characters(Start:=1, Length:=mainLabLength), _
                scope:=HListMainLab
            design.ApplyFormat anchorRng.Characters(Start:=mainLabLength + 1), _
                scope:=HListSublab
        Else
            design.ApplyFormat anchorRng.Characters(Start:=1, Length:=mainLabLength), _
                scope:=VListMainLab
            design.ApplyFormat anchorRng.Characters(Start:=mainLabLength + 1), _
                scope:=VListSublab
        End If

        drop.AddReturnLink listName:=dropName, returnRng:=anchorRng

    Case "list_auto"
        'HList only. `control details` names the origin, the variable whose
        'entered values this list collects. The table takes the origin's name
        'and the suffix, so an origin carrying a choice list of its own keeps
        'it. The table opens empty and fills at run time from what is entered
        'under the origin.
        dropName = ValueOf("control details") & LISTAUTO_SUFFIX
        Set cat = New BetterArray
        cat.Push ""
        drop.Add cat, dropName

    Case "geo1"
        'HList only
        dropName = "admin1"

        'Geography is optional, and GeoObject raises when the designer carries
        'none. The suppression covers the lookup alone.
        On Error Resume Next
            Set geo = this.specs.GeoObject()
        On Error GoTo 0

        If geo Is Nothing Then
            LogCheck "Variable " & this.varName & " is a geo variable and the linelist has " & _
                     "no geography, so its dropdowns were skipped", checkingError
            Exit Sub
        End If

        Set cat = geo.GeoLevel(LevelAdmin1)
        drop.Add cat, "admin1"
        cat.Clear
        cat.Push ""

        drop.Add cat, "admin2"
        drop.SetValidation cellRng:=cellRng.Offset(, 1), listName:="admin2", _
            alertType:=varAlert, message:=varMessage

        drop.Add cat, "admin3"
        drop.SetValidation cellRng:=cellRng.Offset(, 2), listName:="admin3", _
            alertType:=varAlert, message:=varMessage

        drop.Add cat, "admin4"
        drop.SetValidation cellRng:=cellRng.Offset(, 3), listName:="admin4", _
            alertType:=varAlert, message:=varMessage
    End Select

    drop.SetValidation cellRng:=cellRng, listName:=dropName, _
                       alertType:=varAlert, message:=varMessage, _
                       showError:=(varControl <> "choice_multiple")
End Sub

'@section Data Validation
'===============================================================================

'@label:add-validation
'@sub-title Add min/max data validation to the variable cell
'@details
'`min` and `max` go through ExcelFormula and come back as a whole number, a
'date or a decimal bound. The OS-local form is added first and the standard
'form after it: Validation.Add raises on a range that already carries one, so
'whichever lands first stays. A text variable is skipped.
Private Sub AddValidation()
    Dim varMin As String
    Dim varMax As String
    Dim varMessage As String
    Dim varAlert As String
    Dim varTypes As String
    Dim validationTypes As Long
    Dim validationAlerts As Long
    Dim excelForm As Variant
    Dim excelOSForm As Variant
    Dim excelForm2 As Variant
    Dim excelOSForm2 As Variant
    Dim cellRng As Range

    varTypes = ValueOf("variable type")
    varMin = ValueOf("min")
    varMax = ValueOf("max")
    varAlert = ValueOf("alert")
    varMessage = ValueOf("message")

    If (varMin = vbNullString And varMax = vbNullString) Or (varTypes = "text") Then Exit Sub

    Set cellRng = VarRange()
    If cellRng Is Nothing Then Exit Sub

    With cellRng.Validation
        .Delete

        validationTypes = Switch(varTypes = "integer", xlValidateWholeNumber, _
                                 varTypes = "date", xlValidateDate, _
                                 varTypes = "decimal", xlValidateDecimal)

        validationAlerts = Switch(varAlert = "error", xlValidAlertStop, _
                                  varAlert = "warning", xlValidAlertWarning, _
                                  True, xlValidAlertInformation)

        If (varMin <> vbNullString) And (varMax = vbNullString) Then
            excelForm = ExcelFormula(varMin, validationTypes)
            excelOSForm = ExcelFormula(varMin, validationTypes, useOS:=True)
            If IsEmpty(excelForm) Then Exit Sub

            On Error Resume Next
            .Add Type:=validationTypes, AlertStyle:=validationAlerts, _
                 Operator:=xlGreaterEqual, Formula1:=excelOSForm
            .Add Type:=validationTypes, AlertStyle:=validationAlerts, _
                 Operator:=xlGreaterEqual, Formula1:=excelForm
            On Error GoTo 0

        ElseIf (varMin = vbNullString) And (varMax <> vbNullString) Then
            excelForm = ExcelFormula(varMax, validationTypes)
            excelOSForm = ExcelFormula(varMax, validationTypes, useOS:=True)
            If IsEmpty(excelForm) Then Exit Sub

            On Error Resume Next
            .Add Type:=validationTypes, AlertStyle:=validationAlerts, _
                 Operator:=xlLessEqual, Formula1:=excelOSForm
            .Add Type:=validationTypes, AlertStyle:=validationAlerts, _
                 Operator:=xlLessEqual, Formula1:=excelForm
            On Error GoTo 0

        ElseIf (varMin <> vbNullString) And (varMax <> vbNullString) Then
            excelForm = ExcelFormula(varMin, validationTypes)
            excelOSForm = ExcelFormula(varMin, validationTypes, useOS:=True)
            excelForm2 = ExcelFormula(varMax, validationTypes)
            excelOSForm2 = ExcelFormula(varMax, validationTypes, useOS:=True)

            If IsEmpty(excelForm) Or IsEmpty(excelForm2) Then Exit Sub

            On Error Resume Next
            .Add Type:=validationTypes, AlertStyle:=validationAlerts, _
                 Operator:=xlBetween, _
                 Formula1:=excelOSForm, Formula2:=excelOSForm2
            .Add Type:=validationTypes, AlertStyle:=validationAlerts, _
                 Operator:=xlBetween, _
                 Formula1:=excelForm, Formula2:=excelForm2
            On Error GoTo 0
        End If

        .IgnoreBlank = True
        .InCellDropdown = True
        .InputTitle = vbNullString
        .errorTitle = vbNullString
        .InputMessage = vbNullString
        .errorMessage = varMessage
        .ShowInput = True
        .ShowError = True
    End With
End Sub

'@section Conditional Formatting
'===============================================================================

'@label:add-conditional-formatting
'@sub-title Add expression-based conditional formatting
'@details
'`formatting condition` names a variable, and the cell takes an expression
'condition that fires when that variable reads 1. The colours, the bold and the
'italic are copied off the `formatting values` cell of the dictionary.
Private Sub AddConditionalFormatting()
    Dim varValid As String
    Dim cellRng As Range
    Dim formatRng As Range
    Dim varObject As LLVariables
    Dim shObj As LLSheets
    Dim condAdd As String
    Dim condForm As String
    Dim OScondForm As String

    varValid = ValueOf("formatting condition")
    Set varObject = Variables()

    If (varValid = vbNullString) Then Exit Sub
    If Not varObject.Contains(varValid) Then Exit Sub

    Set cellRng = VarRange()
    If cellRng Is Nothing Then Exit Sub

    Set formatRng = varObject.CellRange(colName:="formatting values", _
                                         varName:=this.varName)
    Set shObj = SheetsObject()
    condAdd = shObj.VariableAddress(varValid, this.wksh.Name)

    condForm = "(" & condAdd & "= 1)"
    OScondForm = OSFormula(condForm)

    If Not AddOneCondition(cellRng, OScondForm, "=" & condForm) Then Exit Sub

    With cellRng.FormatConditions(cellRng.FormatConditions.Count)
        .Interior.Color = formatRng.Interior.Color
        .Font.Color = formatRng.Font.Color
        .Font.Bold = formatRng.Font.Bold
        .Font.Italic = formatRng.Font.Italic
        .SetFirstPriority
        .StopIfTrue = True
    End With
End Sub

'@label:add-unique-conditional-formatting
'@sub-title Add unique/duplicate conditional formatting (HList only)
'@details
'`unique` set to yes turns a repeated entry red, which is what a patient ID
'column asks for.
Private Sub AddUniqueConditionalFormatting()
    Dim varUnique As String
    Dim cellRng As Range

    varUnique = ValueOf("unique")
    If (varUnique <> "yes") Then Exit Sub

    Set cellRng = VarRange()
    If cellRng Is Nothing Then Exit Sub

    cellRng.FormatConditions.AddUniqueValues
    With cellRng.FormatConditions(cellRng.FormatConditions.Count)
        .DupeUnique = xlDuplicate
        .Interior.Color = vbRed
    End With
End Sub

'@label:add-geo-conditional-formatting
'@sub-title Add geo pcode conditional formatting (HList only)
'@details
'A geo cell takes a warm tint when a place has been typed into it and the
'matching pcode came back empty. That is what a failed lookup looks like.
Private Sub AddGeoConditionalFormatting()
    Dim varValid As String
    Dim cellRng As Range
    Dim varObject As LLVariables
    Dim shObj As LLSheets
    Dim condAdd As String
    Dim varControl As String
    Dim actAdd As String
    Dim condForm As String
    Dim OScondForm As String

    varControl = ValueOf("control")
    'Only the geo1 to geo4 columns take it
    If Not (InStr(1, varControl, "geo") = 1) Then Exit Sub

    varValid = "pcode" & "_" & this.varName
    Set varObject = Variables()
    If Not varObject.Contains(varValid) Then Exit Sub

    Set cellRng = VarRange()
    If cellRng Is Nothing Then Exit Sub

    Set shObj = SheetsObject()
    condAdd = shObj.VariableAddress(varValid, this.wksh.Name)
    actAdd = shObj.VariableAddress(this.varName, this.wksh.Name)

    condForm = "AND(" & condAdd & "= " & Chr(34) & Chr(34) & "," & actAdd & "<>" & Chr(34) & Chr(34) & ")"
    OScondForm = OSFormula(condForm)

    If Not AddOneCondition(cellRng, OScondForm, "=" & condForm) Then Exit Sub

    With cellRng.FormatConditions(cellRng.FormatConditions.Count)
        .Interior.Color = RGB(247, 241, 232)
        .SetFirstPriority
        .StopIfTrue = True
    End With
End Sub

'@label:add-one-condition
'@sub-title Give a cell one expression format condition
'@details
'The OS-local formula goes first, and the standard one only runs when the count
'did not move.
'
'`FormatConditions.Add` appends whatever it is handed. The two calls this
'replaces therefore left two conditions on every cell that took both formulas,
'and only the second got a colour, `SetFirstPriority` and `StopIfTrue`. The bare
'one then travelled down the ListObject column as rows were added and into every
'export. `Validation.Add` raises instead of appending, which is why
'`AddValidation` keeps the two-call shape.
'@param cellRng Range. The cell to give the condition to.
'@param osFormula String. The OS-local formula, tried first.
'@param standardFormula String. The standard formula, tried if the first did not take.
'@return Boolean. True when the cell carries a new condition.
Private Function AddOneCondition(ByVal cellRng As Range, _
                                 ByVal osFormula As String, _
                                 ByVal standardFormula As String) As Boolean
    Dim conditionsBefore As Long

    conditionsBefore = cellRng.FormatConditions.Count

    On Error Resume Next
        cellRng.FormatConditions.Add Type:=xlExpression, Formula1:=osFormula
    On Error GoTo 0

    If cellRng.FormatConditions.Count = conditionsBefore Then
        On Error Resume Next
            cellRng.FormatConditions.Add Type:=xlExpression, Formula1:=standardFormula
        On Error GoTo 0
    End If

    AddOneCondition = (cellRng.FormatConditions.Count > conditionsBefore)

    If Not AddOneCondition Then
        LogCheck "Neither conditional formatting formula was accepted for variable " & _
                 this.varName, checkingWarning
    End If
End Function

'@section CRF Companion
'===============================================================================

'@label:add-crf-label
'@sub-title Write CRF label for the current variable
'@details
'The label and the sub label on the CRF row, each with its own character
'format. A calculated or hidden variable has its row hidden. Row 6 is the first
'one, and it carries the table anchor.
'@param crfRng Range. The target cell on the CRF companion worksheet.
Private Sub AddCRFLabel(ByVal crfRng As Range)
    Dim design As LLFormat
    Dim varMainLab As String
    Dim varSubLab As String
    Dim varControl As String
    Dim varStatus As String
    Dim mainLabLength As Long
    Dim hiddenRow As Boolean
    Dim tabName As String
    Dim crfLine As Long

    Set design = DesignFormat()

    varMainLab = ValueOf("main label")
    varSubLab = ValueOf("sub label")
    varControl = ValueOf("control")
    varStatus = ValueOf("status")
    tabName = ValueOf("table name")
    crfLine = NumberOf("crf index")

    If crfLine = 6 Then crfRng.Name = tabName & "_CRFSTART"

    mainLabLength = Len(varMainLab)
    If (varSubLab <> vbNullString) Then
        varMainLab = varMainLab & Chr(10) & varSubLab
    End If

    crfRng.Value = varMainLab
    design.ApplyFormat crfRng.Characters(Start:=1, Length:=mainLabLength), scope:=HListMainLab
    design.ApplyFormat crfRng.Characters(Start:=mainLabLength + 1), scope:=HListSublab

    hiddenRow = (varStatus = "hidden" Or varStatus = "optional, hidden") Or _
                (varControl = "formula" Or varControl = "choice_formula" Or _
                 varControl = "case_when")
    crfRng.EntireRow.Hidden = hiddenRow
End Sub

'@label:add-crf-type
'@sub-title Apply CRF-specific type formatting
'@details
'The type and the format pick a CRF scope, and the scope formats the cell. A
'choice_manual variable is left to AddCRFChoices.
'@param crfRng Range. The target cell on the CRF companion worksheet.
Private Sub AddCRFType(ByVal crfRng As Range)
    Dim varTypes As String
    Dim varFormat As String
    Dim varControl As String
    Dim scope As Long
    Dim nbDecimals As Integer
    Dim design As LLFormat

    Set design = DesignFormat()

    varTypes = LCase(ValueOf("variable type"))
    varFormat = Trim$(LCase(ValueOf("variable format")))
    varControl = ValueOf("control")
    nbDecimals = 0

    If (varControl = "choice_manual") Then Exit Sub

    Select Case varTypes

    Case "text"
        scope = CRFText

    Case "date"
        scope = IIf(varFormat = vbNullString, CRFDate, CRFFormatCustom)

    Case "decimal", "integer"
        If (varFormat = vbNullString) Then
            scope = IIf(varTypes = "decimal", CRFDecimal, CRFInteger)
        ElseIf (varFormat = "integer") Or (varFormat = "round0") Then
            scope = CRFInteger
        ElseIf (varFormat = "percentage0") Then
            scope = CRFPercentage
        ElseIf (InStr(1, varFormat, "round") > 0) Then
            On Error Resume Next
            nbDecimals = CInt(Replace(varFormat, "round", vbNullString))
            On Error GoTo 0
            scope = CRFDecimal
        ElseIf (InStr(1, varFormat, "percentage") > 0) Then
            On Error Resume Next
            nbDecimals = CInt(Replace(varFormat, "percentage", vbNullString))
            On Error GoTo 0
            scope = CRFPercentage
        Else
            scope = CRFFormatCustom
        End If
    End Select

    design.ApplyFormat crfRng, scope:=CByte(scope), nbDecimals:=nbDecimals
End Sub

'@label:add-crf-choices
'@sub-title Write CRF choice headers and value cells
'@details
'A choice_manual variable gets one value cell per category, every second
'column. The short labels go in above them as headers when `crf choices` reads
'yes.
'@param crfRng Range. The target cell on the CRF companion worksheet.
Private Sub AddCRFChoices(ByVal crfRng As Range)
    Dim choiceHeader As String
    Dim cat As BetterArray
    Dim cellRng As Range
    Dim counter As Long
    Dim varControl As String
    Dim design As LLFormat

    varControl = ValueOf("control")
    If (varControl <> "choice_manual") Then Exit Sub

    Set design = DesignFormat()
    Set cat = this.specs.Categories(this.varName, useShortlabels:=True)
    cat.LowerBound = 1
    If cat.Length = 0 Then Exit Sub

    choiceHeader = ValueOf("crf choices")

    If (choiceHeader = "yes") Then
        Set cellRng = crfRng.Offset(-2, 1)
        For counter = 1 To cat.Length
            cellRng.Value = cat.Item(counter)
            design.ApplyFormat cellRng, scope:=CRFChoiceHeader
            Set cellRng = cellRng.Offset(, 2)
        Next
    End If

    Set cellRng = crfRng.Offset(, 1)
    For counter = 1 To cat.Length
        design.ApplyFormat cellRng, scope:=CRFChoiceValues
        Set cellRng = cellRng.Offset(, 2)
    Next
End Sub

'@section Formula Helpers
'===============================================================================

'@label:scratch-range
'@prop-title The cell a formula is tried on
'@details
'`FailedFormula` and `OSFormula` both need a cell to write a formula into and
'read back. A1 of the target sheet, and both put back what they found.
'
'WHY A1 AND NOT A CELL OUT OF THE WAY
'-------------------------------------------------------------------------------
'A far cell looks safer and it is not. Writing to the last column stretches the
'used range across all 16,384 columns, and every `EntireColumn`, every merge and
'every full-column read then works over that range. A build that took a minute
'did not finish in nine. The cost is Excel's bookkeeping, so it never shows up
'in the code that pays it.
'
'What was wrong with A1 was `FailedFormula` reaching it with `.Clear`, which
'takes the formatting with the contents. Both helpers save the formula now.
'@return Range. The scratch cell.
Private Property Get ScratchRange() As Range
    If this.scratchCell Is Nothing Then
        Set this.scratchCell = this.wksh.Cells(1, 1)
    End If
    Set ScratchRange = this.scratchCell
End Property

'@label:failed-formula
'@sub-title Test if a formula fails when applied to a cell
'@details
'The formula goes into the scratch cell. An assignment that raises means Excel
'will not take the formula. The previous formula and the alert setting go back
'whatever happened.
'@param frmName String. The formula to test, with no leading equals sign.
'@return Boolean. True when the formula raised.
Private Function FailedFormula(ByVal frmName As String) As Boolean
    Dim scratchRng As Range
    Dim prevAlert As Boolean
    Dim prevForm As String
    Dim didFail As Boolean

    Set scratchRng = ScratchRange()
    prevAlert = Application.DisplayAlerts
    prevForm = scratchRng.formula

    Application.DisplayAlerts = False

    On Error GoTo TestFailed
    scratchRng.formula = "= " & frmName
    On Error GoTo 0

CleanUpTest:
    'The cleanup has its own suppression and is reached by Resume, so a second
    'failure here cannot end the call.
    On Error Resume Next
        scratchRng.formula = prevForm
        Application.DisplayAlerts = prevAlert
    On Error GoTo 0

    FailedFormula = didFail
    Exit Function

TestFailed:
    didFail = True
    Resume CleanUpTest
End Function

'@label:excel-formula
'@sub-title Read a validation bound as Excel will take it
'@details
'The bound goes through the Formulas parser. One that reads as a number is
'handed to the validation as a number, through `ConvertedBound`. Anything else
'goes over as formula text for Excel to judge. Empty comes back when the parser
'refuses the bound or Excel does, and either way the reason is filed through
'Checking, since the caller runs under a suppression and would drop the
'validation with no message.
'@param formVal String. The `min` or `max` value as the dictionary carries it.
'@param validationTypes Long. xlValidateWholeNumber, xlValidateDate or xlValidateDecimal.
'@param useOS Optional Boolean. True returns the OS-local form.
'@return Variant. The bound, or Empty.
Private Function ExcelFormula(ByVal formVal As String, _
                              ByVal validationTypes As Long, _
                              Optional ByVal useOS As Boolean = False) As Variant
    Dim dict As LLdictionary
    Dim varFormData As FormulaData
    Dim varFormObject As Formulas
    Dim excelForm As String
    Dim convForm As Variant

    Set dict = Dictionary()
    Set varFormData = FormulaDataObj()
    Set varFormObject = Formulas.Create(dict, varFormData, formVal)

    If Not varFormObject.Valid(formulaType:="linelist") Then
        If varFormObject.HasChecking Then HarvestCollaboratorCheckings varFormObject.CheckingValues
        LogCheck "The validation bound " & formVal & " of variable " & this.varName & _
                 " was rejected by the parser, so the validation was left off", checkingError
        Exit Function
    End If

    excelForm = Trim$(Replace(varFormObject.ParsedLinelistFormula(), "=", vbNullString))

    'Excel is asked to judge nothing here. The parser reads a decimal in the
    'host's separator and Range.Formula reads one in US syntax, so probing a
    'bound of 0,5 by writing it into a cell declared every decimal bound broken,
    'and AddValidation suppresses the raise, so the variable lost its validation
    'in silence.
    If Not varFormObject.HasSetupVariables Then
        convForm = ConvertedBound(excelForm, validationTypes)
        If Not IsEmpty(convForm) Then
            If varFormObject.HasChecking Then HarvestCollaboratorCheckings varFormObject.CheckingValues
            ExcelFormula = convForm
            Exit Function
        End If
    End If

    'Anything else is handed over as formula text, and Excel is the judge of it.
    If FailedFormula(excelForm) Then
        If varFormObject.HasChecking Then HarvestCollaboratorCheckings varFormObject.CheckingValues
        LogCheck "The validation bound " & formVal & " of variable " & this.varName & _
                 " was refused by Excel, so the validation was left off", checkingError
        Exit Function
    End If

    If useOS Then
        excelForm = OSFormula(excelForm)
    Else
        excelForm = "= " & excelForm
    End If

    ExcelFormula = excelForm

    If varFormObject.HasChecking Then HarvestCollaboratorCheckings varFormObject.CheckingValues
End Function

'@label:converted-bound
'@sub-title Read a bound as the type the validation asks for
'@details
'Empty when the text will not convert, which tells the caller to hand the bound
'over as formula text. A whole number takes `CLng`, a decimal the
'separator-independent read. `CInt` overflowed above 32,767, a legitimate bound
'for a count or an ID, and `CLng` on a decimal turned a maximum of 0.5 into 0,
'so the validation rejected every value the dictionary allowed.
'@param boundText String. The parsed bound.
'@param validationTypes Long. The Excel validation type constant.
'@return Variant. The converted bound, or Empty.
Private Function ConvertedBound(ByVal boundText As String, _
                                ByVal validationTypes As Long) As Variant
    On Error GoTo NotANumber

    Select Case validationTypes
    Case xlValidateWholeNumber
        ConvertedBound = CLng(AsNumber(boundText))
    Case xlValidateDate
        ConvertedBound = CDate(boundText)
    Case xlValidateDecimal
        ConvertedBound = AsNumber(boundText)
    End Select

    Exit Function

NotANumber:
End Function

'@label:as-number
'@sub-title Read a bound as a number whatever decimal separator it carries
'@details
'`CDbl` reads the host's separator, and a dictionary is authored on whatever
'machine its author had. `0.5` read on a comma machine is text `CDbl` refuses,
'and `0,5` on a dot machine is too, so the host separator is read off CStr and
'both forms are mapped onto it. `Val` was the other candidate: it answers 0 for
'`0,5`, the silent truncation this exists to stop.
'@param numberText String. The bound as the dictionary carries it.
'@return Double. The number.
Private Function AsNumber(ByVal numberText As String) As Double
    Dim hostSeparator As String
    Dim normalised As String

    hostSeparator = Mid$(CStr(1.5), 2, 1)

    normalised = Replace(numberText, ".", hostSeparator)
    normalised = Replace(normalised, ",", hostSeparator)

    AsNumber = CDbl(normalised)
End Function

'@label:os-formula
'@sub-title Convert a formula to OS-specific local format
'@details
'The formula goes into the scratch cell and comes back as FormulaLocal, which
'is what gives a validation formula the separators of the host. The cell is put
'back afterwards.
'
'A VList on macOS skips the round trip, because FormulaLocal is unreliable
'there. The HList branch calls FormulaLocal on every machine, so if that holds
'for one layer it holds for the other. Still open.
'@param formVal String. The Excel formula expression to convert.
'@return String. The OS-local formula string.
Private Function OSFormula(ByVal formVal As String) As String
    Dim scratchRng As Range
    Dim prevAlert As Boolean
    Dim prevForm As String

    If (this.layer = VarWriterLayerVList) And (Application.OperatingSystem Like "*Mac*") Then
        OSFormula = formVal
        Exit Function
    End If

    'The standard form is the answer until the round trip gives a better one, so
    'a caller always holds a formula it can use. That is what keeps a scratch
    'cell Excel refuses from ending the sheet.
    OSFormula = "=" & formVal

    Set scratchRng = ScratchRange()
    prevAlert = Application.DisplayAlerts
    prevForm = scratchRng.formula

    Application.DisplayAlerts = False

    On Error GoTo RoundTripFailed
    scratchRng.formula = "=" & formVal
    OSFormula = scratchRng.FormulaLocal
    On Error GoTo 0

CleanUpRoundTrip:
    'The cleanup has its own suppression and is reached by Resume, the shape
    'FailedFormula uses, so a second failure here cannot end the call.
    On Error Resume Next
        scratchRng.formula = prevForm
        Application.DisplayAlerts = prevAlert
    On Error GoTo 0

    Exit Function

RoundTripFailed:
    'On a data entry sheet A1 carries the go-to dropdown, and the test formula
    'left in it breaks that dropdown. The restore runs whatever happened here.
    Resume CleanUpRoundTrip
End Function

'@section Error Handling
'===============================================================================

'@label:throw-error
'@sub-title Raise an error with the class name as source
'@details
'Every guard in this class names a `ProjectError` member.
'@param errNumber Long. The ProjectError value to raise.
'@param errorMessage String. The description to put in the error.
Private Sub ThrowError(ByVal errNumber As Long, ByVal errorMessage As String)
    Err.Raise errNumber, CLASS_NAME, "Error : " & errorMessage
End Sub


'@section Checkings
'===============================================================================
'@description
'`internalChecks` holds the problems: a variable with no column index, a
'formula the parser rejected, a bound that would not convert, a dropdown
'manager the writer was never given. It reaches the __check worksheet through
'`SectionBuilder` and `LLDataEntry`.
'
'THE MILESTONE STORE IS SEPARATE
'-------------------------------------------------------------------------------
'`milestoneChecks` holds one entry per variable written and travels to the run
'log record and the text file alone. The worksheet is what keeps the two apart.
'`CheckingOutput` ends every row it writes with an `EntireColumn.AutoFit`, so a
'500-variable linelist put 500 autofits into the build when these entries went
'there. An earlier per-variable entry in `internalChecks` was dropped for that:
'the record keeps the trace and the worksheet keeps the problems.
'
'KEYS ARE UNIQUE ACROSS A BUILD
'-------------------------------------------------------------------------------
'`Checking.Add` raises on a duplicate key, and a second subsection, a second
'sheet and a second writer can all be merged into one store, so every key
'carries the worksheet and the variable. The counter this replaces restarted at
'0 in each instance, and the second subsection of a sheet re-added key "0" and
'stopped the build. Collaborator entries are re-keyed on the way in for the
'same reason: `Formulas` keys from 0 too, and `AddFormula` builds a fresh one
'per variable.

'@label:log-check
'@sub-title File one entry against the current variable
'@param label String. The message for the report.
'@param scope Optional Byte. Severity. Defaults to checkingWarning.
Private Sub LogCheck(ByVal label As String, Optional ByVal scope As Byte = checkingWarning)
    EnsureChecking
    internalChecks.Add UniqueKey(EntryKeyRoot()), label, scope
    this.hasChecks = True
End Sub

'@label:harvest-collaborator-checkings
'@sub-title Merge another object's entries into this writer's store
'@details
'Entries are re-keyed under the current variable, so two collaborators that
'both key from 0 do not collide. The severity comes back through the printed
'type label, the only way `Checking` exposes it.
'@param collaboratorChecks Checking. The source store.
Private Sub HarvestCollaboratorCheckings(ByVal collaboratorChecks As Checking)
    Dim sourceKeys As BetterArray
    Dim counter As Long
    Dim sourceKey As String

    If collaboratorChecks Is Nothing Then Exit Sub
    If collaboratorChecks.Length() <= 0 Then Exit Sub

    EnsureChecking
    Set sourceKeys = collaboratorChecks.ListOfKeys()
    If sourceKeys Is Nothing Then Exit Sub

    For counter = sourceKeys.LowerBound To sourceKeys.UpperBound
        sourceKey = CStr(sourceKeys.Item(counter))
        internalChecks.Add UniqueKey(EntryKeyRoot()), _
                           collaboratorChecks.ValueOf(sourceKey, checkingLabel), _
                           ScopeOf(collaboratorChecks, sourceKey)
    Next counter

    this.hasChecks = True
End Sub

'@label:ensure-checking
'@sub-title Build the internal store on first use
Private Sub EnsureChecking()
    If internalChecks Is Nothing Then
        Set internalChecks = Checking.Create("Variables")
    End If
End Sub

'@label:log-milestone
'@sub-title File the milestone of the variable just written
'@details
'Keyed by the variable name, which the dictionary keeps unique inside a sheet,
'and the store is per sheet because the writer is. A name that repeats anyway
'is numbered, because `Checking.Add` refuses a duplicate key and a milestone
'must never stop a build.
Private Sub LogMilestone()
    If milestoneChecks Is Nothing Then
        Set milestoneChecks = Checking.Create("Variables written", this.wksh.Name)
    End If

    milestoneChecks.Add UniqueKeyIn(milestoneChecks, this.varName), _
                        this.varName & " on " & this.wksh.Name, _
                        checkingInfo
End Sub

'@label:entry-key-root
'@sub-title The key an entry of the current variable starts from
'@return String. Worksheet name, then the variable name.
Private Function EntryKeyRoot() As String
    EntryKeyRoot = this.wksh.Name & "!" & this.varName
End Function

'@label:unique-key
'@sub-title Answer a key the internal store does not hold yet
'@details
'A variable can file two entries, a rejected formula and a bad bound, so a root
'already taken is numbered.
'@param keyRoot String. The key to start from.
'@return String. A key that is free.
Private Function UniqueKey(ByVal keyRoot As String) As String
    UniqueKey = UniqueKeyIn(internalChecks, keyRoot)
End Function

'@label:unique-key-in
'@sub-title Answer a key one given store does not hold yet
'@details
'The problems and the milestones are two stores, and each needs its own free
'key.
'@param store Checking. The store the key has to be free in.
'@param keyRoot String. The key to start from.
'@return String. A key that is free.
Private Function UniqueKeyIn(ByVal store As Checking, ByVal keyRoot As String) As String
    Dim candidate As String
    Dim suffix As Long

    candidate = keyRoot
    Do While store.KeyExists(candidate)
        suffix = suffix + 1
        candidate = keyRoot & " #" & CStr(suffix)
    Loop

    UniqueKeyIn = candidate
End Function

'@label:scope-of
'@sub-title Read the severity of one entry of another checking
'@details
'`Checking` only exposes a scope as the decorated label it prints, so the byte
'is read back off that text. Each of the five labels carries its own word after
'the icon, and matching the word keeps the icon code points out of here.
'@param source Checking. The store holding the entry.
'@param keyName String. The entry key.
'@return Byte. A CheckingScope member.
Private Function ScopeOf(ByVal source As Checking, ByVal keyName As String) As Byte
    Dim typeLabel As String

    typeLabel = source.ValueOf(keyName, checkingType)

    If InStr(1, typeLabel, "Error", vbTextCompare) > 0 Then
        ScopeOf = checkingError
    ElseIf InStr(1, typeLabel, "Warning", vbTextCompare) > 0 Then
        ScopeOf = checkingWarning
    ElseIf InStr(1, typeLabel, "Info", vbTextCompare) > 0 Then
        ScopeOf = checkingInfo
    ElseIf InStr(1, typeLabel, "Success", vbTextCompare) > 0 Then
        ScopeOf = checkingSuccess
    Else
        ScopeOf = checkingNote
    End If
End Function

Public Property Get HasCheckings() As Boolean
    HasCheckings = this.hasChecks
End Property

Public Property Get CheckingValues() As Checking
    If Not HasCheckings Then Exit Property
    Set CheckingValues = internalChecks
End Property

'@label:has-milestones
'@prop-title Whether any variable of this sheet was written
'@return Boolean. True once one milestone entry has been filed.
'@export
Public Property Get HasMilestones() As Boolean
    HasMilestones = Not (milestoneChecks Is Nothing)
End Property

'@label:milestone-values
'@prop-title The per-variable record of this sheet
'@details
'It travels up through `SectionBuilder` and `LLDataEntry` to the build driver,
'which puts it in the run log record and nowhere else.
'@return Checking. The milestone entries, or Nothing.
'@export
Public Property Get MilestoneValues() As Checking
    Set MilestoneValues = milestoneChecks
End Property

'@label:variables-written
'@prop-title How many variables this writer put on the sheet
'@details
'A variable the dictionary gives no column index is filed as a problem and left
'out of the count.
'@return Long. The number of variables written.
'@export
Public Property Get VariablesWritten() As Long
    VariablesWritten = this.variablesWritten
End Property
