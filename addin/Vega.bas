Option Explicit

' Vega is a thin VBA trigger layer. All business logic lives in Python.
' Ribbon buttons call zero-argument Python entry points through the official,
' free open-source xlwings add-in's RunPython macro. The Data Source dropdown
' gets its items from a small state file written by Python; VBA only caches
' those labels, remembers the selection, and passes its index to Python.

Private mRibbon As Object
Private mSourceNames() As String
Private mSourceCount As Long
Private mSelectedSourceIndex As Long
Private mSourcesLoaded As Boolean

Private Sub RunVegaPython(ByVal pythonCall As String)
    On Error GoTo Failed
    Application.Run "'xlwings.xlam'!RunPython", pythonCall
    Exit Sub

Failed:
    MsgBox "Vega could not start Python." & vbCrLf & vbCrLf & _
           "Make sure the xlwings add-in is installed and enabled, that its Python " & _
           "interpreter points to the environment containing Vega, and that Vega is " & _
           "importable by that interpreter." & vbCrLf & vbCrLf & _
           "Details: " & Err.Description, vbCritical, "Vega"
End Sub

Private Sub RunVegaPythonQuiet(ByVal pythonCall As String)
    On Error Resume Next
    Application.Run "'xlwings.xlam'!RunPython", pythonCall
    On Error GoTo 0
End Sub

Private Function DataSourceStateDirectory() As String
    Dim directory As String
    directory = Trim$(Environ$("VEGA_STATE_DIR"))
    If Len(directory) = 0 Then
        directory = Environ$("LOCALAPPDATA")
        If Len(directory) = 0 Then Exit Function
        directory = directory & "\Vega"
    End If
    DataSourceStateDirectory = directory
End Function

Private Function RibbonStatePath() As String
    Dim directory As String
    directory = DataSourceStateDirectory()
    If Len(directory) = 0 Then Exit Function
    RibbonStatePath = directory & "\ribbon_data_sources.txt"
End Function

Private Sub LoadDataSourceState()
    mSourcesLoaded = False
    mSourceCount = 0
    mSelectedSourceIndex = -1
    Erase mSourceNames

    Dim statePath As String
    statePath = RibbonStatePath()
    If Len(statePath) = 0 Then Exit Sub

    On Error GoTo Failed
    Dim fileSystem As Object
    Set fileSystem = CreateObject("Scripting.FileSystemObject")
    Dim stream As Object
    ' -1 opens the UTF-16 file produced by Python as Unicode text.
    Set stream = fileSystem.OpenTextFile(statePath, 1, False, -1)
    Dim text As String
    text = stream.ReadAll
    stream.Close

    text = Replace(text, vbCrLf, vbLf)
    text = Replace(text, vbCr, vbLf)
    Dim lines() As String
    lines = Split(text, vbLf)
    If UBound(lines) < 2 Then Exit Sub
    If Left$(lines(0), 1) = ChrW(&HFEFF) Then lines(0) = Mid$(lines(0), 2)
    If lines(0) <> "VEGA-DATA-SOURCES-1" Then Exit Sub

    Dim count As Long
    count = CLng(lines(1))
    If count < 0 Or count > 1000 Then Exit Sub
    If UBound(lines) < count + 2 Then Exit Sub

    If count = 0 Then
        mSourceCount = 0
        mSelectedSourceIndex = -1
        mSourcesLoaded = True
        Exit Sub
    End If

    ReDim mSourceNames(0 To count - 1)
    Dim index As Long
    For index = 0 To count - 1
        mSourceNames(index) = lines(index + 3)
    Next index
    mSourceCount = count
    mSelectedSourceIndex = CLng(lines(2))
    If mSelectedSourceIndex < 0 Or mSelectedSourceIndex >= count Then
        mSelectedSourceIndex = 0
    End If
    mSourcesLoaded = True
    Exit Sub

Failed:
    mSourceCount = 0
    mSelectedSourceIndex = -1
    Erase mSourceNames
End Sub

Private Sub EnsureDataSourceState()
    If Not mSourcesLoaded Then LoadDataSourceState
End Sub

Private Sub SaveSelectedDataSource(ByVal connectionName As String)
    Dim directory As String
    directory = DataSourceStateDirectory()
    If Len(directory) = 0 Then Exit Sub

    On Error GoTo Failed
    Dim fileSystem As Object
    Set fileSystem = CreateObject("Scripting.FileSystemObject")
    If Not fileSystem.FolderExists(directory) Then fileSystem.CreateFolder directory
    Dim stream As Object
    ' Unicode=True writes UTF-16 so arbitrary connection names survive.
    Set stream = fileSystem.CreateTextFile(directory & "\selected_data_source.txt", True, True)
    stream.Write connectionName
    stream.Close
    Exit Sub

Failed:
    On Error Resume Next
End Sub

Public Sub VegaRibbonOnLoad(ribbon As Object)
    Set mRibbon = ribbon
    ' Let Python rebuild the list from the current config. Failure stays quiet
    ' here; the toolbar operations report configuration errors normally.
    RunVegaPythonQuiet "import vega.commands; vega.commands.refresh_data_sources()"
    LoadDataSourceState
    On Error Resume Next
    ribbon.Invalidate
End Sub

Public Sub VegaGetDataSourceCount(control As Object, ByRef returnedVal As Integer)
    EnsureDataSourceState
    returnedVal = CInt(mSourceCount)
End Sub

Public Sub VegaGetDataSourceLabel(control As Object, index As Integer, ByRef returnedVal As String)
    EnsureDataSourceState
    If index >= 0 And index < mSourceCount Then
        returnedVal = mSourceNames(index)
    Else
        returnedVal = ""
    End If
End Sub

Public Sub VegaGetDataSourceID(control As Object, index As Integer, ByRef returnedVal As String)
    returnedVal = "VegaSource" & CStr(index)
End Sub

Public Sub VegaGetSelectedDataSourceIndex(control As Object, ByRef returnedVal As Integer)
    EnsureDataSourceState
    If mSourceCount > 0 And mSelectedSourceIndex >= 0 And mSelectedSourceIndex < mSourceCount Then
        returnedVal = CInt(mSelectedSourceIndex)
    Else
        returnedVal = -1
    End If
End Sub

Public Sub VegaSelectDataSource(control As Object, selectedId As String, selectedIndex As Integer)
    EnsureDataSourceState
    If selectedIndex < 0 Or selectedIndex >= mSourceCount Then Exit Sub

    mSelectedSourceIndex = CLng(selectedIndex)
    SaveSelectedDataSource mSourceNames(selectedIndex)
    Application.StatusBar = "Vega data source: " & mSourceNames(selectedIndex)
    If Not mRibbon Is Nothing Then
        On Error Resume Next
        mRibbon.InvalidateControl "vegaDataSourceDropDown"
        On Error GoTo 0
    End If
End Sub

Private Sub RunVegaOperation(ByVal operationName As String)
    Dim sourceIndex As Integer
    EnsureDataSourceState
    sourceIndex = -1
    If mSelectedSourceIndex >= 0 And mSelectedSourceIndex < mSourceCount Then
        sourceIndex = CInt(mSelectedSourceIndex)
    End If
    RunVegaPython "import vega.commands; vega.commands." & operationName & "(source_index=" & CStr(sourceIndex) & ")"
End Sub

Public Sub VegaFetch(control As Object)
    RunVegaOperation "fetch"
End Sub

Public Sub VegaInsert(control As Object)
    RunVegaOperation "insert"
End Sub

Public Sub VegaInsertAll(control As Object)
    RunVegaOperation "insert_all"
End Sub

Public Sub VegaDelete(control As Object)
    RunVegaOperation "delete"
End Sub
