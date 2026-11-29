Attribute VB_Name = "clsSQLiteRecordset"
Attribute VB_Base = "0{FCFB3D2A-A0FA-1068-A738-08002B3371B5}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Option Compare Database
Option Explicit

' =============================================================================
' clsSQLiteRecordset
' DAO-familiar cursor wrapper directly over SQLite (zero Jet/ACE temp tables).
' Supports BOF/EOF, RecordCount, AbsolutePosition, MoveFirst/MoveNext/
' MovePrevious/MoveLast/Move, FindFirst/FindNext/NoMatch, and full AddNew /
' Edit / Update / Delete / CancelUpdate / Requery when bound to a SQLite table.
' =============================================================================

Private m_Conn As clsSQLiteConnection
Private m_Sql As String
Private m_Params As Variant
Private m_EditableTable As String
Private m_Repo As clsSQLiteRepository

Private m_Rows As Collection
Private m_FieldNames As Collection
Private m_Pos As Long              ' 0 = BOF, 1..RecordCount = valid row, RecordCount+1 = EOF
Private m_EditMode As Long         ' 0 = None, 1 = Edit, 2 = AddNew
Private m_EditBuffer As Scripting.Dictionary
Private m_NoMatch As Boolean
Private m_IsOpen As Boolean

Public Sub OpenFromSql( _
    ByVal objConn As clsSQLiteConnection, _
    ByVal strTableOrSql As String, _
    Optional ByVal varParams As Variant, _
    Optional ByVal strEditableTableName As String = vbNullString)

    Dim strTrim As String
    Dim strUpper As String

    If objConn Is Nothing Or Not objConn.IsOpen Then
        RaiseSQLiteError sqErrConnectionClosed, "clsSQLiteRecordset.OpenFromSql", "An open clsSQLiteConnection is required."
    End If

    Set m_Conn = objConn
    strTrim = Trim$(strTableOrSql)
    strUpper = UCase$(Left$(strTrim, 7))
    If Left$(strUpper, 7) = "SELECT " Or Left$(strUpper, 5) = "WITH " Or Left$(strUpper, 7) = "PRAGMA " Then
        m_Sql = strTrim
        m_EditableTable = Trim$(strEditableTableName)
    Else
        m_EditableTable = strTrim
        m_Sql = "SELECT * FROM " & QuoteSQLiteIdent(strTrim) & ";"
    End If

    If IsMissing(varParams) Then
        m_Params = Empty
    ElseIf IsObject(varParams) Then
        Set m_Params = varParams
    Else
        m_Params = varParams
    End If

    If Len(m_EditableTable) > 0 And m_Conn.TableExists(m_EditableTable) Then
        On Error Resume Next
        Set m_Repo = m_Conn.Repository(m_EditableTable)
        On Error GoTo 0
    Else
        Set m_Repo = Nothing
    End If

    m_IsOpen = True
    LoadRowsInternal
End Sub

Private Sub LoadRowsInternal()
    Dim objMap As clsSQLiteTableMap
    Dim dictFirst As Scripting.Dictionary
    Dim varKey As Variant

    m_EditMode = 0
    Set m_EditBuffer = Nothing
    m_NoMatch = False

    If Not m_Repo Is Nothing Then Set objMap = m_Repo.TableMap
    Set m_Rows = m_Conn.QueryParams(m_Sql, m_Params, True, objMap)
    Set m_FieldNames = New Collection

    If m_Rows.Count > 0 Then
        Set dictFirst = m_Rows(1)
        For Each varKey In dictFirst.Keys
            m_FieldNames.Add CStr(varKey)
        Next varKey
        m_Pos = 1
    Else
        If Not objMap Is Nothing Then
            Dim objCol As clsSQLiteColumnDef
            For Each objCol In objMap.Columns
                m_FieldNames.Add objCol.ColumnName
            Next objCol
        End If
        m_Pos = 0
    End If
End Sub

Public Property Get IsOpen() As Boolean
    IsOpen = m_IsOpen
End Property

Public Property Get BOF() As Boolean
    If Not m_IsOpen Or m_Rows Is Nothing Then
        BOF = True
    ElseIf m_Rows.Count = 0 Then
        BOF = True
    Else
        BOF = (m_Pos < 1)
    End If
End Property

Public Property Get EOF() As Boolean
    If Not m_IsOpen Or m_Rows Is Nothing Then
        EOF = True
    ElseIf m_Rows.Count = 0 Then
        EOF = True
    Else
        EOF = (m_Pos > m_Rows.Count Or m_Pos < 1)
    End If
End Property

Public Property Get RecordCount() As Long
    If m_Rows Is Nothing Then Exit Property
    RecordCount = m_Rows.Count
End Property

Public Property Get AbsolutePosition() As Long
    If BOF Or EOF Then
        AbsolutePosition = -1
    Else
        AbsolutePosition = m_Pos - 1 ' 0-based like DAO
    End If
End Property

Public Property Let AbsolutePosition(ByVal lngZeroBased As Long)
    EnsureOpen
    CancelUpdate
    If m_Rows.Count = 0 Then
        m_Pos = 0
    ElseIf lngZeroBased < 0 Then
        m_Pos = 0
    ElseIf lngZeroBased >= m_Rows.Count Then
        m_Pos = m_Rows.Count + 1
    Else
        m_Pos = lngZeroBased + 1
    End If
End Property

Public Property Get FieldCount() As Long
    If Not m_FieldNames Is Nothing Then FieldCount = m_FieldNames.Count
End Property

Public Property Get FieldNames() As Collection
    Set FieldNames = m_FieldNames
End Property

Public Property Get NoMatch() As Boolean
    NoMatch = m_NoMatch
End Property

Public Property Get EditMode() As Long
    EditMode = m_EditMode
End Property

Public Property Get EditableTableName() As String
    EditableTableName = m_EditableTable
End Property

Public Property Get CurrentRowDict() As Scripting.Dictionary
    EnsureOpen
    If m_EditMode <> 0 And Not m_EditBuffer Is Nothing Then
        Set CurrentRowDict = m_EditBuffer
    ElseIf Not (BOF Or EOF) Then
        Set CurrentRowDict = m_Rows(m_Pos)
    End If
End Property

Public Property Get FieldValue(ByVal varKeyOrIndex As Variant) As Variant
    Dim strName As String
    Dim dictCur As Scripting.Dictionary

    EnsureOpen
    Set dictCur = CurrentRowDict()
    If dictCur Is Nothing Then
        RaiseSQLiteError sqErrNotFound, "clsSQLiteRecordset.FieldValue", "No current record."
    End If

    strName = ResolveFieldName(varKeyOrIndex)
    If Not dictCur.Exists(strName) Then
        RaiseSQLiteError sqErrNotFound, "clsSQLiteRecordset.FieldValue", "Field '" & strName & "' not found."
    End If
    FieldValue = dictCur(strName)
End Property

Public Property Let FieldValue(ByVal varKeyOrIndex As Variant, ByVal varNewVal As Variant)
    Dim strName As String

    EnsureOpen
    If m_EditMode = 0 Or m_EditBuffer Is Nothing Then
        RaiseSQLiteError sqErrSqlFailed, "clsSQLiteRecordset.FieldValue", "Call AddNew or Edit before modifying fields."
    End If
    strName = ResolveFieldName(varKeyOrIndex)
    m_EditBuffer(strName) = varNewVal
End Property

' Alias mirroring DAO rs.Fields("col") read/write convenience.
Public Property Get Fields(ByVal varKeyOrIndex As Variant) As Variant
    Fields = Me.FieldValue(varKeyOrIndex)
End Property

Public Property Let Fields(ByVal varKeyOrIndex As Variant, ByVal varNewVal As Variant)
    Me.FieldValue(varKeyOrIndex) = varNewVal
End Property

Public Sub MoveFirst()
    EnsureOpen
    CancelUpdate
    If m_Rows.Count = 0 Then
        m_Pos = 0
    Else
        m_Pos = 1
    End If
End Sub

Public Sub MoveLast()
    EnsureOpen
    CancelUpdate
    m_Pos = m_Rows.Count
End Sub

Public Sub MoveNext()
    EnsureOpen
    CancelUpdate
    If m_Rows.Count = 0 Then
        m_Pos = 0
    ElseIf m_Pos <= m_Rows.Count Then
        m_Pos = m_Pos + 1
    End If
End Sub

Public Sub MovePrevious()
    EnsureOpen
    CancelUpdate
    If m_Rows.Count = 0 Then
        m_Pos = 0
    ElseIf m_Pos > 0 Then
        m_Pos = m_Pos - 1
    End If
End Sub

Public Sub Move(ByVal lngOffset As Long)
    EnsureOpen
    CancelUpdate
    If m_Rows.Count = 0 Then
        m_Pos = 0
        Exit Sub
    End If
    m_Pos = m_Pos + lngOffset
    If m_Pos < 0 Then m_Pos = 0
    If m_Pos > m_Rows.Count + 1 Then m_Pos = m_Rows.Count + 1
End Sub

Public Function FindFirst(ByVal strColumnName As String, ByVal varTargetValue As Variant) As Boolean
    EnsureOpen
    CancelUpdate
    FindFirst = FindFromIndex(1, strColumnName, varTargetValue)
End Function

Public Function FindNext(ByVal strColumnName As String, ByVal varTargetValue As Variant) As Boolean
    Dim lngStart As Long
    EnsureOpen
    CancelUpdate
    lngStart = IIf(m_Pos < 1, 1, m_Pos + 1)
    FindNext = FindFromIndex(lngStart, strColumnName, varTargetValue)
End Function

Private Function FindFromIndex(ByVal lngStartIdx As Long, ByVal strColumnName As String, ByVal varTargetValue As Variant) As Boolean
    Dim lngIdx As Long
    Dim dictRow As Scripting.Dictionary
    Dim varCur As Variant

    m_NoMatch = True
    If m_Rows Is Nothing Or m_Rows.Count = 0 Then Exit Function
    If lngStartIdx < 1 Then lngStartIdx = 1

    For lngIdx = lngStartIdx To m_Rows.Count
        Set dictRow = m_Rows(lngIdx)
        If dictRow.Exists(strColumnName) Then
            varCur = dictRow(strColumnName)
            If ValuesMatch(varCur, varTargetValue) Then
                m_Pos = lngIdx
                m_NoMatch = False
                FindFromIndex = True
                Exit Function
            End If
        End If
    Next lngIdx
End Function

Public Sub AddNew()
    EnsureEditable
    CancelUpdate
    Set m_EditBuffer = NewTextDict()
    Dim varFld As Variant
    For Each varFld In m_FieldNames
        m_EditBuffer(CStr(varFld)) = Null
    Next varFld
    m_EditMode = 2
End Sub

Public Sub Edit()
    Dim dictCur As Scripting.Dictionary
    Dim varKey As Variant

    EnsureEditable
    If BOF Or EOF Then
        RaiseSQLiteError sqErrNotFound, "clsSQLiteRecordset.Edit", "No current record to edit."
    End If
    Set dictCur = m_Rows(m_Pos)
    Set m_EditBuffer = NewTextDict()
    For Each varKey In dictCur.Keys
        m_EditBuffer(CStr(varKey)) = dictCur(varKey)
    Next varKey
    m_EditMode = 1
End Sub

Public Sub CancelUpdate()
    m_EditMode = 0
    Set m_EditBuffer = Nothing
End Sub

Public Sub Update(Optional ByVal strConcurrencyCol As String = vbNullString)
    Dim varNewId As Variant
    Dim dictSaved As Scripting.Dictionary
    Dim strPkCol As String
    Dim varPkVal As Variant
    Dim varExpectedConc As Variant

    EnsureEditable
    If m_EditMode = 0 Or m_EditBuffer Is Nothing Then
        RaiseSQLiteError sqErrSqlFailed, "clsSQLiteRecordset.Update", "No pending AddNew or Edit to update."
    End If

    strPkCol = m_Repo.PrimaryKeyColumn

    If m_EditMode = 2 Then
        varNewId = m_Repo.InsertRecord(m_EditBuffer, False)
        Set dictSaved = m_Repo.FindByIdRaw(varNewId, True)
        If dictSaved Is Nothing Then Set dictSaved = m_EditBuffer
        m_Rows.Add dictSaved
        m_Pos = m_Rows.Count
    ElseIf m_EditMode = 1 Then
        varPkVal = m_Rows(m_Pos)(strPkCol)
        If Len(Trim$(strConcurrencyCol)) > 0 And m_Rows(m_Pos).Exists(strConcurrencyCol) Then
            varExpectedConc = m_Rows(m_Pos)(strConcurrencyCol)
            m_Repo.UpdateRecord varPkVal, m_EditBuffer, True, False, strConcurrencyCol, varExpectedConc
        Else
            m_Repo.UpdateRecord varPkVal, m_EditBuffer, True, False
        End If
        Set dictSaved = m_Repo.FindByIdRaw(varPkVal, True)
        If Not dictSaved Is Nothing Then
            ReplaceRowAt m_Pos, dictSaved
        End If
    End If

    m_EditMode = 0
    Set m_EditBuffer = Nothing
End Sub

Public Sub Delete(Optional ByVal blnForceHardDelete As Boolean = True)
    Dim strPkCol As String
    Dim varPkVal As Variant

    EnsureEditable
    CancelUpdate
    If BOF Or EOF Then
        RaiseSQLiteError sqErrNotFound, "clsSQLiteRecordset.Delete", "No current record to delete."
    End If

    strPkCol = m_Repo.PrimaryKeyColumn
    varPkVal = m_Rows(m_Pos)(strPkCol)
    m_Repo.DeleteRecord varPkVal, blnForceHardDelete
    m_Rows.Remove m_Pos

    If m_Rows.Count = 0 Then
        m_Pos = 0
    ElseIf m_Pos > m_Rows.Count Then
        m_Pos = m_Rows.Count
    End If
End Sub

Public Sub Requery()
    EnsureOpen
    LoadRowsInternal
End Sub

Public Sub CloseRecordset()
    m_EditMode = 0
    Set m_EditBuffer = Nothing
    Set m_Rows = Nothing
    Set m_FieldNames = Nothing
    Set m_Repo = Nothing
    Set m_Conn = Nothing
    m_Pos = 0
    m_IsOpen = False
End Sub

Private Function ResolveFieldName(ByVal varKeyOrIndex As Variant) As String
    Dim lngIdx As Long
    If IsNumeric(varKeyOrIndex) Then
        lngIdx = CLng(varKeyOrIndex)
        ' Support 0-based (DAO) indexing into m_FieldNames (1-based Collection)
        If lngIdx >= 0 And lngIdx < m_FieldNames.Count Then
            ResolveFieldName = CStr(m_FieldNames(lngIdx + 1))
            Exit Function
        End If
    End If
    ResolveFieldName = CStr(varKeyOrIndex)
End Function

Private Sub ReplaceRowAt(ByVal lngIndex As Long, ByVal dictNewRow As Scripting.Dictionary)
    Dim colRebuilt As New Collection
    Dim lngI As Long
    For lngI = 1 To m_Rows.Count
        If lngI = lngIndex Then
            colRebuilt.Add dictNewRow
        Else
            colRebuilt.Add m_Rows(lngI)
        End If
    Next lngI
    Set m_Rows = colRebuilt
End Sub

Private Function ValuesMatch(ByVal varA As Variant, ByVal varB As Variant) As Boolean
    If IsNull(varA) And IsNull(varB) Then
        ValuesMatch = True
    ElseIf IsNull(varA) Or IsNull(varB) Then
        ValuesMatch = False
    ElseIf VarType(varA) = vbString Or VarType(varB) = vbString Then
        ValuesMatch = (StrComp(CStr(varA), CStr(varB), vbTextCompare) = 0)
    Else
        ValuesMatch = (varA = varB)
    End If
End Function

Private Sub EnsureOpen()
    If Not m_IsOpen Or m_Conn Is Nothing Then
        RaiseSQLiteError sqErrConnectionClosed, "clsSQLiteRecordset", "SQLite recordset is closed."
    End If
End Sub

Private Sub EnsureEditable()
    EnsureOpen
    If m_Repo Is Nothing Then
        RaiseSQLiteError sqErrSqlFailed, "clsSQLiteRecordset", _
            "Recordset is read-only. Pass an editable table name to OpenRecordset to enable AddNew/Edit/Update/Delete."
    End If
End Sub
