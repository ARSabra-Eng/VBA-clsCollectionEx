VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsCollectionEx"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False

'Attribute VB_Name = "clsCollectionEx"
Option Explicit

'====================================================================================
' clsCollectionEx - Enhanced Collection with key tracking and extra utilities
' Features:
'   - Add items with optional keys
'   - AddRange from Range with optional uniqueness
'   - Remove by value, key, or index
'   - Replace by value, key, or index
'   - Check if item or key exists
'   - Get item by index or key
'   - Convert to array
'   - Convert to dictionary (keys preserved)
'   - Get unique values
'   - Sort by value or key
'   - Clear collection
'====================================================================================

Private mColl As Collection       ' Stores items
Private mKeys As Collection       ' Parallel collection of keys

'====================================================================================
' Class Initialization
'====================================================================================
Private Sub Class_Initialize()
    Set mColl = New Collection
    Set mKeys = New Collection
End Sub

'====================================================================================
' Add Methods
'====================================================================================

' Add a single item with optional key
Public Sub Add(ByVal Item As Variant, Optional ByVal iKey As String = "")
    On Error GoTo Err_Add
    If Len(iKey) = 0 Then
        mColl.Add Item
        mKeys.Add vbNullString
    Else
        mColl.Add Item, iKey
        mKeys.Add iKey
    End If
    Exit Sub
Err_Add:
    Err.Raise vbObjectError + 100, "clsCollectionEx.Add", _
              "Key '" & iKey & "' already exists."
End Sub

' Add all items from a Range
' Parameters:
'   vRng        - Excel Range
'   UniqueValues- If True, only unique values will be added
Public Sub AddRange(ByRef vRng As Range, Optional UniqueValues As Boolean = True)
    Dim itm As Variant
    For Each itm In vRng.Cells.Value
        If UniqueValues Then
            If Not IsContain(itm) Then Me.Add itm, CStr(itm)
        Else
            Me.Add itm
        End If
    Next
End Sub

'====================================================================================
' Query Methods
'====================================================================================

' Get count of items
Public Property Get Count() As Long
    Count = mColl.Count
End Property

' Check if value OR key exists
Public Function IsContain(ByVal searchItem As Variant) As Boolean
    If VBA.VarType(searchItem) = vbString Then
        If KeyExists(CStr(searchItem)) Then
            IsContain = True
            Exit Function
        End If
    End If
    
    Dim i As Long
    For i = 1 To Count
        If CompareVariants(mColl(i), searchItem) = 0 Then
            IsContain = True
            Exit Function
        End If
    Next i
End Function

' Check if a key exists
Public Function KeyExists(ByVal iKey As String) As Boolean
    Dim i As Long
    For i = 1 To Count
        If StrComp(mKeys(i), iKey, vbTextCompare) = 0 Then
            KeyExists = True
            Exit Function
        End If
    Next i
End Function

'====================================================================================
' Get / Remove / Replace
'====================================================================================

' Get item by key or index
Public Property Get Item(ByVal Target As Variant) As Variant
    Dim i As Long
    If VBA.VarType(Target) = vbString Then
        For i = 1 To Count
            If StrComp(mKeys(i), CStr(Target), vbTextCompare) = 0 Then
                Item = mColl(i)
                Exit Property
            End If
        Next i
        Err.Raise vbObjectError + 101, "clsCollectionEx.Item", _
                  "Key not found: " & Target
    ElseIf IsNumeric(Target) Then
        If Target >= 1 And Target <= Count Then
            Item = mColl(Target)
        Else
            Err.Raise vbObjectError + 102, "clsCollectionEx.Item", _
                      "Index out of range"
        End If
    Else
        Err.Raise vbObjectError + 103, "clsCollectionEx.Item", _
                  "Invalid argument type"
    End If
End Property

' Remove by key, index, or value
Public Sub Remove(ByVal Target As Variant)
    Dim i As Long
    For i = 1 To Count
        If (IsNumeric(Target) And Target = i) _
        Or (VBA.VarType(Target) = vbString And StrComp(mKeys(i), Target, vbTextCompare) = 0) _
        Or (CompareVariants(mColl(i), Target) = 0) Then
            mColl.Remove i
            mKeys.Remove i
            Exit Sub
        End If
    Next i
    Err.Raise vbObjectError + 104, "clsCollectionEx.Remove", _
              "Item or key not found: " & CStr(Target)
End Sub

' Replace by key, index, or value
Public Sub Replace(ByVal Target As Variant, ByVal NewValue As Variant)
    Dim i As Long, keyVal As String
    For i = 1 To Count
        If (IsNumeric(Target) And Target = i) _
        Or (VBA.VarType(Target) = vbString And StrComp(mKeys(i), Target, vbTextCompare) = 0) _
        Or (CompareVariants(mColl(i), Target) = 0) Then
            keyVal = mKeys(i)
            mColl.Remove i
            If Len(keyVal) > 0 Then
                mColl.Add NewValue, keyVal, i
            Else
                mColl.Add NewValue, , i
            End If
            Exit Sub
        End If
    Next i
    Err.Raise vbObjectError + 105, "clsCollectionEx.Replace", _
              "Item or key not found: " & CStr(Target)
End Sub

'====================================================================================
' Conversion Methods
'====================================================================================

' Convert to 1-based array
Public Function ConvertToArray() As Variant
    If Count = 0 Then Exit Function
    Dim Arr() As Variant, i As Long
    ReDim Arr(1 To Count)
    For i = 1 To Count
        Arr(i) = mColl(i)
    Next i
    ConvertToArray = Arr
End Function

' Get unique values as Collection
Public Function GetUniqueValues() As Collection
    Dim dict As Object, itm As Variant
    Set dict = CreateObject("Scripting.Dictionary")
    For Each itm In mColl
        If Not dict.Exists(itm) Then dict.Add itm, True
    Next itm
    
    Dim result As New Collection, key As Variant
    For Each key In dict.keys
        result.Add key
    Next key
    Set GetUniqueValues = result
End Function

' Convert to Dictionary (empty keys replaced with index)
Public Function ConvertToDictionary() As Object
    Dim dict As Object, i As Long, k As String
    Set dict = CreateObject("Scripting.Dictionary")
    For i = 1 To Count
        k = mKeys(i)
        If Len(k) = 0 Then k = CStr(i)
        dict(k) = mColl(i)
    Next i
    Set ConvertToDictionary = dict
End Function

'====================================================================================
' Sorting
'====================================================================================

' Sorts the collection items and keys
'   ByKey - True to sort by keys, False to sort by values
Public Sub Sort(Optional ByKey As Boolean = False)
    If Count < 2 Then Exit Sub
    
    Dim vals() As Variant, keys() As String, i As Long
    ReDim vals(1 To Count)
    ReDim keys(1 To Count)
    For i = 1 To Count
        vals(i) = mColl(i)
        keys(i) = mKeys(i)
    Next
    
    QuickSort vals, keys, 1, Count, ByKey
    
    Set mColl = New Collection
    Set mKeys = New Collection
    For i = 1 To Count
        If Len(keys(i)) = 0 Then
            mColl.Add vals(i)
            mKeys.Add vbNullString
        Else
            mColl.Add vals(i), keys(i)
            mKeys.Add keys(i)
        End If
    Next
End Sub

'====================================================================================
' Helpers
'====================================================================================

Private Sub QuickSort(ByRef vals() As Variant, ByRef keys() As String, _
                      ByVal low As Long, ByVal high As Long, _
                      ByVal ByKey As Boolean)
    Dim i As Long, j As Long
    Dim pivotVal As Variant, pivotKey As String
    Dim tempVal As Variant, tempKey As String
    
    i = low: j = high
    pivotVal = vals((low + high) \ 2)
    pivotKey = keys((low + high) \ 2)
    
    Do While i <= j
        If ByKey Then
            Do While StrComp(keys(i), pivotKey, vbTextCompare) < 0: i = i + 1: Loop
            Do While StrComp(keys(j), pivotKey, vbTextCompare) > 0: j = j - 1: Loop
        Else
            Do While CompareVariants(vals(i), pivotVal) < 0: i = i + 1: Loop
            Do While CompareVariants(vals(j), pivotVal) > 0: j = j - 1: Loop
        End If
        
        If i <= j Then
            tempVal = vals(i): vals(i) = vals(j): vals(j) = tempVal
            tempKey = keys(i): keys(i) = keys(j): keys(j) = tempKey
            i = i + 1: j = j - 1
        End If
    Loop
    
    If low < j Then QuickSort vals, keys, low, j, ByKey
    If i < high Then QuickSort vals, keys, i, high, ByKey
End Sub

' Compare two variants (string or numeric)
' Compare two variants (string or numeric); returns -1, 0, 1
Private Function CompareVariants(ByVal v1 As Variant, ByVal v2 As Variant) As Integer
    ' Handle Null/Empty explicitly if you might have them
    If IsNull(v1) And IsNull(v2) Then
        CompareVariants = 0: Exit Function
    ElseIf IsNull(v1) Then
        CompareVariants = -1: Exit Function
    ElseIf IsNull(v2) Then
        CompareVariants = 1: Exit Function
    End If

    If IsNumeric(v1) And IsNumeric(v2) Then
        If v1 < v2 Then
            CompareVariants = -1
        ElseIf v1 > v2 Then
            CompareVariants = 1
        Else
            CompareVariants = 0
        End If
    Else
        Dim r As Long
        r = StrComp(CStr(v1), CStr(v2), vbTextCompare)
        If r < 0 Then
            CompareVariants = -1
        ElseIf r > 0 Then
            CompareVariants = 1
        Else
            CompareVariants = 0
        End If
    End If
End Function


' Clear all items
Public Sub Clear()
    Set mColl = New Collection
    Set mKeys = New Collection
End Sub


