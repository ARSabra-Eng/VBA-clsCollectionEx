Attribute VB_Name = "TestModule"

'Attribute VB_Name = "TestModule"
Option Explicit

'==============================================================
' TestModule - Demo of clsCollectionEx features
'==============================================================

Public Sub Test_clsCollectionEx()
    Dim coll As clsCollectionEx
    Set coll = New clsCollectionEx
    
    Debug.Print "---- Adding Items ----"
    coll.Add "Apple"
    coll.Add "Banana"
    coll.Add "Carrot", "veg1"
    coll.Add "Tomato", "veg2"
    
    Debug.Print "Count: "; coll.Count
    
    Debug.Print "---- Check Exists ----"
    Debug.Print "Has Banana? "; coll.IsContain("Banana")
    Debug.Print "Has Key veg1? "; coll.KeyExists("veg1")
    
    Debug.Print "---- Retrieve ----"
    Debug.Print "Item(1): "; coll.Item(1)
    Debug.Print "Item('veg2'): "; coll.Item("veg2")
    
    Debug.Print "---- Replace ----"
    coll.Replace "Banana", "Mango"
    Debug.Print "Replaced Banana ? Mango, Item(2): "; coll.Item(2)
    
    Debug.Print "---- Remove ----"
    coll.Remove "Apple"
    Debug.Print "Removed Apple, Count: "; coll.Count
    
    Debug.Print "---- ConvertToArray ----"
    Dim arr As Variant, i As Long
    arr = coll.ConvertToArray
    For i = LBound(arr) To UBound(arr)
        Debug.Print "Array(" & i & "): "; arr(i)
    Next i
    
    Debug.Print "---- Unique Values ----"
    Dim uniq As Collection, itm As Variant
    Set uniq = coll.GetUniqueValues
    For Each itm In uniq
        Debug.Print "Unique: "; itm
    Next itm
    
    Debug.Print "---- ConvertToDictionary ----"
    Dim dict As Object, k As Variant
    Set dict = coll.ConvertToDictionary
    For Each k In dict.Keys
        Debug.Print "Dict(" & k & "): "; dict(k)
    Next k
    
    Debug.Print "---- Sorting ----"
    coll.Sort
    For i = 1 To coll.Count
        Debug.Print "Sorted Value: "; coll.Item(i)
    Next i
    
    Debug.Print "---- Clear ----"
    coll.Clear
    Debug.Print "Cleared, Count: "; coll.Count
End Sub

