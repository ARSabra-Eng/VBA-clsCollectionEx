# clsCollectionEx – Extended VBA Collection Class

A drop-in replacement for the native VBA `Collection` object with powerful extensions:
- Add with optional keys
- Remove / Replace by key, index, or value
- Check if item or key exists
- Convert to Array or Dictionary
- Extract unique values
- Sort by value or key
- Clear collection

---

## 🚀 Installation
1. Open the VBA Editor (Alt+F11).
2. Import `clsCollectionEx.cls` (`File → Import File…`).
3. (Optional) Import `TestModule.bas` to run demos.

---

## 📖 Usage Examples

### Add Items
```vb
Dim coll As clsCollectionEx
Set coll = New clsCollectionEx

coll.Add "Apple"
coll.Add "Carrot", "veg1"


 