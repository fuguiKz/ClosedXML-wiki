![Size.jpg](images/Comments-Style-Size_Size.jpg "Size.jpg")  

> Note: In ClosedXML 0.96+, the `IXLCell.Comment` property was removed. Use `CreateComment()` to add a comment and `GetComment()` to access an existing one.

```c#
var wb = new XLWorkbook();
var ws = wb.Worksheets.Add("Size");

// Automatic size is a copy of the property comment.Style.Alignment.AutomaticSize
// I created the duplicate because it makes more sense for it to be in Size
// but Excel has it under the Alignment tab.
var commentA2 = ws.Cell("A2").CreateComment();
commentA2.AddText("Things are very tight around here.");
commentA2.Style.Size.SetAutomaticSize();

var commentA4 = ws.Cell("A4").CreateComment();
commentA4.AddText("Different size");
commentA4.Style
  .Size.SetHeight(30) // The height is set in the same units as row.Height
  .Size.SetWidth(30); // The width is set in the same units as row.Width

// Set all comments to visible
ws.CellsUsed(true, c => c.HasComment).ForEach(c => c.GetComment().SetVisible());

wb.SaveAs("CommentsSize.xlsx");
```
