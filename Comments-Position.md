![Position.jpg](images/Comments-Position_Position.jpg "Position.jpg")  

> Note: In ClosedXML 0.96+, the `IXLCell.Comment` property was removed. Use `CreateComment()` to add a comment and `GetComment()` to access an existing one.

```c#
var wb = new XLWorkbook();
var ws = wb.Worksheets.Add("Position");

ws.Columns().Width = 10;

var commentA1 = ws.Cell("A1").CreateComment();
commentA1.AddText("This is an unusual place for a comment...");
commentA1.Position
  .SetColumn(3) // Starting from the third column
  .SetColumnOffset(5) // The comment will start in the middle of the third column
  .SetRow(5) // Starting from the fifth row
  .SetRowOffset(7.5); // The comment will start in the middle of the fifth row

// Set all comments to visible
ws.CellsUsed(true, c => c.HasComment).ForEach(c => c.GetComment().SetVisible());

wb.SaveAs("CommentsPosition.xlsx");
```
