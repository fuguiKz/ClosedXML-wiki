![Properties.jpg](images/Comments-Style-Properties_Properties.jpg "Properties.jpg")  

> Note: In ClosedXML 0.96+, the `IXLCell.Comment` property was removed. Use `CreateComment()` to add a comment and `GetComment()` to access an existing one.

```c#
var wb = new XLWorkbook();
var ws = wb.Worksheets.Add("Properties");

ws.Cell("A1").CreateComment().Style.Properties.Positioning = XLDrawingAnchor.Absolute;
ws.Cell("A2").CreateComment().Style.Properties.Positioning = XLDrawingAnchor.MoveAndSizeWithCells;
ws.Cell("A3").CreateComment().Style.Properties.Positioning = XLDrawingAnchor.MoveWithCells;

wb.SaveAs("CommentsProperties.xlsx");
```
