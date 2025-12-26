![Protection.jpg](images/Comments-Style-Protection_Protection.jpg "Protection.jpg")  

> Note: In ClosedXML 0.96+, the `IXLCell.Comment` property was removed. Use `CreateComment()` to add a comment and `GetComment()` to access an existing one.

```c#
var wb = new XLWorkbook();
var ws = wb.Worksheets.Add("Protection");

ws.Cell("A1").CreateComment().Style
  .Protection.SetLocked(false)
  .Protection.SetLockText(false);

wb.SaveAs("CommentsProtection.xlsx");
```
