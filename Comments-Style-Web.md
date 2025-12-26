![Web.jpg](images/Comments-Style-Web_Web.jpg "Web.jpg")  

> Note: In ClosedXML 0.96+, the `IXLCell.Comment` property was removed. Use `CreateComment()` to add a comment and `GetComment()` to access an existing one.

```c#
var wb = new XLWorkbook();
var ws = wb.Worksheets.Add("Web");

ws.Cell("A1").CreateComment().Style.Web.AlternateText = "The alternate text in case you need it.";

wb.SaveAs("CommentsWeb.xlsx");
```
