![Margins.jpg](images/Comments-Style-Margins_Margins.jpg "Margins.jpg")  

> Note: In ClosedXML 0.96+, the `IXLCell.Comment` property was removed. Use `CreateComment()` to add a comment and `GetComment()` to access an existing one.

```c#
var wb = new XLWorkbook();
var ws = wb.Worksheets.Add("Margins");

var commentA2 = ws.Cell("A2").CreateComment();
commentA2
  .SetVisible()
  .AddText("Lorem ipsum dolor sit amet, adipiscing elit. ").AddNewLine()
  .AddText("Nunc elementum, sapien a ultrices, commodo nisl. ").AddNewLine()
  .AddText("Consequat erat lectus a nisi. Aliquam facilisis.");

commentA2.Style
  .Margins.SetAll(0.25)
  .Size.SetAutomaticSize();

wb.SaveAs("CommentsMargins.xlsx");
```
