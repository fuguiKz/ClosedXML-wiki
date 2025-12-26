![Visibility.jpg](images/Comments-Visibility_Visibility.jpg "Visibility.jpg")  

> Note: In ClosedXML 0.96+, the `IXLCell.Comment` property was removed. Use `CreateComment()` to add a comment and `GetComment()` to access an existing one.

```c#
var wb = new XLWorkbook();
var ws = wb.Worksheets.Add("Visibility");

// By default comments are hidden
ws.Cell("A1").SetValue("I have a hidden comment").CreateComment().AddText("Hidden");

// Set the comment as visible
ws.Cell("A2").CreateComment().SetVisible().AddText("Visible");

// The ZOrder on previous comments were 1 and 2 respectively
// here we're explicit about the ZOrder
ws.Cell("A3").CreateComment().SetZOrder(5).SetVisible().AddText("On Top");

// We want this comment to appear underneath the one for A3
// so we set the ZOrder to something lower
var commentA4 = ws.Cell("A4").CreateComment();
commentA4.SetZOrder(4).SetVisible().AddText("Underneath");
commentA4.Style.Alignment.SetVertical(XLDrawingVerticalAlignment.Bottom);

// Alternatively you could set all comments to visible with the following line:
// ws.CellsUsed(true, c => c.HasComment).ForEach(c => c.GetComment().SetVisible());

ws.Columns().AdjustToContents();

wb.SaveAs("CommentsVisibility.xlsx");
```
