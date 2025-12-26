![Alignment.jpg](images/Comments-Style-Alignment_Alignment.jpg "Alignment.jpg")  

> Note: In ClosedXML 0.96+, the `IXLCell.Comment` property was removed. Use `CreateComment()` to add a comment and `GetComment()` to access an existing one.

```c#
var wb = new XLWorkbook();
var ws = wb.Worksheets.Add("Alignment");

var commentA1 = ws.Cell("A1").CreateComment();

// Automagically adjust the size of the comment to fit the contents
commentA1.Style.Alignment.SetAutomaticSize();
commentA1.AddText("Things are pretty tight around here");

// Default values
ws.Cell("A3").CreateComment()
  .AddText("Default Alignments:").AddNewLine()
  .AddText("Vertical = Top").AddNewLine()
  .AddText("Horizontal = Left").AddNewLine()
  .AddText("Orientation = Left to Right");

// Let's change the alignments
var commentA8 = ws.Cell("A8").CreateComment();
commentA8
  .AddText("Vertical = Bottom").AddNewLine()
  .AddText("Horizontal = Right");
commentA8.Style
  .Alignment.SetVertical(XLDrawingVerticalAlignment.Bottom)
  .Alignment.SetHorizontal(XLDrawingHorizontalAlignment.Right);

// And now the orientation...
var commentD3 = ws.Cell("D3").CreateComment();
commentD3.AddText("Orientation = Bottom to Top");
commentD3.Style
  .Alignment.SetOrientation(XLDrawingTextOrientation.BottomToTop)
  .Alignment.SetAutomaticSize();

var commentE3 = ws.Cell("E3").CreateComment();
commentE3.AddText("Orientation = Top to Bottom");
commentE3.Style
  .Alignment.SetOrientation(XLDrawingTextOrientation.TopToBottom)
  .Alignment.SetAutomaticSize();

var commentF3 = ws.Cell("F3").CreateComment();
commentF3.AddText("Orientation = Vertical");
commentF3.Style
  .Alignment.SetOrientation(XLDrawingTextOrientation.Vertical)
  .Alignment.SetAutomaticSize();

// Set all comments to visible
ws.CellsUsed(true, c => c.HasComment).ForEach(c => c.GetComment().SetVisible());

wb.SaveAs("CommentsAlignment.xlsx");
```
