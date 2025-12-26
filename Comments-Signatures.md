![Signatures.jpg](images/Comments-Signatures_Signatures.jpg "Signatures.jpg")  

> Note: In ClosedXML 0.96+, the `IXLCell.Comment` property was removed. Use `CreateComment()` to add a comment and `GetComment()` to access an existing one.

```c#
var wb = new XLWorkbook();
var ws = wb.Worksheets.Add("Signatures");

// By default the signature will be with the logged user
// ws.Cell("A2").CreateComment().AddSignature().AddText("Hello World!");

// You can override this by specifying the comment's author:
ws.Cell("A2").CreateComment()
  .SetAuthor("MDeLeon")
  .AddSignature()
  .AddText("Hello World!");

// Set all comments to visible
ws.CellsUsed(true, c => c.HasComment).ForEach(c => c.GetComment().SetVisible());

wb.SaveAs("CommentsSignatures.xlsx");
```
