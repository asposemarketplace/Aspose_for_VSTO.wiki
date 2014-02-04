### VSTO Words ###

```

            Word.Application wordApp = Application;
            wordApp.Documents.Open(mypath+"Add Picture.doc");
            //Add picture to Doc
            this.Application.Selection.InlineShapes.AddPicture("download.jpg");
```

### Aspose Words ###

```
            Document doc = new Document();
            DocumentBuilder builder = new DocumentBuilder(doc);
            //Add picture
            builder.InsertImage(MyDir + "download.jpg");
            
            doc.Save("Adding Picture.doc");

```

**Download**

* [Sample Code](https://github.com/asposemarketplace/Aspose_for_VSTO/releases/download/2/Add.Picture.Aspose.Words.zip)
