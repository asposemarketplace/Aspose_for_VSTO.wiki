**ODP** is a file extension for a presentation file format used by **OpenOffice.org** in the OASIS Open Document standard.

The **Open Document Format** (ODF) is an **XML-based** open source file format for saving and exchanging text, spreadsheets, charts, and presentations.

Besides ODP, the most commonly encountered OpenDocuments extensions include:

* ODT for text files
* ODC for charts
* ODS for spreadsheets
* ODG for graphics
* ODF for formulas or other mathematical equations.

```

       //Conversion to ODP
       public static void  ConvertedToOdp()
        {
            //Instantiate a Presentation object that represents a presentation file
            using (PresentationEx pres = new PresentationEx("ConversionFromPresentation.pptx"))
            {

                //Saving the PPTX presentation to PPTX format
                pres.Save("ConvertedToOdp", Aspose.Slides.Export.SaveFormat.Odp);
            }
        }
       
        //Conversion from ODP
        public static void  ConvertedFromOdp()
        {
             //Instantiate a Presentation object that represents a presentation file
           using(PresentationEx pres = new PresentationEx("OpenOfficePresentation.odp"))
           {

               //Saving the PPTX presentation to PPTX format
              pres.Save("ConvertedFromOdp",Aspose.Slides.Export.SaveFormat.Pptx);
           }
        }

```

**Download**

* [Sample Code](https://github.com/asposemarketplace/Aspose_for_VSTO/releases/download/9/Conversion.from.ODP.to.PPTX.Aspose.Slides.zip)
