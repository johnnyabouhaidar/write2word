using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using System;

class Program
{
    static void Main()
    {
        string filePath = "TemplateWithPlaceholders.docx";

        // Create a new document
        using (WordprocessingDocument wordDoc = WordprocessingDocument.Create(filePath, DocumentFormat.OpenXml.WordprocessingDocumentType.Document))
        {
            MainDocumentPart mainPart = wordDoc.AddMainDocumentPart();
            mainPart.Document = new Document();
            Body body = new Body();

            // Title
            //body.Append(new Paragraph(new Run(new Text("Project Report"))) { ParagraphProperties = new ParagraphProperties(new ParagraphStyleId() { Val = "Title" }) });

            // Add placeholder paragraphs
            body.Append(CreateMixedBoldParagraph("Ref No: ","***ref number***"));
            body.Append(CreateMixedBoldParagraph("Date: ", "***date***"));
            body.Append(CreateMixedBoldParagraph("Classification: ", "***classification***"));
            body.Append(new Paragraph(new Run(new Break())));
            
            body.Append(CreateMixedBoldParagraph("To: ", "***to***"));
            body.Append(new Paragraph(new Run(new Break())));
            body.Append(CreateMixedBoldParagraph("After compliments,", ""));
            body.Append(new Paragraph(new Run(new Break())));
            body.Append(CreateUnderlinedCenteredParagraph("Subject:***subject***"));
            body.Append(new Paragraph(new Run(new Break())));
            body.Append(CreateStyledParagraph("Draft your response here...",false,false,false,"FF0000"));
            body.Append(new Paragraph(new Run(new Break())));
            body.Append(CreateMixedBoldParagraph("Yours Sincerely,", ""));
            body.Append(new Paragraph(new Run(new Break())));
            body.Append(CreateMixedBoldParagraph("***User***", ""));
            body.Append(CreateMixedBoldParagraph("***Position***", ""));
            body.Append(new Paragraph(new Run(new Break())));
            body.Append(CreateMixedBoldParagraph("***Copy to:***", "***copy to***"));


            mainPart.Document.Append(body);
            mainPart.Document.Save();
        }

        Console.WriteLine("Word document created successfully.");
    }

    static Paragraph CreateParagraph(string text)
    {
        return new Paragraph(new Run(new Text(text)));
    }

    static Paragraph CreateHeading(string text)
    {
        return new Paragraph(
            new ParagraphProperties(new ParagraphStyleId() { Val = "Heading1" }),
            new Run(new Text(text))
        );
    }

    static Paragraph CreateMixedBoldParagraph(string boldText, string normalText)
    {
        // Normal text run
        Run normalRun = new Run(new Text(normalText));

        // Bold text run
        RunProperties boldProps = new RunProperties(new Bold());
        Run boldRun = new Run(boldProps, new Text(boldText));

        // Combine runs into one paragraph
        return new Paragraph(boldRun, normalRun);
    }

    static Paragraph CreateUnderlinedCenteredParagraph(string text)
    {
        // Set run properties: underline
        RunProperties runProps = new RunProperties();
        RunProperties boldProps = new RunProperties(new Bold());
        runProps.Append(new Underline() { Val = UnderlineValues.Single });

        // Create run with text
        Run run = new Run();
        run.Append(runProps);
        run.Append(boldProps);
        run.Append(new Text(text));

        // Set paragraph properties: center alignment
        ParagraphProperties paraProps = new ParagraphProperties();
        paraProps.Append(new Justification() { Val = JustificationValues.Center });

        // Combine everything into paragraph
        Paragraph paragraph = new Paragraph();
        paragraph.Append(paraProps);
        paragraph.Append(run);

        return paragraph;
    }

    static Paragraph CreateStyledParagraph(string text, bool bold = false, bool underline = false, bool centered = false, string hexColor = "FF0000")
    {
        // Create run properties
        RunProperties runProps = new RunProperties();

        if (bold)
            runProps.Append(new Bold());

        if (underline)
            runProps.Append(new Underline() { Val = UnderlineValues.Single });

        if (!string.IsNullOrEmpty(hexColor))
            runProps.Append(new Color() { Val = hexColor }); // "FF0000" = red

        // Create the run
        Run run = new Run();
        run.Append(runProps);
        run.Append(new Text(text));

        // Paragraph properties
        Paragraph paragraph = new Paragraph();
        if (centered)
        {
            ParagraphProperties paraProps = new ParagraphProperties(
                new Justification() { Val = JustificationValues.Center }
            );
            paragraph.Append(paraProps);
        }

        paragraph.Append(run);
        return paragraph;
    }
}