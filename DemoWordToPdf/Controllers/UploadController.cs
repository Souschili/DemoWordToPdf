using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using Microsoft.AspNetCore.Http;
using Microsoft.AspNetCore.Mvc;
using Syncfusion.DocIO;
using Syncfusion.DocIO.DLS;
using Syncfusion.DocIORenderer;
using System.Diagnostics;

namespace DemoWordToPdf.Controllers
{
    [Route("api/[controller]")]
    [ApiController]
    public class UploadController : ControllerBase
    {
        [HttpPost("page-count")]
        public  IActionResult GetPageCount(IFormFile file)
        {
            using var stream = file.OpenReadStream();
            using var doc = WordprocessingDocument.Open(stream, false);

            var breaks = doc.MainDocumentPart?.Document?
                .Descendants<LastRenderedPageBreak>()
                .Count();

            return Ok(new { pages = breaks + 1 });
        }

        [HttpPost("add-header-footer-and-convert")]
        public async Task<IActionResult> AddHeaderFooterAndConvert(IFormFile file)
        {
            var sw = Stopwatch.StartNew();

            using var inputStream = file.OpenReadStream();
            var memStream = new MemoryStream();
            await inputStream.CopyToAsync(memStream);

            // Шаг 1 — добавляем хедер/футер через OpenXML
            var doc = WordprocessingDocument.Open(memStream, true);
            var mainPart = doc.MainDocumentPart!;
            var body = mainPart.Document!.Body!;

            var sectionProps = body.Elements<SectionProperties>().LastOrDefault()
                ?? body.AppendChild(new SectionProperties());

            var headerPart = mainPart.AddNewPart<HeaderPart>();

            var headerParagraph = GetHeader();

            headerPart.Header = new Header(headerParagraph);
            headerPart.Header.Save();
            sectionProps.PrependChild(new HeaderReference
            {
                Type = HeaderFooterValues.Default,
                Id = mainPart.GetIdOfPart(headerPart)
            });

            var footerPart = mainPart.AddNewPart<FooterPart>();

            var footerParagraph = GetFooter();

            footerPart.Footer = new Footer(footerParagraph!);
            footerPart.Footer.Save();
            sectionProps.PrependChild(new FooterReference
            {
                Type = HeaderFooterValues.Default,
                Id = mainPart.GetIdOfPart(footerPart)
            });

            mainPart.Document.Save();
            doc.Dispose();

            var afterHeaderFooter = sw.ElapsedMilliseconds;

            // Шаг 2 — конвертируем в PDF через SyncFusion
            memStream.Position = 0;
            var wordDoc = new WordDocument(memStream, FormatType.Docx);
            var renderer = new DocIORenderer();
            var pdfDoc = renderer.ConvertToPDF(wordDoc);

            var pdfStream = new MemoryStream();
            pdfDoc.Save(pdfStream);
            pdfDoc.Close(true);
            wordDoc.Close();
            renderer.Dispose();

            var total = sw.ElapsedMilliseconds;
            Console.WriteLine($"Header/Footer: {afterHeaderFooter}ms");
            Console.WriteLine($"PDF conversion: {total - afterHeaderFooter}ms");
            Console.WriteLine($"Total: {total}ms");

            pdfStream.Position = 0;
            return File(pdfStream, "application/pdf", "output.pdf");
        }

        [NonAction]
        private Paragraph GetHeader()
        {
            return new Paragraph(
                new ParagraphProperties(
                    new ParagraphBorders(
                        new BottomBorder
                        {
                            Val = BorderValues.Single,
                            Size = 6,
                            Color = "1A3E6F",
                            Space = 1
                        }
                    ),
                    new Tabs(
                        new TabStop
                        {
                            Val = TabStopValues.Right,
                            Position = 9360
                        }
                    ),
                    new SpacingBetweenLines { After = "120" }
                ),
                // Слева — название компании
                new Run(
                    new RunProperties(
                        new Bold(),
                        new Color { Val = "1A3E6F" },
                        new FontSize { Val = "20" },
                        new RunFonts { Ascii = "Arial", HighAnsi = "Arial" }
                    ),
                    new Text("Dylan Hunt Corp — Tengri Biz Menen")
                ),
                // Таб + дата справа
                new Run(new TabChar()),
                new Run(
                    new RunProperties(
                        new Color { Val = "C0392B" },
                        new FontSize { Val = "18" },
                        new RunFonts { Ascii = "Arial", HighAnsi = "Arial" }
                    ),
                    new Text($"CONFIDENTIAL  |  {DateTime.Now:dd MMM yyyy}")
                )
            );
        }

        [NonAction]
        private Paragraph GetFooter()
        {
            return new Paragraph(
                new ParagraphProperties(
                    new ParagraphBorders(
                        new TopBorder
                        {
                            Val = BorderValues.Single,
                            Size = 4,
                            Color = "CCCCCC",
                            Space = 1
                        }
                    ),
                    new Tabs(
                        new TabStop
                        {
                            Val = TabStopValues.Center,
                            Position = 4680
                        },
                        new TabStop
                        {
                            Val = TabStopValues.Right,
                            Position = 9360
                        }
                    ),
                    new SpacingBetweenLines { Before = "80" }
                ),
                // Слева — копирайт
                new Run(
                    new RunProperties(
                        new Color { Val = "888888" },
                        new FontSize { Val = "16" },
                        new RunFonts { Ascii = "Arial", HighAnsi = "Arial" }
                    ),
                    new Text("© 2026 Nomad Corp. All rights reserved.")
                ),
                // Центр — Page X of Y
                new Run(new TabChar()),
                new Run(
                    new RunProperties(
                        new Color { Val = "555555" },
                        new FontSize { Val = "16" },
                        new RunFonts { Ascii = "Arial", HighAnsi = "Arial" }
                    ),
                    new Text("Page ")
                    { Space = SpaceProcessingModeValues.Preserve }
                ),
                new Run(
                    new RunProperties(
                        new Color { Val = "555555" },
                        new FontSize { Val = "16" },
                        new RunFonts { Ascii = "Arial", HighAnsi = "Arial" }
                    ),
                    new FieldChar { FieldCharType = FieldCharValues.Begin }
                ),
                new Run(
                    new RunProperties(
                        new Color { Val = "555555" },
                        new FontSize { Val = "16" },
                        new RunFonts { Ascii = "Arial", HighAnsi = "Arial" }
                    ),
                    new FieldCode(" PAGE ") { Space = SpaceProcessingModeValues.Preserve }
                ),
                new Run(
                    new RunProperties(
                        new Color { Val = "555555" },
                        new FontSize { Val = "16" },
                        new RunFonts { Ascii = "Arial", HighAnsi = "Arial" }
                    ),
                    new FieldChar { FieldCharType = FieldCharValues.End }
                ),
                new Run(
                    new RunProperties(
                        new Color { Val = "555555" },
                        new FontSize { Val = "16" },
                        new RunFonts { Ascii = "Arial", HighAnsi = "Arial" }
                    ),
                    new Text(" of ") { Space = SpaceProcessingModeValues.Preserve }
                ),
                new Run(
                    new RunProperties(
                        new Color { Val = "555555" },
                        new FontSize { Val = "16" },
                        new RunFonts { Ascii = "Arial", HighAnsi = "Arial" }
                    ),
                    new FieldChar { FieldCharType = FieldCharValues.Begin }
                ),
                new Run(
                    new RunProperties(
                        new Color { Val = "555555" },
                        new FontSize { Val = "16" },
                        new RunFonts { Ascii = "Arial", HighAnsi = "Arial" }
                    ),
                    new FieldCode(" NUMPAGES ") { Space = SpaceProcessingModeValues.Preserve }
                ),
                new Run(
                    new RunProperties(
                        new Color { Val = "555555" },
                        new FontSize { Val = "16" },
                        new RunFonts { Ascii = "Arial", HighAnsi = "Arial" }
                    ),
                    new FieldChar { FieldCharType = FieldCharValues.End }
                ),
                // Справа — версия
                new Run(new TabChar()),
                new Run(
                    new RunProperties(
                        new Color { Val = "888888" },
                        new FontSize { Val = "16" },
                        new RunFonts { Ascii = "Arial", HighAnsi = "Arial" }
                    ),
                    new Text("v1.0.0  |  DRAFT")
                )
            ); 
        }
    }
}
