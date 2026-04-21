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
        /// <summary>
        /// Подсчёт страниц документа через метки lastRenderedPageBreak.
        /// Метки записываются Word при сохранении файла — отражают реальный layout.
        /// Важно: файл должен быть сохранён через Word, иначе меток не будет и вернёт 1.
        /// </summary>
        [HttpPost("page-count")]
        public IActionResult GetPageCount(IFormFile file)
        {
            using var stream = file.OpenReadStream();
            using var doc = WordprocessingDocument.Open(stream, false);

            var breaks = doc.MainDocumentPart?.Document?
                .Descendants<LastRenderedPageBreak>()
                .Count();

            return Ok(new { pages = breaks + 1 });
        }

        /// <summary>
        /// Добавляет хедер и футер к документу и конвертирует в PDF.
        ///
        /// Ключевой подход: хедер/футер применяется через секцию документа (SectionProperties),
        /// а не через перебор страниц. В формате DOCX страниц как таковых нет —
        /// они результат рендеринга. Секция — это единственное правильное место
        /// для хедера/футера, Word сам применяет их ко всем страницам при рендере.
        ///
        /// Шаг 1 — OpenXML SDK: быстрая XML манипуляция без рендеринга (~500-700ms)
        /// Шаг 2 — SyncFusion: конвертация в PDF (~7-20 сек в зависимости от объёма)
        /// </summary>
        [HttpPost("add-header-footer-and-convert")]
        public async Task<IActionResult> AddHeaderFooterAndConvert(IFormFile file)
        {
            var sw = Stopwatch.StartNew();

            // Копируем входной поток в MemoryStream —
            // нужно для записи и последующей передачи в SyncFusion
            using var inputStream = file.OpenReadStream();
            var memStream = new MemoryStream();
            await inputStream.CopyToAsync(memStream);

            // ── Шаг 1: Добавляем хедер/футер через OpenXML ──────────────────
            // Открываем документ в режиме записи (isEditable: true)
            var doc = WordprocessingDocument.Open(memStream, true);
            var mainPart = doc.MainDocumentPart!;
            var body = mainPart.Document!.Body!;

            // Берём главную секцию документа — она всегда последний элемент Body.
            // Именно здесь хранятся настройки страницы, поля, хедер/футер.
            // Если секции нет (редкий случай) — создаём.
            var sectionProps = body.Elements<SectionProperties>().LastOrDefault()
                ?? body.AppendChild(new SectionProperties());

            // Создаём хедер и регистрируем его как часть документа
            var headerPart = mainPart.AddNewPart<HeaderPart>();
            headerPart.Header = new Header(GetHeader());
            headerPart.Header.Save();

            // Привязываем хедер к секции через HeaderReference
            // Type.Default — применяется ко всем страницам кроме первой (если не задан FirstPage)
            sectionProps.PrependChild(new HeaderReference
            {
                Type = HeaderFooterValues.Default,
                Id = mainPart.GetIdOfPart(headerPart)
            });

            // Аналогично для футера
            var footerPart = mainPart.AddNewPart<FooterPart>();
            footerPart.Footer = new Footer(GetFooter()!);
            footerPart.Footer.Save();
            sectionProps.PrependChild(new FooterReference
            {
                Type = HeaderFooterValues.Default,
                Id = mainPart.GetIdOfPart(footerPart)
            });

            mainPart.Document.Save();

            // Dispose вручную — не через using, чтобы memStream остался живым
            // using закрыл бы поток раньше чем SyncFusion успеет его прочитать
            doc.Dispose();

            var afterHeaderFooter = sw.ElapsedMilliseconds;

            // ── Шаг 2: Конвертация в PDF через SyncFusion ───────────────────
            // Перематываем поток в начало после записи хедера/футера
            memStream.Position = 0;
            var wordDoc = new WordDocument(memStream, FormatType.Docx);
            var renderer = new DocIORenderer();
            var pdfDoc = renderer.ConvertToPDF(wordDoc);

            // Сохраняем PDF в отдельный поток для возврата клиенту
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

        /// <summary>
        /// Хедер документа:
        /// Слева — название компании (жирный, синий)
        /// Справа — гриф и дата (красный)
        /// Линия снизу — визуальный разделитель
        /// </summary>
        [NonAction]
        private Paragraph GetHeader()
        {
            return new Paragraph(
                new ParagraphProperties(
                    // Линия снизу хедера
                    new ParagraphBorders(
                        new BottomBorder
                        {
                            Val = BorderValues.Single,
                            Size = 6,
                            Color = "1A3E6F",
                            Space = 1
                        }
                    ),
                    // Tab stop для выравнивания правой части по краю страницы
                    new Tabs(
                        new TabStop
                        {
                            Val = TabStopValues.Right,
                            Position = 9360 // правый край при полях 1 дюйм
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
                // Переход к правому краю
                new Run(new TabChar()),
                // Справа — гриф и дата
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

        /// <summary>
        /// Футер документа:
        /// Слева — копирайт (серый)
        /// По центру — номер страницы из общего количества (Page X of Y)
        /// Справа — версия документа (серый)
        /// Линия сверху — визуальный разделитель
        ///
        /// PAGE и NUMPAGES — стандартные Word поля, SyncFusion их корректно рендерит в PDF
        /// </summary>
        [NonAction]
        private Paragraph GetFooter()
        {
            return new Paragraph(
                new ParagraphProperties(
                    // Линия сверху футера
                    new ParagraphBorders(
                        new TopBorder
                        {
                            Val = BorderValues.Single,
                            Size = 4,
                            Color = "CCCCCC",
                            Space = 1
                        }
                    ),
                    // Два tab stop: центр страницы и правый край
                    new Tabs(
                        new TabStop
                        {
                            Val = TabStopValues.Center,
                            Position = 4680 // центр при ширине контента 9360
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
                // Переход к центру
                new Run(new TabChar()),
                // "Page " — текст перед номером
                new Run(
                    new RunProperties(
                        new Color { Val = "555555" },
                        new FontSize { Val = "16" },
                        new RunFonts { Ascii = "Arial", HighAnsi = "Arial" }
                    ),
                    new Text("Page ") { Space = SpaceProcessingModeValues.Preserve }
                ),
                // Поле PAGE — текущий номер страницы
                new Run(
                    new RunProperties(new Color { Val = "555555" }, new FontSize { Val = "16" }, new RunFonts { Ascii = "Arial", HighAnsi = "Arial" }),
                    new FieldChar { FieldCharType = FieldCharValues.Begin }
                ),
                new Run(
                    new RunProperties(new Color { Val = "555555" }, new FontSize { Val = "16" }, new RunFonts { Ascii = "Arial", HighAnsi = "Arial" }),
                    new FieldCode(" PAGE ") { Space = SpaceProcessingModeValues.Preserve }
                ),
                new Run(
                    new RunProperties(new Color { Val = "555555" }, new FontSize { Val = "16" }, new RunFonts { Ascii = "Arial", HighAnsi = "Arial" }),
                    new FieldChar { FieldCharType = FieldCharValues.End }
                ),
                // " of " — разделитель
                new Run(
                    new RunProperties(new Color { Val = "555555" }, new FontSize { Val = "16" }, new RunFonts { Ascii = "Arial", HighAnsi = "Arial" }),
                    new Text(" of ") { Space = SpaceProcessingModeValues.Preserve }
                ),
                // Поле NUMPAGES — общее количество страниц
                new Run(
                    new RunProperties(new Color { Val = "555555" }, new FontSize { Val = "16" }, new RunFonts { Ascii = "Arial", HighAnsi = "Arial" }),
                    new FieldChar { FieldCharType = FieldCharValues.Begin }
                ),
                new Run(
                    new RunProperties(new Color { Val = "555555" }, new FontSize { Val = "16" }, new RunFonts { Ascii = "Arial", HighAnsi = "Arial" }),
                    new FieldCode(" NUMPAGES ") { Space = SpaceProcessingModeValues.Preserve }
                ),
                new Run(
                    new RunProperties(new Color { Val = "555555" }, new FontSize { Val = "16" }, new RunFonts { Ascii = "Arial", HighAnsi = "Arial" }),
                    new FieldChar { FieldCharType = FieldCharValues.End }
                ),
                // Переход к правому краю
                new Run(new TabChar()),
                // Справа — версия документа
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