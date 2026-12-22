using System;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using PdfMaker;
using PdfSharp.Pdf;
using PdfSharp.Pdf.IO;
using Xunit;

namespace AllToOnePdf.Tests
{
    public class PdfFileTests : IDisposable
    {
        private readonly string folder = Directory.CreateDirectory(Path.Combine(Path.GetTempPath(), "AllToOnePdfTests-" + Guid.NewGuid())).FullName;

        public void Dispose() => Directory.Delete(folder, true);

        private string One => Path.Combine(folder, "1");
        private string Two => Path.Combine(folder, "2");

        [Fact]
        public void All_pages_go_in_and_keep_their_order()
        {
            new SamplePdf().Page("first").Page("second").Save(One);
            new SamplePdf().Page("third").Save(Two);

            Assert.Equal(new[] { "first", "second", "third", "first", "second" }, Join(One, Two, One).Select(drawing => drawing.Split('(', ')')[1]));
            Assert.Equal(2, Look().Pages);
            Assert.True(Look().IsPdf);
        }

        [Fact]
        public void A_page_keeps_its_size_and_direction()
        {
            new SamplePdf().Page("own", "/MediaBox [0 0 300 400] /CropBox [10 10 290 390] /Rotate 90").Page("shared").Save(One);
            using (var pdf = Open(Joined(One)))
            {
                Assert.Equal(90, pdf.Pages[0].Elements.GetInteger("/Rotate"));
                Assert.Equal((10.0, 10.0, 290.0, 390.0), Box(pdf.Pages[0], "/CropBox"));
                Assert.Equal((0.0, 0.0, 300.0, 400.0), Box(pdf.Pages[0], "/MediaBox"));
                Assert.Equal((0.0, 0.0, 595.0, 842.0), Box(pdf.Pages[1], "/MediaBox"));
                Assert.NotNull(pdf.Pages[1].Elements.GetDictionary("/Resources").Elements.GetDictionary("/Font"));
            }
        }

        [Fact]
        public void A_direction_that_is_written_once_for_all_pages_is_kept()
        {
            var sample = new SamplePdf().Page("all");
            sample.AllPages += " /Rotate 270";
            sample.Save(One);
            using (var pdf = Open(Joined(One)))
                Assert.Equal(270, pdf.Pages[0].Elements.GetInteger("/Rotate"));
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void A_pdf_that_needs_a_password_says_so(bool newKind)
        {
            Protect("open me", newKind);
            Assert.Equal(Problem.Password, Look().Problem);
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void A_pdf_that_opens_without_a_password_goes_in(bool newKind)
        {
            Protect("", newKind);
            Assert.Contains("(hello)", Assert.Single(Join(One)));
        }

        [Fact]
        public void A_damaged_pdf_says_so()
        {
            new SamplePdf().Page("first").Page("second").Save(One);
            var file = File.ReadAllBytes(One);
            File.WriteAllBytes(One, file.Take(file.Length / 2).ToArray());
            Assert.Equal(Problem.Damaged, Look().Problem);

            File.WriteAllText(One, "%PDF-1.7\n");
            Assert.Equal(Problem.Damaged, Look().Problem);

            new SamplePdf().Save(One); // No pages.
            Assert.Equal(Problem.Damaged, Look().Problem);
        }

        // What was added last is lost, and the older version is still complete.
        [Theory]
        [InlineData(60)]
        [InlineData(250)]
        [InlineData(-100)]
        [InlineData(-20)]
        public void A_pdf_that_was_cut_inside_its_last_update_is_damaged(int cut)
        {
            var update = SamplePdf.SaveFilledLater(One);
            Assert.Contains("(Dana) Tj", Assert.Single(Join(One)));
            var file = File.ReadAllBytes(One);
            File.WriteAllBytes(One, file.Take(cut > 0 ? update + cut : file.Length + cut).ToArray());
            Assert.Equal(Problem.Damaged, Look().Problem);
        }

        // Such a file would close Outlook: PDFsharp follows the list without end.
        [Fact]
        public void A_list_of_pages_that_holds_itself_is_damaged()
        {
            new SamplePdf().Page("one").Save(One);
            File.WriteAllText(One, File.ReadAllText(One).Replace("/Kids [4 0 R]", "/Kids [2 0 R]"));
            Assert.Equal(Problem.Damaged, Look().Problem);
        }

        [Fact(Timeout = 10000)]
        public async Task Fields_that_hold_themselves_do_not_take_forever()
        {
            SamplePdf.Form("one", "/FT /Tx /Kids [6 0 R 6 0 R 6 0 R 6 0 R 6 0 R 6 0 R 6 0 R 6 0 R]", null).Save(One);
            var look = await Task.Run(Look);
            Assert.False(look.Signed);
        }

        // Large plans are written small, with a number that says how much to enlarge them.
        [Fact]
        public void A_page_keeps_its_enlargement()
        {
            new SamplePdf().Page("plan", "/UserUnit 10").Page("one").Save(One);
            using (var pdf = Open(Joined(One)))
            {
                Assert.Equal(10, pdf.Pages[0].Elements.GetReal("/UserUnit"));
                Assert.False(pdf.Pages[1].Elements.ContainsKey("/UserUnit"));
            }
        }

        // The page of such a file only says "open this in Adobe Reader". The documents are inside it.
        [Fact]
        public void A_pdf_that_only_holds_other_files_says_so()
        {
            Save("cover", "/Collection << /Type /Collection >>");
            Assert.Equal(Problem.Portfolio, Look().Problem);
        }

        // Layers that the file hides would become visible.
        [Theory]
        [InlineData("/OFF [3 0 R]", true)]
        [InlineData("/BaseState /OFF", true)]
        [InlineData("/OFF []", false)]
        [InlineData("/ON [3 0 R]", false)]
        public void A_pdf_with_hidden_layers_says_so(string settings, bool hidden)
        {
            Save("plan", "/OCProperties << /OCGs [3 0 R] /D << " + settings + " >> >>");
            Assert.Equal(hidden ? Problem.Layers : Problem.None, Look().Problem);
        }

        [Fact]
        public void Two_forms_with_the_same_field_keep_both_texts()
        {
            SamplePdf.Form("one", "/FT /Tx /V (Dana)", SamplePdf.Look("Dana")).Save(One);
            SamplePdf.Form("two", "/FT /Tx /V (Yossi)", SamplePdf.Look("Yossi")).Save(Two);

            using (var pdf = Open(Joined(One, Two)))
            {
                Assert.Contains("(Dana) Tj", SamplePdf.Drawing(pdf.Pages[0]));
                Assert.Contains("(Yossi) Tj", SamplePdf.Drawing(pdf.Pages[1]));
                Assert.DoesNotContain("Dana", SamplePdf.Drawing(pdf.Pages[1]));
                Assert.All(pdf.Pages.Cast<PdfPage>(), page => Assert.False(page.Elements.ContainsKey("/Annots")));
                Assert.False(pdf.Internals.Catalog.Elements.ContainsKey("/AcroForm"));
            }
        }

        [Theory]
        [InlineData("/BBox [0 0 200 20]", "1 0 0 1 50 600 cm")]
        [InlineData("/BBox [0 0 100 10]", "2 0 0 2 50 600 cm")]
        [InlineData("/BBox [10 10 210 30]", "1 0 0 1 40 590 cm")]
        [InlineData("/BBox [0 0 20 200] /Matrix [0 1 -1 0 0 0]", "1 0 0 1 250 600 cm")]
        public void A_mark_is_drawn_in_its_place(string look, string place)
        {
            SamplePdf.Form("one", "/FT /Tx /V (Dana)", SamplePdf.Stream("(Dana) Tj", "/Subtype /Form " + look)).Save(One);
            Assert.Contains("q " + place + " /", Assert.Single(Join(One)));
        }

        // A page that ends turned or enlarged must not move the mark.
        [Fact]
        public void The_page_does_not_change_the_place_of_a_mark()
        {
            SamplePdf.Form("one) Tj ET 5 0 0 5 0 0 cm BT (", "/FT /Tx /V (Dana)", SamplePdf.Look("Dana")).Save(One);
            Assert.Matches(@"(?s)^\s*q\s.*5 0 0 5 0 0 cm.*\bQ\s+q 1 0 0 1 50 600 cm", Assert.Single(Join(One)));
        }

        [Theory]
        [InlineData("Yes", true)]
        [InlineData("Off", false)]
        public void A_tick_is_drawn_only_when_it_is_on(string state, bool drawn)
        {
            var pdf = SamplePdf.Form("one", "/FT /Btn /V /" + state + " /AS /" + state + " /AP << /N << /Yes 7 0 R >> >>", null);
            pdf.Add(SamplePdf.Look("X"));
            pdf.Save(One);
            Assert.Equal(drawn, Assert.Single(Join(One)).Contains("(X) Tj"));
        }

        [Theory]
        [InlineData(2)]
        [InlineData(32)]
        public void A_hidden_field_is_not_drawn(int flag)
        {
            SamplePdf.Form("one", "/FT /Tx /V (secret) /F " + flag, SamplePdf.Look("secret")).Save(One);
            Assert.DoesNotContain("secret", Assert.Single(Join(One)));
        }

        [Fact]
        public void A_filled_field_without_a_drawn_text_is_refused()
        {
            SamplePdf.Form("one", "/FT /Tx /V (Dana)", null).Save(One);
            Assert.Equal(Problem.Form, Look().Problem);

            SamplePdf.Form("one", "/FT /Tx /V (Dana)", SamplePdf.Stream("/Tx BMC EMC", "/Subtype /Form /BBox [0 0 200 20]")).Save(One);
            Assert.Equal(Problem.Form, Look().Problem);

            SamplePdf.Form("one", "/FT /Tx /V (Dana)", SamplePdf.Look("")).Save(One);
            Assert.Equal(Problem.Form, Look().Problem);

            SamplePdf.Form("one", "/FT /Btn /V /Yes", null).Save(One);
            Assert.Equal(Problem.Form, Look().Problem);
        }

        [Theory]
        [InlineData(@"(Dana \(home\)) Tj")]
        [InlineData("[(Da) -20 (na)] TJ")]
        [InlineData("<00440061> Tj")]
        [InlineData("[<0044> 5 <0061>] TJ")]
        public void A_text_can_be_drawn_in_several_ways(string text)
        {
            SamplePdf.Form("one", "/FT /Tx /V (Dana)", SamplePdf.Stream("/Tx BMC BT /F1 12 Tf " + text + " ET EMC", "/BBox [0 0 200 20]")).Save(One);
            Assert.Equal(Problem.None, Look().Problem);
        }

        // The value says "ticked", and there is no picture of a tick to draw.
        [Theory]
        [InlineData("/V /Yes", "Yes", "", true)]
        [InlineData("/V /Yes /AS /Yes", "On", "", true)]
        [InlineData("/V /Yes /AS /Off", "Yes", "/NeedAppearances true", true)]
        [InlineData("/V /Yes /AS /Off", "Yes", "", false)]
        [InlineData("/V /Yes /AS /Yes", "Yes", "/NeedAppearances true", false)]
        [InlineData("/V /Other /AS /Off", "Yes", "/NeedAppearances true", false)]
        [InlineData("", "Yes", "", false)]
        public void A_tick_that_is_not_drawn_is_refused(string value, string picture, string form, bool refused)
        {
            var pdf = SamplePdf.Form("one", "/FT /Btn " + value + " /AP << /N << /" + picture + " 7 0 R >> >>", null, form);
            pdf.Add(SamplePdf.Look("X"));
            pdf.Save(One);
            Assert.Equal(refused ? Problem.Form : Problem.None, Look().Problem);
        }

        // Adobe Reader draws these by itself. In the joined file they would be gone, and one of them may be a signature.
        [Theory]
        [InlineData("/Subtype /FreeText /Contents (I agree, Dana)")]
        [InlineData("/Subtype /Ink /InkList [[60 605 100 615 140 602]]")]
        [InlineData("/Subtype /Stamp /Name /Approved")]
        [InlineData("/Subtype /Line /L [50 600 250 620]")]
        [InlineData("/Subtype /Square")]
        public void A_mark_without_a_picture_of_its_own_is_refused(string mark)
        {
            SamplePdf.Mark("contract", mark, null).Save(One);
            Assert.Equal(Problem.Form, Look().Problem);
        }

        // "Draw the fields again": the text that is drawn now may be an old one.
        [Fact]
        public void A_filled_field_that_asks_to_be_drawn_again_is_refused()
        {
            SamplePdf.Form("one", "/FT /Tx /V (Dana)", SamplePdf.Look("Yossi"), "/NeedAppearances true").Save(One);
            Assert.Equal(Problem.Form, Look().Problem);
        }

        // The value and the kind of a field can be written once, above its boxes.
        [Fact]
        public void A_value_that_is_written_above_the_box_counts_too()
        {
            var pdf = new SamplePdf { Catalog = "/AcroForm << /Fields [7 0 R] >>" };
            pdf.Page("one", "/Annots [6 0 R]");
            pdf.Add("<< /Type /Annot /Subtype /Widget /Parent 7 0 R /Rect [50 600 250 620] >>");
            pdf.Add("<< /FT /Tx /T (name) /V (Dana) /Kids [6 0 R] >>");
            pdf.Save(One);
            Assert.Equal(Problem.Form, Look().Problem);
        }

        [Fact]
        public void An_empty_form_goes_in()
        {
            SamplePdf.Form("one", "/FT /Tx /V ()", null, "/NeedAppearances true").Save(One);
            Assert.Equal(Problem.None, Look().Problem);
            SamplePdf.Form("one", "/FT /Btn /V /Off", null).Save(One);
            Assert.Equal(Problem.None, Look().Problem);
        }

        // Its page says "please wait": only Adobe Reader can draw the form.
        [Fact]
        public void A_form_that_only_adobe_can_draw_is_refused()
        {
            Save("Please wait", "/NeedsRendering true");
            Assert.Equal(Problem.Form, Look().Problem);
            Save("Please wait", "/AcroForm << /XFA (form) /Fields [] >>");
            Assert.Equal(Problem.Form, Look().Problem);
        }

        [Fact]
        public void A_text_that_uses_the_fonts_of_the_form_keeps_them()
        {
            SamplePdf.Form("one", "/FT /Tx /V (Dana)", SamplePdf.Stream("BT /Helv 12 Tf (Dana) Tj ET", "/BBox [0 0 200 20]"),
                "/DR << /Font << /Helv 3 0 R >> >>").Save(One);
            using (var pdf = Open(Joined(One)))
            {
                var pieces = pdf.Pages[0].Elements.GetDictionary("/Resources").Elements.GetDictionary("/XObject");
                var piece = pieces.Elements.GetDictionary(pieces.Elements.Keys.Single());
                Assert.NotNull(piece.Elements.GetDictionary("/Resources").Elements.GetDictionary("/Font").Elements.GetDictionary("/Helv"));
                Assert.Equal("/Form", piece.Elements.GetName("/Subtype"));
            }
        }

        [Fact]
        public void A_stamp_is_kept()
        {
            SamplePdf.Mark("one", "/Subtype /Stamp", SamplePdf.Look("PAID")).Save(One);
            Assert.Contains("(PAID) Tj", Assert.Single(Join(One)));
            Assert.False(Look().HasExtras);
        }

        [Fact]
        public void A_signed_pdf_is_known()
        {
            SamplePdf.Form("one", "/FT /Sig /V << /Type /Sig /Contents (x) >>", SamplePdf.Look("Signed by Dana")).Save(One);
            Assert.True(Look().Signed);
            Assert.Contains("(Signed by Dana) Tj", Assert.Single(Join(One)));

            SamplePdf.Form("one", "/FT /Sig", null).Save(One);
            Assert.False(Look().Signed);
        }

        [Theory]
        [InlineData("/Subtype /Text /Contents (a note)", true, true)]
        [InlineData("/Subtype /Highlight /Contents (a note)", true, true)]
        [InlineData("/Subtype /Highlight", true, false)]
        [InlineData("/Subtype /FileAttachment", true, true)]
        [InlineData("/Subtype /Highlight", false, true)]
        [InlineData("/Subtype /Link /A << /S /URI /URI (https://example.com) >>", false, false)]
        public void What_stays_behind_is_known(string mark, bool look, bool extras)
        {
            SamplePdf.Mark("one", mark, look ? SamplePdf.Look("icon") : null).Save(One);
            Assert.Equal(extras, Look().HasExtras);
        }

        [Fact]
        public void Files_inside_the_pdf_stay_behind_and_it_is_known()
        {
            Save("invoice", "/Names << /EmbeddedFiles << /Names [(a.xml) 3 0 R] >> >>");
            Assert.True(Look().HasExtras);
        }

        // Both pages use one list of pieces, written once.
        [Fact]
        public void Pages_that_share_their_settings_do_not_mix_their_marks()
        {
            var pdf = new SamplePdf { AllPages = "/MediaBox [0 0 595 842] /Resources << /Font << /F1 3 0 R >> /XObject 8 0 R >>" };
            pdf.Page("one", "/Annots [9 0 R]").Page("two", "/Annots [10 0 R]");
            pdf.Add("<< /Mark1 11 0 R >>");
            pdf.Add("<< /Subtype /Stamp /Rect [50 600 250 620] /AP << /N 12 0 R >> >>");
            pdf.Add("<< /Subtype /Stamp /Rect [50 600 250 620] /AP << /N 13 0 R >> >>");
            pdf.Add(SamplePdf.Look("own"));
            pdf.Add(SamplePdf.Look("PAID"));
            pdf.Add(SamplePdf.Look("SENT"));
            pdf.Save(One);
            using (var made = Open(Joined(One)))
            {
                Assert.Equal("PAID", Placed(made.Pages[0]));
                Assert.Equal("SENT", Placed(made.Pages[1]));
            }
        }

        private static string Placed(PdfPage page)
        {
            var drawing = SamplePdf.Drawing(page);
            var name = drawing.Substring(0, drawing.IndexOf(" Do", StringComparison.Ordinal)).Split(' ').Last();
            return drawing.Substring(drawing.IndexOf(name + ": ", StringComparison.Ordinal)).Split('(', ')')[1];
        }

        private void Save(string text, string catalog)
        {
            var pdf = new SamplePdf { Catalog = catalog };
            pdf.Page(text).Save(One);
        }

        private void Protect(string password, bool newKind)
        {
            new SamplePdf().Page("hello").Save(Two);
            using (var pdf = PdfReader.Open(Two, PdfDocumentOpenMode.Modify))
            {
                if (newKind)
                    pdf.SecurityHandler.SetEncryptionToV5();
                else
                    pdf.SecurityHandler.SetEncryptionToV2With128Bits();
                pdf.SecuritySettings.UserPassword = password;
                pdf.SecuritySettings.OwnerPassword = "owner";
                pdf.SecuritySettings.PermitModifyDocument = false;
                pdf.Save(One);
            }
        }

        private static (double, double, double, double) Box(PdfPage page, string name)
        {
            var box = page.Elements.GetRectangle(name);
            return (box.X1, box.Y1, box.X2, box.Y2);
        }

        private FileReport Look() => new Maker().Look(One);

        private string Joined(params string[] files)
        {
            var maker = new Maker();
            maker.Begin();
            foreach (var file in files)
                Assert.Equal(Problem.None, maker.Add(file, 0));
            var result = Path.Combine(folder, "result");
            maker.Save(result);
            return result;
        }

        private string[] Join(params string[] files)
        {
            using (var pdf = Open(Joined(files)))
                return pdf.Pages.Cast<PdfPage>().Select(SamplePdf.Drawing).ToArray();
        }

        private static PdfDocument Open(string path) => PdfReader.Open(path, PdfDocumentOpenMode.Import);
    }
}
