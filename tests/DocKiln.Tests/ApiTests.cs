using System;
using System.IO;
using System.Linq;
using DocKiln.Extensibility;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using Xunit;
using static DocKiln.Tests.Docs;

namespace DocKiln.Tests
{
    public class ApiTests
    {
        [Fact]
        public void Static_render_with_files()
        {
            string dir = Path.Combine(Path.GetTempPath(), "dockiln-tests-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(dir);
            try
            {
                string input = Path.Combine(dir, "template.docx");
                string output = Path.Combine(dir, "out.docx");
                File.WriteAllBytes(input, Doc("Hello {{Name}}"));

                DocTemplate.Render(input, new { Name = "file" }, output);

                Assert.Equal("Hello file", Lines(File.ReadAllBytes(output)).Single());
            }
            finally
            {
                Directory.Delete(dir, true);
            }
        }

        [Fact]
        public void Static_render_with_streams()
        {
            using var input = new MemoryStream(Doc("Hello {{Name}}"));
            using var output = new MemoryStream();
            DocTemplate.Render(input, new { Name = "stream" }, output);
            Assert.Equal("Hello stream", Lines(output.ToArray()).Single());
        }

        [Fact]
        public void One_template_renders_many_documents()
        {
            using var t = DocTemplate.Open(new MemoryStream(Doc("{{#each Items}}", "{{this}}", "{{/each}}")));
            foreach (var n in new[] { 3, 1, 0, 2 })
            {
                t.Render(new { Items = Enumerable.Range(1, n).ToArray() });
                using var output = new MemoryStream();
                t.Save(output);
                Assert.Equal(Enumerable.Range(1, n).Select(i => i.ToString()), Lines(output.ToArray()));
            }
        }

        [Fact]
        public void Disposed_template_throws()
        {
            var t = DocTemplate.Open(new MemoryStream(Doc("x")));
            t.Dispose();
            t.Dispose(); // idempotent
            Assert.Throws<ObjectDisposedException>(() => t.Render(new { }));
            Assert.Throws<ObjectDisposedException>(() => t.Validate());
            Assert.Throws<ObjectDisposedException>(() => t.Save(new MemoryStream()));
        }

        [Fact]
        public void Invalid_files_are_rejected_when_opened()
        {
            Assert.Throws<InvalidDataException>(() => DocTemplate.Open(new MemoryStream(new byte[] { 1, 2, 3, 4 })));
            Assert.Throws<ArgumentNullException>(() => DocTemplate.Open((Stream)null!));
            Assert.Throws<ArgumentNullException>(() => DocTemplate.Open((string)null!));
        }

        [Fact]
        public void Dotx_templates_produce_docx_documents()
        {
            byte[] template;
            using (var stream = new MemoryStream())
            {
                using (var doc = WordprocessingDocument.Create(stream, DocumentFormat.OpenXml.WordprocessingDocumentType.Template))
                {
                    var main = doc.AddMainDocumentPart();
                    main.Document = new Document(new Body(P("{{X}}")));
                }
                template = stream.ToArray();
            }

            var output = Render(template, new { X = "ok" });
            using var result = Read(output);
            Assert.Equal(DocumentFormat.OpenXml.WordprocessingDocumentType.Document, result.DocumentType);
            Assert.Equal("ok", Lines(output).Single());
        }

        [Fact]
        public void Tag_handler_extension_point()
        {
            var options = new RenderOptions();
            options.TagHandlers.Add(new ShoutHandler());

            var output = Render(Doc("{{shout:Customer.Name}} {{Customer.Name}} {{img}}"), new { Customer = new { Name = "acme" }, img = "plain" }, options);
            Assert.Equal("ACME! acme plain", Lines(output).Single());
        }

        [Fact]
        public void Tag_handler_failures_are_reported_with_location()
        {
            var options = new RenderOptions();
            options.TagHandlers.Add(new ShoutHandler());
            var ex = Assert.Throws<TemplateException>(() => Render(Doc("{{shout:Missing}}"), new { }, options));
            var error = Assert.Single(ex.Errors);
            Assert.Equal(TemplateErrorKind.HandlerFailed, error.Kind);
            Assert.StartsWith("Body > Paragraph 1", error.Location);
        }

        private sealed class ShoutHandler : ITagHandler
        {
            public string Name => "shout";

            public void Render(TagHandlerContext context)
            {
                if (!context.TryResolve(context.Argument, out var value)) throw new InvalidOperationException("no value for " + context.Argument);
                var run = (Run)context.TemplateRun.CloneNode(true);
                run.GetFirstChild<Text>()!.Text = value?.ToString()?.ToUpperInvariant() + "!";
                context.Output.Add(run);
                Assert.Same(context.MainPart, context.HostPart);
            }
        }
    }
}
