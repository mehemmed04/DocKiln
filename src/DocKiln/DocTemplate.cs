using System;
using System.Collections.Generic;
using System.IO;
using DocKiln.Data;
using DocKiln.Engine;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;

namespace DocKiln
{
    /// <summary>
    /// A Word (.docx) template with <c>{{tags}}</c> that can be filled with data.
    /// </summary>
    /// <remarks>
    /// <para>The template is read into memory when opened, so the source file or stream can be closed afterwards.
    /// It is parsed once; <see cref="Render(object?, RenderOptions?)"/> can then be called many times with different data,
    /// each call starting again from the original template.</para>
    /// <para>An instance is not thread-safe. Use one instance per thread, or open the template once per document.</para>
    /// </remarks>
    /// <example>
    /// <code>
    /// using var template = DocTemplate.Open("invoice-template.docx");
    /// template.Render(new { Customer = new { Name = "Acme LLC" }, Total = 390m });
    /// template.Save("invoice.docx");
    /// </code>
    /// </example>
    public sealed class DocTemplate : IDisposable
    {
        private readonly byte[] _template;
        private WordprocessingDocument? _parsed;
        private CompiledTemplate? _compiled;
        private byte[]? _result;
        private bool _disposed;

        private DocTemplate(byte[] template)
        {
            _template = template;
        }

        /// <summary>Opens a template from a .docx file.</summary>
        /// <param name="path">Path of the template file.</param>
        /// <returns>The template, ready to render.</returns>
        /// <exception cref="ArgumentNullException"><paramref name="path"/> is <c>null</c>.</exception>
        /// <exception cref="InvalidDataException">The file is not a valid Word document.</exception>
        public static DocTemplate Open(string path)
        {
            if (path == null) throw new ArgumentNullException(nameof(path));
            return FromBytes(File.ReadAllBytes(path));
        }

        /// <summary>Opens a template from a stream. The stream is read to its end and can be disposed afterwards.</summary>
        /// <param name="stream">A readable stream with the .docx content.</param>
        /// <returns>The template, ready to render.</returns>
        /// <exception cref="ArgumentNullException"><paramref name="stream"/> is <c>null</c>.</exception>
        /// <exception cref="InvalidDataException">The content is not a valid Word document.</exception>
        public static DocTemplate Open(Stream stream)
        {
            if (stream == null) throw new ArgumentNullException(nameof(stream));
            using var copy = new MemoryStream();
            stream.CopyTo(copy);
            return FromBytes(copy.ToArray());
        }

        /// <summary>Renders a template file with data and writes the result to a new file, in one call.</summary>
        /// <param name="templatePath">Path of the template .docx file.</param>
        /// <param name="data">The data: an object, an anonymous object, a dictionary, JSON (see <see cref="TemplateData.FromJson"/>) or <c>null</c>.</param>
        /// <param name="outputPath">Path of the .docx file to create or overwrite.</param>
        /// <param name="options">Rendering options, or <c>null</c> for the defaults.</param>
        /// <exception cref="TemplateException">The template has errors, or the data does not fit it.</exception>
        public static void Render(string templatePath, object? data, string outputPath, RenderOptions? options = null)
        {
            if (outputPath == null) throw new ArgumentNullException(nameof(outputPath));
            using var template = Open(templatePath);
            template.Render(data, options);
            template.Save(outputPath);
        }

        /// <summary>Renders a template stream with data and writes the result to an output stream, in one call.</summary>
        /// <param name="template">A readable stream with the template .docx content.</param>
        /// <param name="data">The data: an object, an anonymous object, a dictionary, JSON (see <see cref="TemplateData.FromJson"/>) or <c>null</c>.</param>
        /// <param name="output">A writable stream that receives the rendered .docx.</param>
        /// <param name="options">Rendering options, or <c>null</c> for the defaults.</param>
        /// <exception cref="TemplateException">The template has errors, or the data does not fit it.</exception>
        public static void Render(Stream template, object? data, Stream output, RenderOptions? options = null)
        {
            if (output == null) throw new ArgumentNullException(nameof(output));
            using var t = Open(template);
            t.Render(data, options);
            t.Save(output);
        }

        /// <summary>
        /// Checks the template syntax without rendering: invalid tags, unclosed or mismatched blocks,
        /// misplaced <c>{{else}}</c> and blocks that cannot be cut out of the document.
        /// </summary>
        /// <returns>The problems found, each with its location; an empty list when the template is valid.</returns>
        public IReadOnlyList<TemplateError> Validate()
        {
            ThrowIfDisposed();
            return EnsureCompiled().Errors.ToArray();
        }

        /// <summary>
        /// Fills the template with <paramref name="data"/>. The result is kept in memory; call <see cref="Save(Stream)"/>
        /// or <see cref="Save(string)"/> to write it. Each call starts again from the original template.
        /// </summary>
        /// <param name="data">The data: an object, an anonymous object, a dictionary, JSON (see <see cref="TemplateData.FromJson"/>) or <c>null</c>.</param>
        /// <param name="options">Rendering options, or <c>null</c> for the defaults.</param>
        /// <exception cref="TemplateException">The template has errors (all are listed), or a value is missing
        /// (with <see cref="MissingValue.Throw"/>) or does not fit its format string.</exception>
        public void Render(object? data, RenderOptions? options = null)
        {
            ThrowIfDisposed();
            options ??= new RenderOptions();

            var compiled = EnsureCompiled();
            if (compiled.Errors.Count > 0) throw new TemplateException(compiled.Errors.ToArray());

            _result = null;
            using var stream = new MemoryStream();
            stream.Write(_template, 0, _template.Length);

            // A .dotx/.dotm template must produce a .docx/.docm document.
            var type = _parsed!.DocumentType;
            if (type == WordprocessingDocumentType.Template || type == WordprocessingDocumentType.MacroEnabledTemplate)
            {
                using var converting = WordprocessingDocument.Open(stream, true);
                converting.ChangeDocumentType(type == WordprocessingDocumentType.Template
                    ? WordprocessingDocumentType.Document
                    : WordprocessingDocumentType.MacroEnabledDocument);
            }

            using (var document = WordprocessingDocument.Open(stream, true))
            {
                var main = document.MainDocumentPart!;
                var renderer = new Renderer(options, ValueAccess.Normalize(data), main);
                foreach (var part in compiled.Parts)
                {
                    var (host, root) = TemplateCompiler.FindPart(main, part.PartKey);
                    if (root != null) renderer.RenderPart(part, root, host!);
                }

                OutputFixer.Fix(document);
            }

            _result = stream.ToArray();
        }

        /// <summary>
        /// Writes the rendered document to <paramref name="output"/>. Before the first
        /// <see cref="Render(object?, RenderOptions?)"/> call, the unchanged template is written.
        /// </summary>
        /// <param name="output">A writable stream.</param>
        public void Save(Stream output)
        {
            ThrowIfDisposed();
            if (output == null) throw new ArgumentNullException(nameof(output));
            var bytes = _result ?? _template;
            output.Write(bytes, 0, bytes.Length);
        }

        /// <summary>
        /// Writes the rendered document to a file, replacing it if it exists. Before the first
        /// <see cref="Render(object?, RenderOptions?)"/> call, the unchanged template is written.
        /// </summary>
        /// <param name="path">Path of the .docx file to write.</param>
        public void Save(string path)
        {
            ThrowIfDisposed();
            if (path == null) throw new ArgumentNullException(nameof(path));
            File.WriteAllBytes(path, _result ?? _template);
        }

        /// <summary>Releases the parsed template.</summary>
        public void Dispose()
        {
            if (_disposed) return;
            _disposed = true;
            _parsed?.Dispose();
            _parsed = null;
            _compiled = null;
            _result = null;
        }

        private static DocTemplate FromBytes(byte[] bytes)
        {
            // Fail early on files that are not Word documents.
            try
            {
                using var stream = new MemoryStream(bytes, writable: false);
                using var document = WordprocessingDocument.Open(stream, false);
                if (document.MainDocumentPart?.Document == null)
                    throw new InvalidDataException("The file is not a Word document: it has no main document part.");
            }
            catch (Exception ex) when (ex is OpenXmlPackageException || ex is FileFormatException || ex is InvalidOperationException || ex is ArgumentException)
            {
                throw new InvalidDataException("The file is not a valid Word (.docx) document: " + ex.Message, ex);
            }

            return new DocTemplate(bytes);
        }

        private CompiledTemplate EnsureCompiled()
        {
            if (_compiled != null) return _compiled;

            var stream = new MemoryStream();
            stream.Write(_template, 0, _template.Length);
            stream.Position = 0;
            _parsed = WordprocessingDocument.Open(stream, true, new OpenSettings { AutoSave = false });
            _compiled = TemplateCompiler.Compile(_parsed);
            return _compiled;
        }

        private void ThrowIfDisposed()
        {
            if (_disposed) throw new ObjectDisposedException(nameof(DocTemplate));
        }
    }
}
