using System;
using System.Collections.Generic;
using System.Globalization;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;

namespace DocKiln.Extensibility
{
    /// <summary>
    /// Extension point for tags of the form <c>{{name:argument}}</c>, for example <c>{{img:Logo}}</c> or
    /// <c>{{qr:Invoice.Url}}</c>. Internal for now: add-on packages get access through InternalsVisibleTo.
    /// A handler is registered in <see cref="RenderOptions.TagHandlers"/>; when a value tag's name matches
    /// <see cref="Name"/> (ignoring case) and the tag has an argument, the handler renders it instead of the normal value logic.
    /// </summary>
    internal interface ITagHandler
    {
        /// <summary>The tag name, e.g. <c>img</c>.</summary>
        string Name { get; }

        /// <summary>Renders the tag by adding elements (usually runs) to <see cref="TagHandlerContext.Output"/>.</summary>
        void Render(TagHandlerContext context);
    }

    /// <summary>Everything a tag handler needs to render one tag occurrence.</summary>
    internal sealed class TagHandlerContext
    {
        private readonly Func<string, (bool Found, object? Value)> _resolve;

        public TagHandlerContext(
            string argument,
            string rawTag,
            Run templateRun,
            OpenXmlPart hostPart,
            MainDocumentPart mainPart,
            CultureInfo culture,
            IList<OpenXmlElement> output,
            string location,
            Func<string, (bool Found, object? Value)> resolve)
        {
            Argument = argument;
            RawTag = rawTag;
            TemplateRun = templateRun;
            HostPart = hostPart;
            MainPart = mainPart;
            Culture = culture;
            Output = output;
            Location = location;
            _resolve = resolve;
        }

        /// <summary>The text after the colon, e.g. <c>Logo</c> in <c>{{img:Logo}}</c>.</summary>
        public string Argument { get; }

        /// <summary>The tag as written in the template.</summary>
        public string RawTag { get; }

        /// <summary>The run that held the tag; clone its properties to keep the formatting.</summary>
        public Run TemplateRun { get; }

        /// <summary>The output part being rendered (main document, a header, ...). Add image parts here.</summary>
        public OpenXmlPart HostPart { get; }

        /// <summary>The output document's main part.</summary>
        public MainDocumentPart MainPart { get; }

        /// <summary>The formatting culture of this render.</summary>
        public CultureInfo Culture { get; }

        /// <summary>Where the rendered elements go.</summary>
        public IList<OpenXmlElement> Output { get; }

        /// <summary>The tag location, for error messages.</summary>
        public string Location { get; }

        /// <summary>Resolves a data path (same syntax as in tags) in the current scope.</summary>
        public bool TryResolve(string path, out object? value)
        {
            var (found, v) = _resolve(path);
            value = v;
            return found;
        }
    }
}
