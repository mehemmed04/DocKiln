using System.Runtime.CompilerServices;

// The test project exercises internals directly.
[assembly: InternalsVisibleTo("DocKiln.Tests")]

// Reserved for a future add-on package that plugs in tag handlers (images, barcodes, ...)
// through the internal ITagHandler extension point.
[assembly: InternalsVisibleTo("DocKiln.Pro")]
