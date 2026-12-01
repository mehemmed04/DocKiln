using System;
using System.Collections.Generic;
using Xunit;

namespace DocKiln.Tests
{
    public class JsonParserTests
    {
        [Fact]
        public void Parses_all_value_kinds()
        {
            var value = TemplateData.FromJson(@"{""s"":""a\""b\\c\/\n\u0041\ud83d\ude00"",""i"":-12,""d"":1.50,""e"":1e3,""big"":123456789012345678901234567890123,""t"":true,""f"":false,""n"":null,""a"":[1,[2]],""o"":{}}");
            var o = Assert.IsAssignableFrom<IDictionary<string, object?>>(value);

            Assert.Equal("a\"b\\c/\nA\U0001F600", o["s"]);
            Assert.Equal(-12L, o["i"]);
            Assert.Equal(1.50m, o["d"]);
            Assert.Equal("1.50", ((decimal)o["d"]!).ToString(System.Globalization.CultureInfo.InvariantCulture));
            Assert.Equal(1000m, o["e"]);
            Assert.IsType<double>(o["big"]);
            Assert.Equal(true, o["t"]);
            Assert.Equal(false, o["f"]);
            Assert.Null(o["n"]);
            var a = Assert.IsType<List<object?>>(o["a"]);
            Assert.Equal(1L, a[0]);
            Assert.Empty(Assert.IsType<Dictionary<string, object?>>(o["o"]));
        }

        [Theory]
        [InlineData("")]
        [InlineData("{")]
        [InlineData("{\"a\":}")]
        [InlineData("{a:1}")]
        [InlineData("[1,]")]
        [InlineData("01")]
        [InlineData("1.")]
        [InlineData("\"tab\tinside\"")]
        [InlineData("\"\\x\"")]
        [InlineData("tru")]
        [InlineData("{} x")]
        public void Rejects_invalid_json(string json)
        {
            Assert.Throws<FormatException>(() => TemplateData.FromJson(json));
        }

        [Fact]
        public void Error_message_has_line_and_column()
        {
            var ex = Assert.Throws<FormatException>(() => TemplateData.FromJson("{\n  \"a\": 1,\n  \"b\": x\n}"));
            Assert.Contains("line 3", ex.Message);
        }

        [Fact]
        public void Rejects_extremely_deep_nesting()
        {
            Assert.Throws<FormatException>(() => TemplateData.FromJson(new string('[', 1000) + new string(']', 1000)));
        }

        [Fact]
        public void Null_argument()
        {
            Assert.Throws<ArgumentNullException>(() => TemplateData.FromJson(null!));
        }
    }
}
