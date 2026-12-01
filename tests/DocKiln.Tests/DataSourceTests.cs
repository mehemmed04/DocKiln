using System;
using System.Collections;
using System.Collections.Generic;
using System.Data;
using System.Dynamic;
using System.Globalization;
using System.Linq;
using System.Text.Json;
using System.Text.Json.Nodes;
using Xunit;
using static DocKiln.Tests.Docs;

namespace DocKiln.Tests
{
    public class DataSourceTests
    {
        private static readonly byte[] Template = Doc(
            "{{Customer.Name}} / {{Customer.Address.City}}",
            "{{#each Items}}{{@number}}. {{Name}} {{Qty}} x {{Price:N2}}{{/each}}",
            "{{#if Paid}}paid{{else}}due{{/if}}");

        private static readonly RenderOptions Options = new RenderOptions { Culture = CultureInfo.InvariantCulture };

        private static readonly string[] Expected =
        {
            "Acme / Baku",
            "1. Consulting 2 x 150.00",
            "2. Support 1 x 90.50",
            "paid",
        };

        private const string Json = @"{
            ""Customer"": { ""Name"": ""Acme"", ""Address"": { ""City"": ""Baku"" } },
            ""Items"": [
                { ""Name"": ""Consulting"", ""Qty"": 2, ""Price"": 150 },
                { ""Name"": ""Support"", ""Qty"": 1, ""Price"": 90.5 }
            ],
            ""Paid"": true
        }";

        public sealed class Customer
        {
            public string Name { get; set; } = "";

            public Address Address { get; set; } = new Address();
        }

        public sealed class Address
        {
            public string City = ""; // a public field
        }

        public sealed class Line
        {
            public string Name { get; set; } = "";

            public int Qty { get; set; }

            public decimal Price { get; set; }
        }

        public sealed class Invoice
        {
            public Customer Customer { get; set; } = new Customer();

            public List<Line> Items { get; set; } = new List<Line>();

            public bool Paid { get; set; }
        }

        public record LineRecord(string Name, int Qty, decimal Price);

        [Fact]
        public void Poco()
        {
            var data = new Invoice
            {
                Customer = new Customer { Name = "Acme", Address = new Address { City = "Baku" } },
                Items = { new Line { Name = "Consulting", Qty = 2, Price = 150m }, new Line { Name = "Support", Qty = 1, Price = 90.5m } },
                Paid = true,
            };
            Assert.Equal(Expected, Lines(Render(Template, data, Options)));
        }

        [Fact]
        public void Anonymous_types_and_records()
        {
            var data = new
            {
                Customer = new { Name = "Acme", Address = new { City = "Baku" } },
                Items = new[] { new LineRecord("Consulting", 2, 150m), new LineRecord("Support", 1, 90.5m) },
                Paid = true,
            };
            Assert.Equal(Expected, Lines(Render(Template, data, Options)));
        }

        [Fact]
        public void Dictionaries()
        {
            var data = new Dictionary<string, object?>
            {
                ["Customer"] = new Dictionary<string, object?> { ["Name"] = "Acme", ["Address"] = new Dictionary<string, string> { ["City"] = "Baku" } },
                ["Items"] = new List<Dictionary<string, object?>>
                {
                    new Dictionary<string, object?> { ["Name"] = "Consulting", ["Qty"] = 2, ["Price"] = 150m },
                    new Dictionary<string, object?> { ["Name"] = "Support", ["Qty"] = 1, ["Price"] = 90.5m },
                },
                ["Paid"] = true,
            };
            Assert.Equal(Expected, Lines(Render(Template, data, Options)));
        }

        [Fact]
        public void Hashtable_and_read_only_dictionary()
        {
            var table = new Hashtable { ["Name"] = "Acme" };
            IReadOnlyDictionary<string, object?> readOnly = new System.Collections.ObjectModel.ReadOnlyDictionary<string, object?>(new Dictionary<string, object?> { ["X"] = 1 });
            var output = Render(Doc("{{T.Name}} {{R.X}}"), new { T = table, R = readOnly });
            Assert.Equal("Acme 1", Lines(output).Single());
        }

        [Fact]
        public void ExpandoObject()
        {
            dynamic customer = new ExpandoObject();
            customer.Name = "Acme";
            customer.Address = new { City = "Baku" };
            dynamic data = new ExpandoObject();
            data.Customer = customer;
            data.Items = new[] { new { Name = "Consulting", Qty = 2, Price = 150m }, new { Name = "Support", Qty = 1, Price = 90.5m } };
            data.Paid = true;

            Assert.Equal(Expected, Lines(Render(Template, (object)data, Options)));
        }

        [Fact]
        public void Json_text_via_TemplateData()
        {
            Assert.Equal(Expected, Lines(Render(Template, TemplateData.FromJson(Json), Options)));
        }

        [Fact]
        public void JsonElement_and_JsonDocument()
        {
            using var document = JsonDocument.Parse(Json);
            Assert.Equal(Expected, Lines(Render(Template, document, Options)));
            Assert.Equal(Expected, Lines(Render(Template, document.RootElement, Options)));
        }

        [Fact]
        public void JsonNode()
        {
            var node = System.Text.Json.Nodes.JsonNode.Parse(Json)!;
            Assert.Equal(Expected, Lines(Render(Template, node, Options)));
        }

        [Fact]
        public void JsonElement_nested_in_a_poco()
        {
            using var document = JsonDocument.Parse(Json);
            var data = new { Payload = document.RootElement };
            var output = Render(Doc("{{Payload.Customer.Name}} {{Payload.Items[1].Price:N2}} {{Payload.Items.Count}}"), data, Options);
            Assert.Equal("Acme 90.50 2", Lines(output).Single());
        }

        [Fact]
        public void Json_dates_can_be_formatted()
        {
            var data = TemplateData.FromJson(@"{ ""Date"": ""2026-11-30T10:00:00"" }");
            Assert.Equal("30.11.2026", Lines(Render(Doc("{{Date:dd.MM.yyyy}}"), data)).Single());
        }

        [Fact]
        public void DataTable_and_DataRow()
        {
            var table = new DataTable();
            table.Columns.Add("Name", typeof(string));
            table.Columns.Add("Qty", typeof(int));
            table.Columns.Add("Price", typeof(decimal));
            table.Rows.Add("Consulting", 2, 150m);
            table.Rows.Add("Support", 1, 90.5m);
            table.Rows.Add("Empty", DBNull.Value, DBNull.Value);

            var output = Render(Doc("{{#each Items}}{{Name}}:{{Qty}}:{{Price:N2}}{{/each}}", "{{Items[0].Name}}"), new { Items = table }, Options);
            Assert.Equal(new[] { "Consulting:2:150.00", "Support:1:90.50", "Empty::", "Consulting" }, Lines(output));
        }

        [Fact]
        public void Lazy_enumerables_are_iterated_once_per_loop()
        {
            int calls = 0;
            IEnumerable<int> Numbers()
            {
                calls++;
                yield return 1;
                yield return 2;
            }

            var output = Render(Doc("{{#each N}}{{this}}{{/each}}"), new { N = Numbers() });
            Assert.Equal(new[] { "1", "2" }, Lines(output));
            Assert.Equal(1, calls);
        }

        [Fact]
        public void Getter_exceptions_name_the_property()
        {
            var ex = Assert.Throws<InvalidOperationException>(() => Render(Doc("{{Broken}}"), new Throwing()));
            Assert.Contains("Broken", ex.Message);
        }

        public sealed class Throwing
        {
            public string Broken => throw new NotSupportedException("boom");
        }
    }
}
