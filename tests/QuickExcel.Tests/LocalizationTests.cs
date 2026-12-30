using System.ComponentModel.DataAnnotations;
using System.Globalization;
using System.IO.Compression;
using System.Reflection;
using System.Resources;
using System.Text;
using System.Threading;
using QuickExcel.Import;
using QuickExcel.Internal.Metadata;
using QuickExcel.Internal.OpenXml;
using QuickExcel.Tests.Models;

namespace QuickExcel.Tests;

[CollectionDefinition("Localization")]
public class LocalizationCollection
{
    // ExcelStrings.Language 是进程级状态。全局切换用例必须独占运行，避免其他测试恰好读到过渡值。
    public static bool DisableParallelization { get; } = true;
}

[Collection("Localization")]
public class LocalizationTests
{
    private static readonly string[] Keys =
    {
        "TemplateSheetEmpty", "RequiredColumnMissing", "SetterFailed", "ValidationFailed",
        "RowDisplay", "ImportFailed", "ImportFailedOnRow", "ImportErrorToString",
        "NotBase64Image", "NotAnImage", "CannotConvert", "ExportValueNotSequence",
        "CannotInferColumns", "ImageDataEmpty", "NotValidXlsx", "WorkbookDeclaresNoWorksheets",
        "WorksheetPartMissing", "WorkbookHasNoWorksheets", "SheetNotFound",
        "TemplateWorksheetPartMissing", "TemplateNoContentTypes", "MultipleCollectionsInRow",
        "RenderedNoSheetData", "InvalidMergeColumn"
    };

    [Fact]
    public void default_language_is_simplified_chinese()
    {
        Assert.Equal(ExcelLanguage.SimplifiedChinese, ExcelStrings.DefaultLanguage);
        Assert.Equal(ExcelLanguage.SimplifiedChinese, ExcelStrings.Language);
        Assert.Equal("模板工作表为空。", ExcelStrings.Get("TemplateSheetEmpty"));
        Assert.Equal("简体中文", ExcelStrings.DisplayName(ExcelLanguage.SimplifiedChinese));
    }

    [Fact]
    public void every_key_is_translated_in_all_three_languages()
    {
        foreach (var key in Keys)
        {
            foreach (var language in ExcelStrings.Available)
            {
                var text = ExcelStrings.Get(key, language);
                Assert.False(string.IsNullOrEmpty(text), $"{key}/{language} 为空");
                Assert.NotEqual(key, text); // a missing satellite must never leak the key itself
            }
        }
    }

    [Theory]
    [InlineData(ExcelLanguage.SimplifiedChinese, "工作表中找不到必需列")]
    [InlineData(ExcelLanguage.TraditionalChinese, "活頁簿中找不到必要欄")]
    [InlineData(ExcelLanguage.English, "Required column '工号' was not found")]
    public void import_template_error_follows_selected_language(ExcelLanguage language, string expected)
    {
        byte[] bytes;
        using (var source = new MemoryStream())
        {
            Excel.SaveAs(source, new[] { new { 姓名 = "张三" } });
            bytes = source.ToArray();
        }

        using var scope = ExcelStrings.UseLanguage(language);
        using var stream = new MemoryStream(bytes);
        var result = Excel.Import<Employee>(stream);
        Assert.Single(result.TemplateErrors);
        Assert.Contains(expected, result.TemplateErrors[0]);
    }

    [Fact]
    public void error_to_string_and_exception_messages_follow_selected_language()
    {
        var error = new ImportError
        {
            RowNumber = 7,
            FieldName = "Id",
            Header = "工号",
            Message = "bad"
        };

        Assert.Equal("第7行 [工号]：bad", error.ToString());
        Assert.Equal("第7行导入失败：bad",
            new QuickExcelImportException(new[] { error }).Message);

        using (ExcelStrings.UseLanguage(ExcelLanguage.TraditionalChinese))
        {
            Assert.Equal("第7列 [工号]：bad", error.ToString());
            Assert.Equal("第7列匯入失敗：bad",
                new QuickExcelImportException(new[] { error }).Message);
        }

        using (ExcelStrings.UseLanguage(ExcelLanguage.English))
        {
            Assert.Equal("row 7 [工号]: bad", error.ToString());
            Assert.Equal("Import failed on row 7: bad",
                new QuickExcelImportException(new[] { error }).Message);
            Assert.Equal("Import failed.", new QuickExcelImportException(Array.Empty<ImportError>()).Message);
        }
    }

    [Fact]
    public void export_argument_exceptions_are_localized()
    {
        Assert.Equal("导出值必须是序列（或 ExcelSheet）。",
            Assert.Throws<ArgumentException>(() => Excel.SaveAs(new MemoryStream(), 42)).Message);
        Assert.Equal("无法推断列：字典序列为空或没有键。请传入显式表头或改用 POCO。",
            Assert.Throws<ArgumentException>(() =>
                Excel.SaveAs(new MemoryStream(), new List<IDictionary<string, object?>>())).Message);

        using (ExcelStrings.UseLanguage(ExcelLanguage.English))
        {
            Assert.Equal("Export value must be a sequence (or ExcelSheet).",
                Assert.Throws<ArgumentException>(() => Excel.SaveAs(new MemoryStream(), 42)).Message);
            Assert.Equal(
                "Cannot infer columns: the dictionary sequence is empty or has no keys. Pass an explicit header or use POCOs.",
                Assert.Throws<ArgumentException>(() =>
                    Excel.SaveAs(new MemoryStream(), new List<IDictionary<string, object?>>())).Message);
        }
    }

    [Fact]
    public void excel_image_empty_data_exception_is_localized()
    {
        Assert.StartsWith("图片数据为空。",
            Assert.Throws<ArgumentException>(() => new ExcelImage(Array.Empty<byte>())).Message);

        using (ExcelStrings.UseLanguage(ExcelLanguage.English))
        {
            Assert.StartsWith("Image data is empty.",
                Assert.Throws<ArgumentException>(() => new ExcelImage(Array.Empty<byte>())).Message);
        }
    }

    [Fact]
    public void package_reader_exceptions_are_localized()
    {
        using (ExcelStrings.UseLanguage(ExcelLanguage.English))
        {
            var invalid = new MemoryStream(EmptyZip());
            Assert.Equal("Not a valid xlsx: xl/workbook.xml missing.",
                Assert.Throws<InvalidDataException>(() => Excel.GetSheetNames(invalid)).Message);

            var noSheets = new MemoryStream(ZipBytes(("xl/workbook.xml",
                "<?xml version=\"1.0\"?><workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><sheets></sheets></workbook>")));
            Assert.Equal("Workbook declares no worksheets.",
                Assert.Throws<InvalidDataException>(() => Excel.GetSheetNames(noSheets)).Message);

            var valid = ValidWorkbookBytes();
            var missingPart = new MemoryStream(RemoveEntry(valid, "xl/worksheets/sheet1.xml"));
            Assert.Equal("Worksheet part 'xl/worksheets/sheet1.xml' missing.",
                Assert.Throws<InvalidDataException>(() =>
                    Excel.Query(missingPart, options: new ImportOptions { SheetName = "Sheet1" }).ToList()).Message);

            var missingSheet = new MemoryStream(valid);
            Assert.Equal("Sheet 'missing' not found.",
                Assert.Throws<InvalidOperationException>(() =>
                    Excel.Query(missingSheet, options: new ImportOptions { SheetName = "missing" }).ToList()).Message);

            using var zip = new ZipArchive(new MemoryStream(), ZipArchiveMode.Create, true);
            var reader = typeof(XlsxPackageReader)
                .GetConstructor(BindingFlags.NonPublic | BindingFlags.Instance, null, new[] { typeof(ZipArchive) }, null)!
                .Invoke(new object[] { zip });
            var resolve = typeof(XlsxPackageReader).GetMethod("ResolveSheet", new[] { typeof(string) })!;
            var emptyWorkbook = Assert.Throws<TargetInvocationException>(() => resolve.Invoke(reader, new object?[] { null }));
            Assert.IsType<InvalidOperationException>(emptyWorkbook.InnerException);
            Assert.Equal("Workbook has no worksheets.", emptyWorkbook.InnerException!.Message);
        }
    }

    [Fact]
    public void value_conversion_exceptions_are_localized()
    {
        using (ExcelStrings.UseLanguage(ExcelLanguage.English))
        {
            var badNumber = Excel.GetAsByteArray(new List<IDictionary<string, object?>>
            {
                new Dictionary<string, object?> { ["工号"] = "abc", ["姓名"] = "张三" },
            });
            var numberError = Assert.Single(
                Excel.Import<Employee>(new MemoryStream(badNumber), new ImportOptions { MaxRows = 1 }).Errors);
            Assert.Equal("cannot convert \"abc\" to Int32", numberError.Message);

            var notImage = Excel.GetAsByteArray(new List<IDictionary<string, object?>>
            {
                new Dictionary<string, object?> { ["名称"] = "x", ["图片"] = "plain text" },
            });
            var imageError = Assert.Single(
                Excel.Import<Photo>(new MemoryStream(notImage), new ImportOptions { MaxRows = 1 }).Errors);
            Assert.Equal("cell is not an image", imageError.Message);

            var notBase64 = Excel.GetAsByteArray(new List<IDictionary<string, object?>>
            {
                new Dictionary<string, object?> { ["名称"] = "x", ["缩略图"] = "%%%" },
            });
            var base64Error = Assert.Single(
                Excel.Import<BytePhoto>(new MemoryStream(notBase64), new ImportOptions { MaxRows = 1 }).Errors);
            Assert.Equal("cell is not valid base64 image data", base64Error.Message);
        }
    }

    [Fact]
    public void import_validation_and_setter_errors_are_localized()
    {
        using (ExcelStrings.UseLanguage(ExcelLanguage.English))
        {
            var setterBytes = Excel.GetAsByteArray(new List<IDictionary<string, object?>>
            {
                new Dictionary<string, object?> { ["Name"] = "ok", ["Bad"] = "boom" },
            });
            var setterError = Assert.Single(
                Excel.Import<SetterThrowsRow>(new MemoryStream(setterBytes)).Errors);
            Assert.Equal("setter failed: setter-boom", setterError.Message);

            var validationBytes = Excel.GetAsByteArray(new List<IDictionary<string, object?>>
            {
                new Dictionary<string, object?> { ["Name"] = "ok" },
            });
            var validationError = Assert.Single(
                Excel.Import<NullValidationRow>(new MemoryStream(validationBytes)).Errors);
            Assert.Equal("validation failed", validationError.Message);
        }
    }

    [Fact]
    public void template_exceptions_are_localized()
    {
        using (ExcelStrings.UseLanguage(ExcelLanguage.English))
        {
            var emptyTemplate = EmptySheetWorkbookBytes();
            using (var data = new MemoryStream(ValidWorkbookBytes()))
            using (var template = new MemoryStream(emptyTemplate))
            {
                Assert.Equal("Template sheet is empty.",
                    Assert.Throws<InvalidDataException>(() => Excel.ImportByTemplate<Employee>(data, template)).Message);
            }

            var noContentTypes = RemoveEntry(ValidWorkbookBytes(), "[Content_Types].xml");
            using (var output = new MemoryStream())
            using (var template = new MemoryStream(noContentTypes))
            {
                Assert.Equal("Template has no [Content_Types].xml.",
                    Assert.Throws<InvalidDataException>(() =>
                        Excel.SaveAsByTemplate(output, template, new Dictionary<string, object?>())).Message);
            }

            var missingTemplateSheet = RemoveEntry(ValidWorkbookBytes(), "xl/worksheets/sheet1.xml");
            using (var output = new MemoryStream())
            using (var template = new MemoryStream(missingTemplateSheet))
            {
                Assert.Equal("Template worksheet part 'xl/worksheets/sheet1.xml' is missing.",
                    Assert.Throws<InvalidDataException>(() =>
                        Excel.SaveAsByTemplate(output, template, new Dictionary<string, object?>())).Message);
            }

            var multiCollectionTemplate = Excel.GetAsByteArray(new List<IDictionary<string, object?>>
            {
                new Dictionary<string, object?> { ["A"] = "{{a.Id}} {{b.Name}}" },
            });
            using (var output = new MemoryStream())
            using (var template = new MemoryStream(multiCollectionTemplate))
            {
                var failure = Assert.Throws<QuickExcelTemplateException>(() => Excel.SaveAsByTemplate(
                    output,
                    template,
                    new Dictionary<string, object?>
                    {
                        ["a"] = new List<SimpleRow> { new SimpleRow { Id = 1, Name = "A" } },
                        ["b"] = new List<SimpleRow> { new SimpleRow { Id = 2, Name = "B" } },
                    }));
                Assert.Equal("Row 2: multiple collections in one template row are not supported ('a' and 'b').",
                    failure.Message);
            }

            var split = typeof(TemplateEngine)
                .GetMethod("SplitAtEmptySheetData", BindingFlags.Static | BindingFlags.NonPublic)!;
            var noPlaceholder = Assert.Throws<TargetInvocationException>(() => split.Invoke(null, new object[] { "<worksheet/>" }));
            Assert.IsType<InvalidDataException>(noPlaceholder.InnerException);
            Assert.Equal("Rendered worksheet has no empty <sheetData/> placeholder.",
                noPlaceholder.InnerException!.Message);
        }
    }

    [Fact]
    public void published_culture_and_pattern_hardening_is_ported()
    {
        var neutral = typeof(ExcelStrings).Assembly
            .GetCustomAttributes(typeof(NeutralResourcesLanguageAttribute), inherit: false)
            .Cast<NeutralResourcesLanguageAttribute>()
            .Single();
        Assert.Equal("zh-Hans", neutral.CultureName);

        Assert.Equal("zh-Hans", ExcelStrings.CultureOf(ExcelLanguage.SimplifiedChinese).Name);
        Assert.Equal("zh-Hant", ExcelStrings.CultureOf(ExcelLanguage.TraditionalChinese).Name);
        Assert.Equal("en", ExcelStrings.CultureOf(ExcelLanguage.English).Name);

        Assert.Same(ExcelStrings.Get("CannotConvert"), ExcelStrings.Get("CannotConvert"));
        Assert.Equal("__missing_resource_key__", ExcelStrings.Get("__missing_resource_key__"));
    }

    [Theory]
    [InlineData(ExcelLanguage.SimplifiedChinese, "zh-Hans")]
    [InlineData(ExcelLanguage.TraditionalChinese, "zh-Hant")]
    [InlineData(ExcelLanguage.English, "en")]
    public void bcl_supplied_validation_aligns_thread_ui_culture(ExcelLanguage language, string expectedCulture)
    {
        var sentinel = new CultureInfo("fr");
        var previous = CultureInfo.CurrentUICulture;
        BclMessageRow.CapturedUICulture = null;
        try
        {
            CultureInfo.CurrentUICulture = sentinel;
            byte[] bytes = Excel.GetAsByteArray(new[] { new Dictionary<string, object?> { ["Value"] = 2 } });
            using (ExcelStrings.UseLanguage(language))
                Excel.Import<BclMessageRow>(new MemoryStream(bytes));
        }
        finally
        {
            CultureInfo.CurrentUICulture = previous;
        }

        Assert.Equal(expectedCulture, BclMessageRow.CapturedUICulture?.Name);
    }

    [Fact]
    public void model_supplied_validation_does_not_touch_thread_ui_culture()
    {
        var sentinel = new CultureInfo("fr");
        var previous = CultureInfo.CurrentUICulture;
        FixedMessageRow.CapturedUICulture = null;
        try
        {
            CultureInfo.CurrentUICulture = sentinel;
            byte[] bytes = Excel.GetAsByteArray(new[] { new Dictionary<string, object?> { ["Value"] = 2 } });
            using (ExcelStrings.UseLanguage(ExcelLanguage.English))
                Excel.Import<FixedMessageRow>(new MemoryStream(bytes));
        }
        finally
        {
            CultureInfo.CurrentUICulture = previous;
        }

        Assert.Equal("fr", FixedMessageRow.CapturedUICulture?.Name);
    }

    [Fact]
    public void global_switch_applies_until_reset_and_scopes_do_not_leak()
    {
        var original = ExcelStrings.Language;
        try
        {
            ExcelStrings.Language = ExcelLanguage.English;
            Assert.Equal("Template sheet is empty.", ExcelStrings.Get("TemplateSheetEmpty"));

            using (ExcelStrings.UseLanguage(ExcelLanguage.TraditionalChinese))
                Assert.Equal("範本工作表為空。", ExcelStrings.Get("TemplateSheetEmpty"));

            Assert.Equal("Template sheet is empty.", ExcelStrings.Get("TemplateSheetEmpty"));

            ExcelStrings.Reset();
            Assert.Equal(ExcelLanguage.SimplifiedChinese, ExcelStrings.Language);
            Assert.Equal("模板工作表为空。", ExcelStrings.Get("TemplateSheetEmpty"));
        }
        finally
        {
            ExcelStrings.Language = original;
        }
    }

    [Fact]
    public void display_names_cover_all_languages()
    {
        Assert.Equal(new[] { "简体中文", "繁體中文", "English" },
            ExcelStrings.Available.Select(ExcelStrings.DisplayName).ToArray());
        Assert.Equal(new[] { ExcelLanguage.SimplifiedChinese, ExcelLanguage.TraditionalChinese, ExcelLanguage.English },
            ExcelStrings.Available);
    }

    private static byte[] ValidWorkbookBytes()
    {
        using var stream = new MemoryStream();
        Excel.SaveAs(stream, new[] { new SimpleRow { Id = 1, Name = "张三" } });
        return stream.ToArray();
    }

    private static byte[] EmptyZip() => ZipBytes();

    private static byte[] ZipBytes(params (string Name, string Content)[] entries)
    {
        using var stream = new MemoryStream();
        using (var zip = new ZipArchive(stream, ZipArchiveMode.Create, true))
        {
            foreach (var (name, content) in entries)
            {
                var entry = zip.CreateEntry(name);
                using var writer = new StreamWriter(entry.Open(), new UTF8Encoding(false));
                writer.Write(content);
            }
        }
        return stream.ToArray();
    }

    private static byte[] EmptySheetWorkbookBytes() => ZipBytes(
        ("[Content_Types].xml",
            "<?xml version=\"1.0\"?><Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"/>"),
        ("_rels/.rels",
            "<?xml version=\"1.0\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"/>"),
        ("xl/workbook.xml",
            "<?xml version=\"1.0\"?><workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><sheets><sheet name=\"Sheet1\" sheetId=\"1\"/></sheets></workbook>"),
        ("xl/worksheets/sheet1.xml",
            "<?xml version=\"1.0\"?><worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><sheetData/></worksheet>"));

    private static byte[] RemoveEntry(byte[] bytes, string name)
    {
        using var source = new MemoryStream(bytes);
        using var output = new MemoryStream();
        using (var sourceZip = new ZipArchive(source, ZipArchiveMode.Read, true))
        using (var outputZip = new ZipArchive(output, ZipArchiveMode.Create, true))
        {
            foreach (var entry in sourceZip.Entries)
            {
                if (string.Equals(entry.FullName, name, StringComparison.OrdinalIgnoreCase))
                    continue;

                var copied = outputZip.CreateEntry(entry.FullName);
                using var sourceStream = entry.Open();
                using var targetStream = copied.Open();
                sourceStream.CopyTo(targetStream);
            }
        }
        return output.ToArray();
    }

    public sealed class SimpleRow
    {
        public int Id { get; set; }
        public string Name { get; set; } = "";
    }

    public sealed class SetterThrowsRow
    {
        public string Name { get; set; } = "";
        public string Bad { get => ""; set => throw new InvalidCastException("setter-boom"); }
    }

    public sealed class NullValidationRow : IValidatableObject
    {
        [Required]
        public string Name { get; set; } = "";

        public IEnumerable<ValidationResult> Validate(ValidationContext validationContext)
            => new[] { new ValidationResult(null, new[] { nameof(Name) }) };
    }

    public sealed class BclMessageRow : IValidatableObject
    {
        public static CultureInfo? CapturedUICulture;

        [Range(0, 1)]
        public int Value { get; set; }

        public IEnumerable<ValidationResult> Validate(ValidationContext validationContext)
        {
            CapturedUICulture = CultureInfo.CurrentUICulture;
            return Array.Empty<ValidationResult>();
        }
    }

    public sealed class FixedMessageRow : IValidatableObject
    {
        public static CultureInfo? CapturedUICulture;

        [Range(0, 1, ErrorMessage = "fixed range error")]
        public int Value { get; set; }

        public IEnumerable<ValidationResult> Validate(ValidationContext validationContext)
        {
            CapturedUICulture = CultureInfo.CurrentUICulture;
            return Array.Empty<ValidationResult>();
        }
    }
}
