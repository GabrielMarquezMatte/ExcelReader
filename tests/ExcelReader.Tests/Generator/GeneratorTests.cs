using System.Collections.Immutable;
using System.Reflection;
using ExcelReader.Generator;
using ExcelReader.Tests.Writer.Styles;
using Microsoft.CodeAnalysis;
using Microsoft.CodeAnalysis.CSharp;
using Microsoft.CodeAnalysis.Emit;

namespace ExcelReader.Tests.Generator
{
    public class GeneratorTests
    {
        private static (ImmutableCompilationResult Result, ImmutableArray<Diagnostic> GeneratorDiagnostics) RunGenerator(string source)
        {
            (ImmutableCompilationResult result, ImmutableArray<Diagnostic> diagnostics, string _) = RunGeneratorWithSource(source);
            return (result, diagnostics);
        }

        private static (ImmutableCompilationResult Result, ImmutableArray<Diagnostic> GeneratorDiagnostics, string GeneratedSource) RunGeneratorWithSource(string source)
        {
            SyntaxTree tree = CSharpSyntaxTree.ParseText(source);
            MetadataReference[] references = [.. AppDomain.CurrentDomain.GetAssemblies()
                .Where(static a => !a.IsDynamic && !string.IsNullOrEmpty(a.Location))
                .Select(static a => (MetadataReference)MetadataReference.CreateFromFile(a.Location))];
            var compilation = CSharpCompilation.Create(
                "ExcelReader.Generator.Tests.Compilation",
                [tree],
                references,
                new CSharpCompilationOptions(OutputKind.DynamicallyLinkedLibrary));

            ISourceGenerator[] generators = [new ExcelRowMapGenerator().AsSourceGenerator()];
            GeneratorDriver driver = CSharpGeneratorDriver.Create(generators);
            _ = driver.RunGeneratorsAndUpdateCompilation(compilation, out Compilation outputCompilation, out ImmutableArray<Diagnostic> generatorDiagnostics);
            string generatedSource = string.Join("\n----\n", outputCompilation.SyntaxTrees.Skip(1).Select(static t => t.ToString()));
            return (new ImmutableCompilationResult((CSharpCompilation)outputCompilation), generatorDiagnostics, generatedSource);
        }

        private readonly struct ImmutableCompilationResult
        {
            private readonly CSharpCompilation _compilation;

            internal ImmutableCompilationResult(CSharpCompilation compilation)
            {
                _compilation = compilation;
            }

            internal EmitResult Emit()
            {
                using var ms = new MemoryStream();
                return _compilation.Emit(ms);
            }

            internal (EmitResult Emit, byte[] AssemblyBytes) EmitToBytes()
            {
                using var ms = new MemoryStream();
                EmitResult emit = _compilation.Emit(ms);
                return (emit, ms.ToArray());
            }
        }

        [Fact]
        public void NonPartialTypeReportsEXR001()
        {
            const string source = """
                using ExcelReader.Core.Parser;

                namespace GeneratorTests.NotPartial
                {
                    [ExcelSerializable]
                    public class Model
                    {
                        public string Name { get; set; } = "";
                    }
                }
                """;
            (_, ImmutableArray<Diagnostic> diagnostics) = RunGenerator(source);
            Diagnostic diagnostic = Assert.Single(diagnostics);
            Assert.Equal("EXR001", diagnostic.Id);
            Assert.Equal(DiagnosticSeverity.Error, diagnostic.Severity);
        }

        [Theory]
        [InlineData("partial interface", "interface")]
        [InlineData("partial struct", "struct")]
        [InlineData("partial record", "record")]
        [InlineData("partial record struct", "record struct")]
        public void ModelNestedInContainerKindCompiles(string declaration, string keyword)
        {
            string source = $$"""
                using ExcelReader.Core.Parser;

                namespace GeneratorTests.ContainerKinds
                {
                    public {{declaration}} Container{{(keyword.StartsWith("record", StringComparison.Ordinal) ? "()" : "")}}
                    {
                        [ExcelSerializable]
                        public partial class Model
                        {
                            public string Name { get; set; } = "";
                        }
                    }
                }
                """;
            (ImmutableCompilationResult result, ImmutableArray<Diagnostic> diagnostics) = RunGenerator(source);
            Assert.Empty(diagnostics);
            Assert.Empty(result.Emit().Diagnostics.Where(static d => d.Severity == DiagnosticSeverity.Error));
        }

        [Theory]
        [InlineData("file partial class Model")]
        [InlineData("file partial class Outer { [ExcelSerializable] public partial class Model")]
        public void FileLocalModelReportsEXR010(string declaration)
        {
            string close = declaration.Contains("Outer", StringComparison.Ordinal) ? " }" : "";
            string source = $$"""
                using ExcelReader.Core.Parser;

                namespace GeneratorTests.FileLocal
                {
                    {{(declaration.Contains("Outer", StringComparison.Ordinal) ? "" : "[ExcelSerializable]")}}
                    {{declaration}}
                    {
                        public string Name { get; set; } = "";
                    }{{close}}
                }
                """;
            (_, ImmutableArray<Diagnostic> diagnostics) = RunGenerator(source);
            Diagnostic diagnostic = Assert.Single(diagnostics);
            Assert.Equal("EXR010", diagnostic.Id);
            Assert.Equal(DiagnosticSeverity.Error, diagnostic.Severity);
        }

        [Fact]
        public void NonPartialContainingTypeReportsEXR002()
        {
            const string source = """
                using ExcelReader.Core.Parser;

                namespace GeneratorTests.NonPartialContainer
                {
                    public class Outer
                    {
                        [ExcelSerializable]
                        public partial class Model
                        {
                            public string Name { get; set; } = "";
                        }
                    }
                }
                """;
            (_, ImmutableArray<Diagnostic> diagnostics) = RunGenerator(source);
            Diagnostic diagnostic = Assert.Single(diagnostics);
            Assert.Equal("EXR002", diagnostic.Id);
            Assert.Equal(DiagnosticSeverity.Error, diagnostic.Severity);
        }

        [Fact]
        public void PartialTypeWithSupportedPropertiesEmitsNoDiagnostics()
        {
            const string source = """
                using ExcelReader.Core.Parser;

                namespace GeneratorTests.Happy
                {
                    [ExcelSerializable]
                    public partial class Model
                    {
                        public string Name { get; set; } = "";
                        public int Age { get; set; }
                        [ExcelIgnore]
                        public string Ignored { get; set; } = "";
                    }
                }
                """;
            (ImmutableCompilationResult result, ImmutableArray<Diagnostic> diagnostics) = RunGenerator(source);
            Assert.Empty(diagnostics);
            EmitResult emit = result.Emit();
            Assert.True(emit.Success, string.Join(Environment.NewLine, emit.Diagnostics.Select(static d => d.ToString())));
        }

        [Fact]
        public void TypesWhoseNamesFlattenAlikeGetDistinctSourceFiles()
        {
            const string source = """
                using ExcelReader.Core.Parser;

                namespace A
                {
                    [ExcelSerializable]
                    public partial class B_C
                    {
                        public int Value { get; set; }
                    }

                    public partial class B
                    {
                        [ExcelSerializable]
                        public partial class C
                        {
                            public int Value { get; set; }
                        }
                    }
                }

                namespace A.B_
                {
                    [ExcelSerializable]
                    public partial class C
                    {
                        public int Value { get; set; }
                    }
                }
                """;
            (ImmutableCompilationResult result, ImmutableArray<Diagnostic> diagnostics) = RunGenerator(source);
            Assert.Empty(diagnostics);
            EmitResult emit = result.Emit();
            Assert.True(emit.Success, string.Join(Environment.NewLine, emit.Diagnostics.Select(static d => d.ToString())));
        }

        [Fact]
        public void KeywordNamedPropertiesCompile()
        {
            const string source = """
                using ExcelReader.Core.Parser;

                namespace GeneratorTests.Keywords
                {
                    [ExcelSerializable]
                    public partial class Model
                    {
                        public string @class { get; set; } = "";
                        public int @event { get; set; }
                        public System.DateTime? @default { get; set; }
                    }

                    public partial class @struct
                    {
                        [ExcelSerializable]
                        public partial class @object
                        {
                            public string Name { get; set; } = "";
                        }
                    }
                }
                """;
            (ImmutableCompilationResult result, ImmutableArray<Diagnostic> diagnostics) = RunGenerator(source);
            Assert.Empty(diagnostics);
            EmitResult emit = result.Emit();
            Assert.True(emit.Success, string.Join(Environment.NewLine, emit.Diagnostics.Select(static d => d.ToString())));
        }

        [Fact]
        public void UnsupportedPropertyTypeIsSkippedWithoutDiagnostics()
        {
            const string source = """
                using ExcelReader.Core.Parser;

                namespace GeneratorTests.Unsupported
                {
                    public struct Point
                    {
                        public int X;
                        public int Y;
                    }

                    [ExcelSerializable]
                    public partial class Model
                    {
                        public string Name { get; set; } = "";
                        public Point Location { get; set; }
                    }
                }
                """;
            (ImmutableCompilationResult result, ImmutableArray<Diagnostic> diagnostics) = RunGenerator(source);
            Assert.Empty(diagnostics);
            EmitResult emit = result.Emit();
            Assert.True(emit.Success, string.Join(Environment.NewLine, emit.Diagnostics.Select(static d => d.ToString())));
        }

        [Fact]
        public void RequiredUnsupportedPropertyReportsEXR003()
        {
            const string source = """
                using ExcelReader.Core.Parser;

                namespace GeneratorTests.RequiredUnsupported
                {
                    public struct Point
                    {
                        public int X;
                        public int Y;
                    }

                    [ExcelSerializable]
                    public partial class Model
                    {
                        [ExcelRequired]
                        public Point Location { get; set; }
                    }
                }
                """;
            (_, ImmutableArray<Diagnostic> diagnostics) = RunGenerator(source);
            Diagnostic diagnostic = Assert.Single(diagnostics);
            Assert.Equal("EXR003", diagnostic.Id);
            Assert.Equal(DiagnosticSeverity.Error, diagnostic.Severity);
        }

        [Fact]
        public void InvalidConverterTypeReportsEXR004()
        {
            const string source = """
                using ExcelReader.Core.Parser;

                namespace GeneratorTests.BadConverter
                {
                    public sealed class WrongConverter : IExcelCellConverter<int>
                    {
                        public bool TryConvert(in Cell cell, in ExcelRowContext context, out int value)
                        {
                            value = 0;
                            return true;
                        }
                    }

                    [ExcelSerializable]
                    public partial class Model
                    {
                        // WrongConverter converts int, not string — must not match this property's exact type.
                        [ExcelConverter(typeof(WrongConverter))]
                        public string Name { get; set; } = "";
                    }
                }
                """;
            (_, ImmutableArray<Diagnostic> diagnostics) = RunGenerator(source);
            Diagnostic diagnostic = Assert.Single(diagnostics);
            Assert.Equal("EXR004", diagnostic.Id);
            Assert.Equal(DiagnosticSeverity.Error, diagnostic.Severity);
        }

        [Fact]
        public void ValidConverterEmitsNoDiagnosticsAndCompiles()
        {
            const string source = """
                using ExcelReader.Core.Parser;
                using ExcelReader.Core.Reader;
                using ExcelReader.Core.Writer;

                namespace GeneratorTests.GoodConverter
                {
                    public sealed class UpperCaseConverter : IExcelCellConverter<string>, IExcelCellWriter<string>
                    {
                        public bool TryConvert(in Cell cell, in ExcelRowContext context, out string value)
                        {
                            value = cell.GetString().ToUpperInvariant();
                            return true;
                        }

                        public void Write(IRowWriter row, string value)
                        {
                            row.Write(value);
                        }
                    }

                    [ExcelSerializable]
                    public partial class Model
                    {
                        [ExcelConverter(typeof(UpperCaseConverter))]
                        public string Name { get; set; } = "";
                    }
                }
                """;
            (ImmutableCompilationResult result, ImmutableArray<Diagnostic> diagnostics) = RunGenerator(source);
            Assert.Empty(diagnostics);
            EmitResult emit = result.Emit();
            Assert.True(emit.Success, string.Join(Environment.NewLine, emit.Diagnostics.Select(static d => d.ToString())));
        }

        [Fact]
        public void DuplicateHeaderNameReportsEXR006ButStillCompiles()
        {
            const string source = """
                using ExcelReader.Core.Parser;

                namespace GeneratorTests.DuplicateHeader
                {
                    [ExcelSerializable]
                    public partial class Model
                    {
                        [ExcelColumn("Name")]
                        public string First { get; set; } = "";
                        [ExcelColumn("Name")]
                        public string Second { get; set; } = "";
                    }
                }
                """;
            (ImmutableCompilationResult result, ImmutableArray<Diagnostic> diagnostics) = RunGenerator(source);
            Diagnostic diagnostic = Assert.Single(diagnostics);
            Assert.Equal("EXR006", diagnostic.Id);
            Assert.Equal(DiagnosticSeverity.Warning, diagnostic.Severity);
            EmitResult emit = result.Emit();
            Assert.True(emit.Success, string.Join(Environment.NewLine, emit.Diagnostics.Select(static d => d.ToString())));
        }

        [Fact]
        public void EveryBuiltInTypeAndItsNullableFormCompiles()
        {
            const string source = """
                using ExcelReader.Core.Parser;

                namespace GeneratorTests.EveryType
                {
                    public enum Kind { Alpha, Beta }

                    [ExcelSerializable]
                    public partial class Model
                    {
                        public string Name { get; set; } = "";
                        public bool Active { get; set; }
                        public System.DateTime BirthDate { get; set; }
                        public System.DateOnly BirthDay { get; set; }
                        public System.TimeOnly BirthTime { get; set; }
                        public System.Guid Id { get; set; }
                        public byte U8 { get; set; }
                        public sbyte I8 { get; set; }
                        public short I16 { get; set; }
                        public ushort U16 { get; set; }
                        public int I32 { get; set; }
                        public uint U32 { get; set; }
                        public long I64 { get; set; }
                        public ulong U64 { get; set; }
                        public float F32 { get; set; }
                        public double F64 { get; set; }
                        public decimal Money { get; set; }
                        public char Letter { get; set; }
                        public System.TimeSpan Duration { get; set; }
                        public System.DateTimeOffset Offset { get; set; }
                        public Kind Category { get; set; }
                        public bool? ActiveN { get; set; }
                        public System.DateTime? BirthDateN { get; set; }
                        public int? I32N { get; set; }
                        public decimal? MoneyN { get; set; }
                        public Kind? CategoryN { get; set; }
                        public System.Guid? IdN { get; set; }
                    }
                }
                """;
            (ImmutableCompilationResult result, ImmutableArray<Diagnostic> diagnostics) = RunGenerator(source);
            Assert.Empty(diagnostics);
            EmitResult emit = result.Emit();
            Assert.True(emit.Success, string.Join(Environment.NewLine, emit.Diagnostics.Select(static d => d.ToString())));
        }

        private const string RoundTripSource = """
            using System;
            using System.Collections.Generic;
            using System.Globalization;
            using System.IO;
            using System.Threading.Tasks;
            using ExcelReader.Core.Parser;
            using ExcelReader.Core.Reader;
            using ExcelReader.Core.Reader.Xlsx;
            using ExcelReader.Core.Writer;
            using ExcelReader.Core.Writer.Xlsx;

            namespace GeneratorTests.RoundTrip
            {
                public enum Kind { Alpha, Beta }

                [ExcelSerializable]
                public partial class Model
                {
                    public string Name { get; set; } = "";
                    public bool Active { get; set; }
                    public int Age { get; set; }
                    public decimal Balance { get; set; }
                    public Kind Category { get; set; }
                    public int? OptionalAge { get; set; }
                    public Kind? OptionalCategory { get; set; }
                }

                public static class TestRunner
                {
                    // Writes the header/data row directly through the public XlsxRowWriter API
                    // (mirroring what a hand-rolled test fixture would do) rather than through
                    // ExcelRecordMapBuilder<T>.Headers()/WriteRow(), which are internal to
                    // ExcelReader.Core — this synthetic assembly has no InternalsVisibleTo grant for
                    // them. The read side below still exercises the real generated
                    // IExcelRowMap<Model>/ExcelParser<Model> path end to end.
                    public static async Task<string[]> RunAsync()
                    {
                        var writeStream = new MemoryStream();
                        await using (XlsxWorkbookWriter wb = XlsxWorkbookWriter.Create(writeStream, leaveOpen: true))
                        {
                            XlsxSheetWriter sheet = wb.AddSheet("S1");
                            XlsxRowWriter header = await sheet.StartRowAsync();
                            await using (header.ConfigureAwait(false))
                            {
                                header.Write("Name");
                                header.Write("Active");
                                header.Write("Age");
                                header.Write("Balance");
                                header.Write("Category");
                                header.Write("OptionalAge");
                                header.Write("OptionalCategory");
                            }
                            XlsxRowWriter row = await sheet.StartRowAsync();
                            await using (row.ConfigureAwait(false))
                            {
                                row.Write("Alice");
                                row.Write(true);
                                row.Write(30);
                                row.Write(12.5m);
                                row.Write("Beta");
                                row.Write(7);
                                row.Write("Alpha");
                            }
                            await sheet.EndAsync();
                            await wb.EndAsync();
                        }

                        writeStream.Position = 0;
                        await using XlsxWorkbook reader = await Excel.FromXlsxAsync(writeStream);
                        var results = new List<Model>();
                        foreach (Model m in ExcelParser.Generated<Model>().Parse(reader.FirstSheet))
                        {
                            results.Add(m);
                        }
                        Model m0 = results[0];
                        return new[]
                        {
                            results.Count.ToString(CultureInfo.InvariantCulture),
                            m0.Name,
                            m0.Active.ToString(CultureInfo.InvariantCulture),
                            m0.Age.ToString(CultureInfo.InvariantCulture),
                            m0.Balance.ToString(CultureInfo.InvariantCulture),
                            m0.Category.ToString(),
                            m0.OptionalAge.ToString(),
                            m0.OptionalCategory.ToString(),
                        };
                    }
                }
            }
            """;

        [Fact]
        public async Task GeneratedMapRoundTripsThroughRealXlsxWorkbookAndWriter()
        {
            (ImmutableCompilationResult result, ImmutableArray<Diagnostic> diagnostics) = RunGenerator(RoundTripSource);
            Assert.Empty(diagnostics);
            (EmitResult Emit, byte[] AssemblyBytes) emitted = result.EmitToBytes();
            Assert.True(emitted.Emit.Success, string.Join(Environment.NewLine, emitted.Emit.Diagnostics.Select(static d => d.ToString())));

            Assembly assembly = Assembly.Load(emitted.AssemblyBytes);
            Type runnerType = assembly.GetType("GeneratorTests.RoundTrip.TestRunner")!;
            MethodInfo method = runnerType.GetMethod("RunAsync")!;
            var task = (Task<string[]>)method.Invoke(null, null)!;
            string[] values = await task;

            Assert.Equal("1", values[0]);
            Assert.Equal("Alice", values[1]);
            Assert.Equal("True", values[2]);
            Assert.Equal("30", values[3]);
            Assert.Equal("12.5", values[4]);
            Assert.Equal("Beta", values[5]);
            Assert.Equal("7", values[6]);
            Assert.Equal("Alpha", values[7]);
        }

        private const string OverrideSource = """
            using System.IO;
            using System.Threading.Tasks;
            using ExcelReader.Core.Parser;
            using ExcelReader.Core.Reader;
            using ExcelReader.Core.Reader.Xlsx;
            using ExcelReader.Core.Writer;
            using ExcelReader.Core.Writer.Xlsx;

            namespace GeneratorTests.OverrideParity
            {
                public sealed class UpperCaseConverter : IExcelCellConverter<string>
                {
                    public bool TryConvert(in Cell cell, in ExcelRowContext context, out string value)
                    {
                        value = cell.GetString().ToUpperInvariant();
                        return true;
                    }
                }

                public class BaseRow
                {
                    [ExcelColumn("Full Name")]
                    public virtual string Name { get; set; } = "";
                    [ExcelIgnore]
                    public virtual string Secret { get; set; } = "";
                    [ExcelRequired]
                    public virtual string Code { get; set; } = "";
                    [ExcelConverter(typeof(UpperCaseConverter))]
                    public virtual string Tag { get; set; } = "";
                    public virtual string Plain { get; set; } = "";
                }

                public class MiddleRow : BaseRow
                {
                    public override string Plain { get; set; } = "";
                    [ExcelIgnore]
                    public override string Code { get; set; } = "";
                }

                [ExcelSerializable]
                public partial class Row : BaseRow
                {
                    public override string Name { get; set; } = "";
                    public override string Secret { get; set; } = "";
                    public override string Code { get; set; } = "";
                    public override string Tag { get; set; } = "";
                }

                [ExcelSerializable]
                public partial class IgnoredRow : MiddleRow
                {
                    public override string Plain { get; set; } = "";
                    [ExcelColumn("Derived Name")]
                    public override string Name { get; set; } = "";
                }

                public static class TestRunner
                {
                    public static async Task<string> RunAsync()
                    {
                        var stream = new MemoryStream();
                        await using (XlsxWorkbookWriter wb = XlsxWorkbookWriter.Create(stream, leaveOpen: true))
                        {
                            XlsxSheetWriter sheet = wb.AddSheet("S1");
                            XlsxRowWriter header = await sheet.StartRowAsync();
                            await using (header.ConfigureAwait(false))
                            {
                                header.Write("Full Name");
                                header.Write("Secret");
                                header.Write("Code");
                                header.Write("Tag");
                            }
                            XlsxRowWriter data = await sheet.StartRowAsync();
                            await using (data.ConfigureAwait(false))
                            {
                                data.Write("Ada");
                                data.Write("hidden");
                                data.Write("C1");
                                data.Write("abc");
                            }
                            await sheet.EndAsync();
                            await wb.EndAsync();
                        }
                        stream.Position = 0;
                        await using XlsxWorkbook reader = await Excel.FromXlsxAsync(stream);
                        Row generated = Single(ExcelParser.Generated<Row>().Parse(reader.FirstSheet));
                        Row reflected = Single(ExcelParser.FromAttributes<Row>().Parse(reader.FirstSheet));
                        return Describe(generated) + "/" + Describe(reflected);
                    }

                    private static Row Single(System.Collections.Generic.IEnumerable<Row> rows)
                    {
                        foreach (Row row in rows)
                        {
                            return row;
                        }
                        return null;
                    }

                    private static string Describe(Row row) => row.Name + "|" + row.Secret + "|" + row.Code + "|" + row.Tag;
                }
            }
            """;

        [Fact]
        public async Task GeneratedMapHonorsParserAttributesInheritedByOverrides()
        {
            (ImmutableCompilationResult result, ImmutableArray<Diagnostic> diagnostics, string generated) = RunGeneratorWithSource(OverrideSource);
            Assert.Empty(diagnostics);
            string ignoredMap = generated[generated.IndexOf("IgnoredRow", StringComparison.Ordinal)..];
            Assert.Contains("\"Derived Name\"", ignoredMap, StringComparison.Ordinal);
            Assert.DoesNotContain("\"Code\"", ignoredMap, StringComparison.Ordinal);
            (EmitResult Emit, byte[] AssemblyBytes) emitted = result.EmitToBytes();
            Assert.True(emitted.Emit.Success, string.Join(Environment.NewLine, emitted.Emit.Diagnostics.Select(static d => d.ToString())));
            Assembly assembly = Assembly.Load(emitted.AssemblyBytes);
            MethodInfo method = assembly.GetType("GeneratorTests.OverrideParity.TestRunner")!.GetMethod("RunAsync")!;
            string text = await (Task<string>)method.Invoke(null, null)!;
            string[] sides = text.Split('/');
            Assert.Equal("Ada||C1|ABC", sides[0]);
            Assert.Equal(sides[1], sides[0]);
        }

        [Fact]
        public void IgnoredOverrideIsNotBoundThroughTheBaseDeclaration()
        {
            const string source = """
                using ExcelReader.Core.Parser;

                namespace GeneratorTests.IgnoredOverride
                {
                    public class BaseRow
                    {
                        public virtual string? Code { get; set; }
                    }

                    [ExcelSerializable]
                    public partial class Row : BaseRow
                    {
                        [ExcelIgnore]
                        public override string? Code { get; set; }
                        public string? Name { get; set; }
                    }
                }
                """;
            (ImmutableCompilationResult result, ImmutableArray<Diagnostic> diagnostics, string generated) = RunGeneratorWithSource(source);
            Assert.Empty(diagnostics);
            Assert.True(result.Emit().Success);
            Assert.Contains("\"Name\"", generated, StringComparison.Ordinal);
            Assert.DoesNotContain("\"Code\"", generated, StringComparison.Ordinal);
        }

        [Fact]
        public void IgnoredHidingPropertyIsNotBoundThroughTheBaseDeclaration()
        {
            const string source = """
                using ExcelReader.Core.Parser;

                namespace GeneratorTests.IgnoredHidingProperty
                {
                    public class BaseRow
                    {
                        public string? Code { get; set; }
                    }

                    [ExcelSerializable]
                    public partial class Row : BaseRow
                    {
                        [ExcelIgnore]
                        public new string? Code { get; set; }
                        public string? Name { get; set; }
                    }
                }
                """;
            (ImmutableCompilationResult result, ImmutableArray<Diagnostic> diagnostics, string generated) = RunGeneratorWithSource(source);
            Assert.Empty(diagnostics);
            Assert.True(result.Emit().Success);
            Assert.Contains("\"Name\"", generated, StringComparison.Ordinal);
            Assert.DoesNotContain("\"Code\"", generated, StringComparison.Ordinal);
        }

        [Fact]
        public void GenericTypeReportsEXR007()
        {
            const string source = """
                using ExcelReader.Core.Parser;

                namespace GeneratorTests.Generic
                {
                    [ExcelSerializable]
                    public partial class Box<TItem>
                    {
                        public string Name { get; set; } = "";
                    }
                }
                """;
            (_, ImmutableArray<Diagnostic> diagnostics) = RunGenerator(source);
            Diagnostic diagnostic = Assert.Single(diagnostics);
            Assert.Equal("EXR007", diagnostic.Id);
            Assert.Equal(DiagnosticSeverity.Error, diagnostic.Severity);
        }

        [Fact]
        public void GenericContainingTypeReportsEXR007()
        {
            const string source = """
                using ExcelReader.Core.Parser;

                namespace GeneratorTests.GenericContainer
                {
                    public partial class Outer<TItem>
                    {
                        [ExcelSerializable]
                        public partial class Model
                        {
                            public string Name { get; set; } = "";
                        }
                    }
                }
                """;
            (_, ImmutableArray<Diagnostic> diagnostics) = RunGenerator(source);
            Diagnostic diagnostic = Assert.Single(diagnostics);
            Assert.Equal("EXR007", diagnostic.Id);
            Assert.Equal(DiagnosticSeverity.Error, diagnostic.Severity);
        }

        [Fact]
        public void EmptyTypeReportsEXR005AndStillCompiles()
        {
            const string source = """
                using ExcelReader.Core.Parser;

                namespace GeneratorTests.Empty
                {
                    [ExcelSerializable]
                    public partial class Model
                    {
                    }
                }
                """;
            (ImmutableCompilationResult result, ImmutableArray<Diagnostic> diagnostics) = RunGenerator(source);
            Diagnostic diagnostic = Assert.Single(diagnostics);
            Assert.Equal("EXR005", diagnostic.Id);
            Assert.Equal(DiagnosticSeverity.Warning, diagnostic.Severity);
            EmitResult emit = result.Emit();
            Assert.True(emit.Success, string.Join(Environment.NewLine, emit.Diagnostics.Select(static d => d.ToString())));
        }

        [Fact]
        public void WriteOnlyPropertyStillCompiles()
        {
            const string source = """
                using ExcelReader.Core.Parser;

                namespace GeneratorTests.WriteOnly
                {
                    [ExcelSerializable]
                    public partial class Model
                    {
                        private string _name = "";
                        public string Name { set => _name = value; }
                    }
                }
                """;
            (ImmutableCompilationResult result, ImmutableArray<Diagnostic> diagnostics, string generated) = RunGeneratorWithSource(source);
            Assert.Empty(diagnostics);
            EmitResult emit = result.Emit();
            Assert.True(emit.Success, string.Join(Environment.NewLine, emit.Diagnostics.Select(static d => d.ToString())));
            Assert.Contains(".PropertyRaw([\"Name\"]", generated, StringComparison.Ordinal);
        }

        [Fact]
        public void RecordClassWithSettablePropertiesCompiles()
        {
            const string source = """
                using ExcelReader.Core.Parser;

                namespace GeneratorTests.RecordClass
                {
                    [ExcelSerializable]
                    public partial record class Rec
                    {
                        public string Name { get; set; } = "";
                    }
                }
                """;
            (ImmutableCompilationResult result, ImmutableArray<Diagnostic> diagnostics) = RunGenerator(source);
            Assert.Empty(diagnostics);
            EmitResult emit = result.Emit();
            Assert.True(emit.Success, string.Join(Environment.NewLine, emit.Diagnostics.Select(static d => d.ToString())));
        }

        [Fact]
        public void RecordStructWithSettablePropertiesCompiles()
        {
            const string source = """
                using ExcelReader.Core.Parser;

                namespace GeneratorTests.RecordStruct
                {
                    [ExcelSerializable]
                    public partial record struct Rec
                    {
                        public string Name { get; set; }
                    }
                }
                """;
            (ImmutableCompilationResult result, ImmutableArray<Diagnostic> diagnostics) = RunGenerator(source);
            Assert.Empty(diagnostics);
            EmitResult emit = result.Emit();
            Assert.True(emit.Success, string.Join(Environment.NewLine, emit.Diagnostics.Select(static d => d.ToString())));
        }

        [Fact]
        public void InitOnlyPropertyIsMappedForReadAndWrite()
        {
            const string source = """
                using ExcelReader.Core.Parser;

                namespace GeneratorTests.InitOnly
                {
                    public class Base
                    {
                        public string Inherited { get; init; } = "";
                    }

                    [ExcelSerializable]
                    public partial class Model : Base
                    {
                        public string Name { get; init; } = "";
                        public string @class { get; init; } = "";
                    }

                    [ExcelSerializable]
                    public readonly ref partial struct RefModel
                    {
                        public System.ReadOnlySpan<byte> Name { get; init; }
                    }
                }
                """;
            (ImmutableCompilationResult result, ImmutableArray<Diagnostic> diagnostics, string generated) = RunGeneratorWithSource(source);
            Assert.Empty(diagnostics);
            EmitResult emit = result.Emit();
            Assert.True(emit.Success, string.Join(Environment.NewLine, emit.Diagnostics.Select(static d => d.ToString())));
            Assert.Contains(".PropertyRaw([\"Name\"]", generated, StringComparison.Ordinal);
            Assert.Contains(".PropertyRaw([\"class\"]", generated, StringComparison.Ordinal);
            Assert.Contains(".PropertyRaw([\"Inherited\"]", generated, StringComparison.Ordinal);
            Assert.Contains(".Column(\"Name\"", generated, StringComparison.Ordinal);
        }

        [Fact]
        public void RequiredMembersCompile()
        {
            const string source = """
                using ExcelReader.Core.Parser;

                namespace GeneratorTests.RequiredMembers
                {
                    public class Base
                    {
                        public required string Inherited { get; set; }
                    }

                    [ExcelSerializable]
                    public partial class Model : Base
                    {
                        public required int Id { get; set; }
                        [ExcelRequired]
                        public required string Name { get; init; }
                        public string? Note { get; set; }
                    }

                    [ExcelSerializable]
                    public partial struct StructModel
                    {
                        public StructModel() { }
                        public required int Id { get; set; }
                    }
                }
                """;
            (ImmutableCompilationResult result, ImmutableArray<Diagnostic> diagnostics) = RunGenerator(source);
            Assert.Empty(diagnostics);
            EmitResult emit = result.Emit();
            Assert.True(emit.Success, string.Join(Environment.NewLine, emit.Diagnostics.Select(static d => d.ToString())));
        }

        [Fact]
        public void RequiredPropertyWithoutPublicSetterReportsEXR009()
        {
            const string source = """
                using ExcelReader.Core.Parser;

                namespace GeneratorTests.RequiredNoSetter
                {
                    [ExcelSerializable]
                    public partial class Model
                    {
                        [ExcelRequired]
                        public string GetOnly { get; } = "";
                        [ExcelRequired]
                        public string PrivateSet { get; private set; } = "";
                        [ExcelRequired]
                        public string InitOnly { get; init; } = "";
                    }
                }
                """;
            (_, ImmutableArray<Diagnostic> diagnostics) = RunGenerator(source);
            Assert.Equal(2, diagnostics.Length);
            Assert.All(diagnostics, static d => Assert.Equal("EXR009", d.Id));
            Assert.All(diagnostics, static d => Assert.Equal(DiagnosticSeverity.Error, d.Severity));
        }

        [Fact]
        public void RowNumberPropertyThatIsNotASettableIntReportsEXR012()
        {
            const string source = """
                using ExcelReader.Core.Parser;

                namespace GeneratorTests.InvalidRowNumber
                {
                    [ExcelSerializable]
                    public partial class Text
                    {
                        [ExcelRowNumber]
                        public string Line { get; set; } = "";
                    }

                    [ExcelSerializable]
                    public partial class GetOnly
                    {
                        [ExcelRowNumber]
                        public int Line { get; }
                    }
                }
                """;
            (_, ImmutableArray<Diagnostic> diagnostics) = RunGenerator(source);
            Assert.Equal(2, diagnostics.Length);
            Assert.All(diagnostics, static d => Assert.Equal("EXR012", d.Id));
            Assert.All(diagnostics, static d => Assert.Equal(DiagnosticSeverity.Error, d.Severity));
        }

        [Fact]
        public void SecondRowNumberPropertyReportsEXR013()
        {
            const string source = """
                using ExcelReader.Core.Parser;

                namespace GeneratorTests.DuplicateRowNumber
                {
                    [ExcelSerializable]
                    public partial class Model
                    {
                        [ExcelRowNumber]
                        public int First { get; set; }
                        [ExcelRowNumber]
                        public int Second { get; set; }
                        public int Qty { get; set; }
                    }
                }
                """;
            (_, ImmutableArray<Diagnostic> diagnostics) = RunGenerator(source);
            Diagnostic diagnostic = Assert.Single(diagnostics);
            Assert.Equal("EXR013", diagnostic.Id);
            Assert.Equal(DiagnosticSeverity.Error, diagnostic.Severity);
        }

        [Fact]
        public void RowNumberPropertyIsNeitherReadFromNorWrittenToAColumn()
        {
            const string source = """
                using ExcelReader.Core.Parser;

                namespace GeneratorTests.RowNumberMap
                {
                    [ExcelSerializable]
                    public partial class Model
                    {
                        [ExcelRowNumber]
                        public int Line { get; set; }
                        public int Qty { get; set; }
                    }
                }
                """;
            (ImmutableCompilationResult result, ImmutableArray<Diagnostic> diagnostics, string generated) = RunGeneratorWithSource(source);
            Assert.Empty(diagnostics);
            EmitResult emit = result.Emit();
            Assert.True(emit.Success, string.Join(Environment.NewLine, emit.Diagnostics));
            Assert.Contains(".RowNumber(static (ref global::GeneratorTests.RowNumberMap.Model m, int v) => m.Line = v)", generated, StringComparison.Ordinal);
            Assert.DoesNotContain("\"Line\"", generated, StringComparison.Ordinal);
        }

        [Fact]
        public void CaseOrTrimEquivalentHeadersOnDifferentPropertiesReportEXR006()
        {
            const string source = """
                using ExcelReader.Core.Parser;

                namespace GeneratorTests.CaseCollision
                {
                    [ExcelSerializable]
                    public partial class Model
                    {
                        public string Name { get; set; } = "";
                        public string name { get; set; } = "";
                        [ExcelColumn(" Code")]
                        public string First { get; set; } = "";
                        [ExcelColumn("Code")]
                        public string Second { get; set; } = "";
                    }
                }
                """;
            (_, ImmutableArray<Diagnostic> diagnostics) = RunGenerator(source);
            Assert.Equal(2, diagnostics.Length);
            Assert.All(diagnostics, static d => Assert.Equal("EXR006", d.Id));
        }

        private const string CollisionRuntimeSource = """
            #nullable enable
            using System;
            using System.Collections.Generic;
            using System.IO;
            using System.Threading.Tasks;
            using ExcelReader.Core.Parser;
            using ExcelReader.Core.Reader;
            using ExcelReader.Core.Reader.Xlsx;
            using ExcelReader.Core.Writer.Xlsx;

            namespace GeneratorTests.CollisionRuntime
            {
                [ExcelSerializable]
                public partial class CaseModel
                {
                    [ExcelColumn("Name")]
                    public string Upper { get; set; } = "";
                    [ExcelColumn("name")]
                    public string Lower { get; set; } = "";
                }

                [ExcelSerializable]
                public partial class AliasModel
                {
                    [ExcelColumn("Id")]
                    [ExcelColumn("Key")]
                    public string Id { get; set; } = "";
                    [ExcelColumn("key")]
                    public string Other { get; set; } = "";
                }

                public static class TestRunner
                {
                    private static async Task<MemoryStream> BuildAsync(string[] header, string[] row)
                    {
                        var ms = new MemoryStream();
                        await using (XlsxWorkbookWriter wb = XlsxWorkbookWriter.Create(ms, leaveOpen: true))
                        {
                            XlsxSheetWriter sheet = wb.AddSheet("S1");
                            foreach (string[] cells in new[] { header, row })
                            {
                                XlsxRowWriter writer = await sheet.StartRowAsync();
                                await using (writer.ConfigureAwait(false))
                                {
                                    foreach (string cell in cells)
                                    {
                                        writer.Write(cell);
                                    }
                                }
                            }
                            await sheet.EndAsync();
                            await wb.EndAsync();
                        }
                        ms.Position = 0;
                        return ms;
                    }

                    private static async Task<string> ParseAsync<T>(ExcelParserOptions? config, string[] header, string[] row, Func<T, string> describe)
                        where T : IExcelRowMap<T>
                    {
                        using MemoryStream ms = await BuildAsync(header, row);
                        await using XlsxWorkbook reader = await Excel.FromXlsxAsync(ms);
                        try
                        {
                            var results = new List<string>();
                            foreach (T model in ExcelParser.Generated<T>(config).Parse(reader.FirstSheet))
                            {
                                results.Add(describe(model));
                            }
                            return string.Join("|", results);
                        }
                        catch (InvalidOperationException)
                        {
                            return "throw";
                        }
                    }

                    public static async Task<string[]> RunAsync()
                    {
                        var ordinal = new ExcelParserOptions { ColumnNameComparer = StringComparer.Ordinal };
                        return new[]
                        {
                            await ParseAsync<CaseModel>(null, new[] { "Name" }, new[] { "A" }, static m => m.Upper + "," + m.Lower),
                            await ParseAsync<CaseModel>(ordinal, new[] { "Name", "name" }, new[] { "A", "b" }, static m => m.Upper + "," + m.Lower),
                            await ParseAsync<AliasModel>(null, new[] { "Id" }, new[] { "1" }, static m => m.Id + "," + m.Other),
                            await ParseAsync<AliasModel>(ordinal, new[] { "Key", "key" }, new[] { "1", "2" }, static m => m.Id + "," + m.Other),
                        };
                    }
                }
            }
            """;

        [Fact]
        public async Task GeneratedMapThrowsOnHeaderCollisionOnlyWhenTheComparerTreatsHeadersAsEqual()
        {
            (ImmutableCompilationResult result, ImmutableArray<Diagnostic> diagnostics) = RunGenerator(CollisionRuntimeSource);
            Assert.Equal(2, diagnostics.Length);
            Assert.All(diagnostics, static d => Assert.Equal("EXR006", d.Id));
            (EmitResult Emit, byte[] AssemblyBytes) emitted = result.EmitToBytes();
            Assert.True(emitted.Emit.Success, string.Join(Environment.NewLine, emitted.Emit.Diagnostics.Select(static d => d.ToString())));

            Type runnerType = Assembly.Load(emitted.AssemblyBytes).GetType("GeneratorTests.CollisionRuntime.TestRunner")!;
            string[] values = await (Task<string[]>)runnerType.GetMethod("RunAsync")!.Invoke(null, null)!;

            Assert.Equal(["throw", "A,b", "throw", "1,2"], values);
        }

        [Fact]
        public void DuplicateAliasesOnOnePropertyReportNothing()
        {
            const string source = """
                using ExcelReader.Core.Parser;

                namespace GeneratorTests.SamePropertyAliases
                {
                    [ExcelSerializable]
                    public partial class Model
                    {
                        [ExcelColumn("Name")]
                        [ExcelColumn("name")]
                        [ExcelColumn("Name")]
                        public string Name { get; set; } = "";
                    }
                }
                """;
            (ImmutableCompilationResult result, ImmutableArray<Diagnostic> diagnostics) = RunGenerator(source);
            Assert.Empty(diagnostics);
            EmitResult emit = result.Emit();
            Assert.True(emit.Success, string.Join(Environment.NewLine, emit.Diagnostics.Select(static d => d.ToString())));
        }

        [Fact]
        public void PositionalRecordReportsEXR008()
        {
            const string source = """
                using ExcelReader.Core.Parser;

                namespace GeneratorTests.Positional
                {
                    [ExcelSerializable]
                    public partial record Foo(string A);
                }
                """;
            (_, ImmutableArray<Diagnostic> diagnostics) = RunGenerator(source);
            Diagnostic diagnostic = Assert.Single(diagnostics);
            Assert.Equal("EXR008", diagnostic.Id);
            Assert.Equal(DiagnosticSeverity.Error, diagnostic.Severity);
        }

        [Fact]
        public void InheritedPropertiesAreMapped()
        {
            const string source = """
                using ExcelReader.Core.Parser;

                namespace GeneratorTests.Inherited
                {
                    public class Base
                    {
                        public string Inherited { get; set; } = "";
                    }

                    [ExcelSerializable]
                    public partial class Derived : Base
                    {
                        public int Own { get; set; }
                    }
                }
                """;
            (ImmutableCompilationResult result, ImmutableArray<Diagnostic> diagnostics, string generated) = RunGeneratorWithSource(source);
            Assert.Empty(diagnostics);
            EmitResult emit = result.Emit();
            Assert.True(emit.Success, string.Join(Environment.NewLine, emit.Diagnostics.Select(static d => d.ToString())));
            Assert.Contains(".PropertyRaw([\"Own\"]", generated, StringComparison.Ordinal);
            Assert.Contains(".PropertyRaw([\"Inherited\"]", generated, StringComparison.Ordinal);
            int ownIndex = generated.IndexOf(".PropertyRaw([\"Own\"]", StringComparison.Ordinal);
            int inheritedIndex = generated.IndexOf(".PropertyRaw([\"Inherited\"]", StringComparison.Ordinal);
            Assert.True(ownIndex < inheritedIndex, "Declared-on-type properties must be emitted before inherited ones.");
        }

        [Fact]
        public void RefStructWithSpanPropertyGeneratesBothMaps()
        {
            const string source = """
                using System;
                using ExcelReader.Core.Parser;

                namespace GeneratorTests.RefStruct
                {
                    public partial class Outer
                    {
                        [ExcelSerializable]
                        public ref partial struct Reading
                        {
                            public ReadOnlySpan<byte> Station { get; set; }
                            [ExcelRequired]
                            public double Temperature { get; set; }
                            public string? Note { get; set; }
                        }
                    }
                }
                """;
            (ImmutableCompilationResult result, ImmutableArray<Diagnostic> diagnostics, string generated) = RunGeneratorWithSource(source);
            Assert.Empty(diagnostics);
            EmitResult emit = result.Emit();
            Assert.True(emit.Success, string.Join(Environment.NewLine, emit.Diagnostics.Select(static d => d.ToString())));
            Assert.Contains("ref partial struct Reading : global::ExcelReader.Core.Parser.IExcelRowMap<", generated, StringComparison.Ordinal);
            Assert.Contains("global::ExcelReader.Core.Writer.IExcelRecordMap<", generated, StringComparison.Ordinal);
            Assert.Contains("global::ExcelReader.Core.Parser.ExcelCellReaders.Utf8(in c, in x, out global::System.ReadOnlySpan<byte> v)", generated, StringComparison.Ordinal);
            Assert.Contains("row.WriteUtf8(m.Station)", generated, StringComparison.Ordinal);
        }

        [Fact]
        public void StyledPropertyEmitsStyledColumn()
        {
            const string source = """
                using ExcelReader.Core.Parser;
                using ExcelReader.Core.Writer;

                namespace GeneratorTests.Styled
                {
                    [ExcelSerializable]
                    public partial class Model
                    {
                        public string Name { get; set; } = "";

                        [ExcelStyle(Bold = true, Border = ExcelBorderStyle.Thin, FillColor = 0xFFFF00, NumberFormat = "0.00")]
                        public double Amount { get; set; }
                    }
                }
                """;
            (ImmutableCompilationResult result, ImmutableArray<Diagnostic> diagnostics, string generated) = RunGeneratorWithSource(source);
            Assert.Empty(diagnostics);
            Assert.Empty(result.Emit().Diagnostics.Where(static d => d.Severity == DiagnosticSeverity.Error));
            Assert.Contains(".Column(\"Amount\"", generated, StringComparison.Ordinal);
            Assert.Contains("ToCellStyle()", generated, StringComparison.Ordinal);
            Assert.DoesNotContain(".Column(\"Name\", static (row, m) => row.Write(m.Name), new", generated, StringComparison.Ordinal);
        }

        [Fact]
        public async Task GeneratedStyledColumnKeepsTheColumnNumberFormat()
        {
            const string source = """
                using System;
                using System.IO;
                using System.Threading.Tasks;
                using ExcelReader.Core.Parser;
                using ExcelReader.Core.Writer;
                using ExcelReader.Core.Writer.Xlsx;

                namespace GeneratorTests.StyledFormat
                {
                    [ExcelSerializable]
                    public partial class Model
                    {
                        public string Name { get; set; } = "";

                        [ExcelStyle(Bold = true)]
                        public DateTime When { get; set; }
                    }

                    public static class TestRunner
                    {
                        public static async Task<byte[]> RunAsync()
                        {
                            var stream = new MemoryStream();
                            await using (XlsxWorkbookWriter workbook = XlsxWorkbookWriter.Create(stream, leaveOpen: true))
                            {
                                XlsxSheetWriter sheet = workbook.AddSheet("S1");
                                sheet.SetColumnStyle(1, workbook.AddStyle(new CellStyle { NumberFormat = "yyyy-mm-dd hh:mm:ss" }));
                                await sheet.WriteRecordsAsync(new[] { new Model { Name = "a", When = new DateTime(2026, 1, 2, 3, 4, 5) } }, ExcelRecordLayout.Generated<Model>());
                                await sheet.EndAsync();
                                await workbook.EndAsync();
                            }
                            return stream.ToArray();
                        }
                    }
                }
                """;
            (ImmutableCompilationResult result, ImmutableArray<Diagnostic> diagnostics) = RunGenerator(source);
            Assert.Empty(diagnostics);
            (EmitResult Emit, byte[] AssemblyBytes) emitted = result.EmitToBytes();
            Assert.True(emitted.Emit.Success, string.Join(Environment.NewLine, emitted.Emit.Diagnostics.Select(static d => d.ToString())));
            Assembly assembly = Assembly.Load(emitted.AssemblyBytes);
            MethodInfo method = assembly.GetType("GeneratorTests.StyledFormat.TestRunner")!.GetMethod("RunAsync")!;
            byte[] file = await (Task<byte[]>)method.Invoke(null, null)!;
            ProbedStyle data = StyleProbe.Xlsx(file, 1, 1);
            Assert.True(data.Bold);
            Assert.Equal("yyyy-mm-dd hh:mm:ss", data.NumberFormat);
        }

        [Theory]
        [InlineData("FontSize = 500")]
        [InlineData("Indent = 16")]
        [InlineData("Rotation = 91")]
        [InlineData("FontName = \"\"")]
        [InlineData("FillColor = 0x1000000")]
        [InlineData("BorderColor = -2")]
        public void InvalidStyleConstantReportsEXR011(string argument)
        {
            string source = $$"""
                using ExcelReader.Core.Parser;
                using ExcelReader.Core.Writer;

                namespace GeneratorTests.InvalidStyle
                {
                    [ExcelSerializable]
                    public partial class Model
                    {
                        [ExcelStyle({{argument}})]
                        public double Amount { get; set; }
                    }
                }
                """;
            (_, ImmutableArray<Diagnostic> diagnostics) = RunGenerator(source);
            Diagnostic diagnostic = Assert.Single(diagnostics);
            Assert.Equal("EXR011", diagnostic.Id);
            Assert.Equal(DiagnosticSeverity.Error, diagnostic.Severity);
        }

        [Theory]
        [InlineData("[ExcelFormat(\"yyyy\")] public string Value { get; set; } = \"\";", "its type is not DateTime, DateOnly or TimeOnly")]
        [InlineData("[ExcelFormat(\"yyyy\"), ExcelConverter(typeof(DayConverter))] public DateOnly Value { get; set; }", "also has an [ExcelConverter]")]
        [InlineData("[ExcelFormat] public DateOnly Value { get; set; }", "lists no format")]
        [InlineData("[ExcelFormat(\"yyyy\", \"\")] public DateOnly? Value { get; set; }", "lists no format")]
        [InlineData("[ExcelFormat(null)] public DateOnly Value { get; set; }", "lists no format")]
        public void AFormatThatCannotApplyReportsEXR014(string property, string reason)
        {
            string source = $$"""
                using System;
                using ExcelReader.Core.Parser;
                using ExcelReader.Core.Reader;

                namespace GeneratorTests.InvalidFormat
                {
                    public sealed class DayConverter : IExcelCellConverter<DateOnly>
                    {
                        public bool TryConvert(in Cell cell, in ExcelRowContext context, out DateOnly value)
                        {
                            value = default;
                            return false;
                        }
                    }

                    [ExcelSerializable]
                    public partial class Model
                    {
                        {{property}}
                    }
                }
                """;
            (_, ImmutableArray<Diagnostic> diagnostics) = RunGenerator(source);
            Diagnostic diagnostic = Assert.Single(diagnostics);
            Assert.Equal("EXR014", diagnostic.Id);
            Assert.Equal(DiagnosticSeverity.Error, diagnostic.Severity);
            Assert.Contains(reason, diagnostic.GetMessage(System.Globalization.CultureInfo.InvariantCulture), StringComparison.Ordinal);
        }

        [Theory]
        [InlineData("-1")]
        [InlineData("255.5")]
        [InlineData("double.NaN")]
        public void AnInvalidWidthReportsEXR015(string width)
        {
            string source = $$"""
                using ExcelReader.Core.Parser;

                namespace GeneratorTests.InvalidWidth
                {
                    [ExcelSerializable]
                    public partial class Model
                    {
                        [ExcelColumn("Amount", Width = {{width}})]
                        public double Amount { get; set; }
                    }
                }
                """;
            (_, ImmutableArray<Diagnostic> diagnostics) = RunGenerator(source);
            Diagnostic diagnostic = Assert.Single(diagnostics);
            Assert.Equal("EXR015", diagnostic.Id);
            Assert.Equal(DiagnosticSeverity.Error, diagnostic.Severity);
        }

        [Fact]
        public void FormatsAndWidthsCompileOnAnInheritedKeywordNamedProperty()
        {
            const string source = """
                using System;
                using ExcelReader.Core.Parser;

                namespace GeneratorTests.FormatAndWidth
                {
                    public class Base
                    {
                        [ExcelColumn("day", Width = 12.5)]
                        [ExcelFormat("dd'/'MM'/'yyyy", "\"d\"\\d")]
                        public DateOnly? @event { get; init; }
                    }

                    [ExcelSerializable]
                    public partial class Model : Base
                    {
                    }
                }
                """;
            (ImmutableCompilationResult result, ImmutableArray<Diagnostic> diagnostics, string generated) = RunGeneratorWithSource(source);
            Assert.Empty(diagnostics);
            Assert.Empty(result.Emit().Diagnostics.Where(static d => d.Severity == DiagnosticSeverity.Error));
            Assert.Contains("row.Write(m.@event), null, 12.5)", generated, StringComparison.Ordinal);
            Assert.Contains("ExcelCellReaders.DateOnlyExact(\"dd'/'MM'/'yyyy\", \"\\\"d\\\"\\\\d\")", generated, StringComparison.Ordinal);
        }

        [Fact]
        public void StackedRotationIsAValidStyleConstant()
        {
            const string source = """
                using ExcelReader.Core.Parser;
                using ExcelReader.Core.Writer;

                namespace GeneratorTests.Stacked
                {
                    [ExcelSerializable]
                    public partial class Model
                    {
                        [ExcelStyle(Rotation = 255, FontColor = -1)]
                        public double Amount { get; set; }
                    }
                }
                """;
            (_, ImmutableArray<Diagnostic> diagnostics) = RunGenerator(source);
            Assert.Empty(diagnostics);
        }

        [Fact]
        public async Task GeneratedLayoutWritesAttributeStyle()
        {
            CancellationToken ct = TestContext.Current.CancellationToken;
            var ms = new MemoryStream();
            await using (var workbook = ExcelReader.Core.Writer.Xlsx.XlsxWorkbookWriter.Create(ms, leaveOpen: true))
            {
                var sheet = workbook.AddSheet("S1");
                await ExcelReader.Core.Writer.SheetWriterExtensions.WriteRecordsAsync(sheet, [new StyledGeneratedRecord { Name = "a", Amount = 1.5 }],
                    ExcelReader.Core.Writer.ExcelRecordLayout.Generated<StyledGeneratedRecord>(), ct);
                await sheet.EndAsync(ct);
                await workbook.EndAsync(ct);
            }
            byte[] file = ms.ToArray();
            Assert.False(ExcelReader.Tests.Writer.Styles.StyleProbe.Xlsx(file, 0, 1).Bold);
            Assert.True(ExcelReader.Tests.Writer.Styles.StyleProbe.Xlsx(file, 1, 1).Bold);
            Assert.False(ExcelReader.Tests.Writer.Styles.StyleProbe.Xlsx(file, 1, 0).Bold);
        }
    }

    [ExcelReader.Core.Parser.ExcelSerializable]
    public partial class StyledGeneratedRecord
    {
        public string Name { get; set; } = "";

        [ExcelReader.Core.Writer.ExcelStyle(Bold = true)]
        public double Amount { get; set; }
    }
}
