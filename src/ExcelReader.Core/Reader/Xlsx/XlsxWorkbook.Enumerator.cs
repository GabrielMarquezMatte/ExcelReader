using System.Buffers.Text;
using System.Diagnostics.CodeAnalysis;
using System.Globalization;
using System.Runtime.CompilerServices;
using ExcelReader.Core.Reader.Internal;
using ExcelReader.Core.Reader.Zip;
using ExcelReader.Core.Writer.Internal;

namespace ExcelReader.Core.Reader.Xlsx
{
    public sealed partial class XlsxWorkbook
    {
        /// <summary>Forward-only enumerator over an <see cref="XlsxWorkbook"/> sheet's rows.</summary>
        /// <remarks>Low-memory: streams the sheet through a refillable pooled buffer, growing it as needed so a single <c>&lt;c&gt;...&lt;/c&gt;</c> element is always guaranteed contiguous.</remarks>
        [SuppressMessage("Design", "CA1034:Nested types should not be visible",
            Justification = "Public nested enumerator is the standard foreach pattern.")]
        public sealed class Enumerator : PooledStreamRowEnumerator, IExcelRowEnumerator, IRowIndexedEnumerator
        {
            [SuppressMessage("Usage", "CA2213:Disposable fields should be disposed", Justification = "Borrowed, not owned.")]
            private readonly XlsxWorkbook _reader;
            private readonly bool[] _styleIsDate;
            private int[] _sharedOffsets;
            private readonly ColumnStringCaches? _contentCache;
            private readonly ZipEntryRef _entry;
            private int _nextCol;
            private bool _trackRowIndex;
            private int _rowIndex = -1;
            private readonly bool _startsMidSheet;
            private bool _reachedEnd;
            private bool _endedMidMarkup;

            private NsTokens? _ns;
            private bool _nsChecked;

            private ReadOnlySpan<byte> VOpen => _ns is null ? "<v>"u8 : _ns.VOpen;
            private ReadOnlySpan<byte> VClose => _ns is null ? "</v>"u8 : _ns.VClose;
            private ReadOnlySpan<byte> CClose => _ns is null ? "</c>"u8 : _ns.CClose;
            private ReadOnlySpan<byte> ValueCellClose => _ns is null ? "</v></c>"u8 : _ns.ValueCellClose;
            // How much longer the cell's start tag name is than "<c", so prefixed cells take the fast tag scan too.
            private int PrefixLength => _ns is null ? 0 : _ns.CellOpen.Length - 2;

            internal Enumerator(XlsxWorkbook reader, Stream sheet, long entryLength = 0, CancellationToken ct = default)
                : base(sheet, reader._options.MaxCellBytes, nameof(ExcelReaderOptions.MaxCellBytes), WorkbookLookups.InitialBufferCapacity(entryLength), ownsSource: true, ct)
            {
                _reader = reader;
                _styleIsDate = reader._styleIsDate;
                _sharedOffsets = reader._sharedOffsets;
                _contentCache = reader._options.InternStrings ? new ColumnStringCaches() : null;
                _lease = reader.Lifetime;
            }

            internal Enumerator(XlsxWorkbook reader, ZipEntryRef entry, CancellationToken ct)
                : base(reader._options.MaxCellBytes, nameof(ExcelReaderOptions.MaxCellBytes), WorkbookLookups.InitialBufferCapacity(entry.UncompressedSize), ct)
            {
                _reader = reader;
                _styleIsDate = reader._styleIsDate;
                _sharedOffsets = reader._sharedOffsets;
                _contentCache = reader._options.InternStrings ? new ColumnStringCaches() : null;
                _entry = entry;
                _lease = reader.Lifetime;
            }

            internal Enumerator(XlsxWorkbook reader, ReadOnlyMemory<byte> chunk, NsTokens? ns, CancellationToken ct)
                : base(chunk, reader._options.MaxCellBytes, nameof(ExcelReaderOptions.MaxCellBytes), ct)
            {
                _reader = reader;
                _styleIsDate = reader._styleIsDate;
                _sharedOffsets = reader._sharedOffsets;
                _contentCache = reader._options.InternStrings ? new ColumnStringCaches() : null;
                _ns = ns;
                _nsChecked = true;
                _startsMidSheet = true;
                _trackRowIndex = true;
            }

            private protected override Stream OpenSource()
            {
                _reader.EnsureSharedLoaded();
                _sharedOffsets = _reader._sharedOffsets;
                return _reader._zip.OpenEntryStream(_entry, _reader._decompressedBytes.ForRead(), _reader._options);
            }

            private protected override async ValueTask<Stream> OpenSourceAsync()
            {
                await _reader.EnsureSharedLoadedAsync(_ct).ConfigureAwait(false);
                _sharedOffsets = _reader._sharedOffsets;
                return await _reader._zip.OpenEntryStreamAsync(_entry, _reader._decompressedBytes.ForRead(), _reader._options, _ct).ConfigureAwait(false);
            }

            /// <inheritdoc/>
            public Row Current =>
                new(_acc.CellSpan, _acc.ValueSpan, _reader.SharedSpan, _buf.AsSpan(0, _len), _reader.SharedStringCache, _contentCache, _rowIndex + 1);

            internal NsTokens? Namespace
            {
                get
                {
                    if (!_nsChecked)
                    {
                        DetectNamespace();
                    }
                    return _ns;
                }
            }

            internal long Offset => _io.BaseOffset + _pos;

            internal bool ReachedEnd => _reachedEnd;

            // True once the end of the input cut a row or a tag short: what was read last is not what a longer input would give.
            internal bool EndedMidMarkup => _endedMidMarkup;

            int IRowIndexedEnumerator.RowIndex
            {
                get
                {
                    return _rowIndex;
                }
            }

            void IRowIndexedEnumerator.EnableRowIndex()
            {
                _trackRowIndex = true;
            }

            /// <inheritdoc/>
            public bool MoveNext()
            {
                _ct.ThrowIfCancellationRequested();
                if (!_nsChecked)
                {
                    DetectNamespace();
                }
                while (true)
                {
                    int lt = _pos < _len && _buf[_pos] == (byte)'<' ? _pos : IndexOf((byte)'<');
                    if (lt < 0)
                    {
                        return false;
                    }
                    _pos = lt;
                    Ensure(_ns is null ? 12 : _ns.HeadEnsure);
                    switch (ClassifyHead())
                    {
                        case HeadKind.End:
                            _reachedEnd = true;
                            return Finish();
                        case HeadKind.Row:
                            if (!BeginRow())
                            {
                                ParseRowBody();
                            }
                            return true;
                        default:
                            if (!SkipMarkup())
                            {
                                _endedMidMarkup = true;
                                return false;
                            }
                            break;
                    }
                }
            }

            /// <inheritdoc/>
            public ValueTask<bool> MoveNextAsync()
            {
                _ct.ThrowIfCancellationRequested();
                if (!_nsChecked)
                {
                    return DetectNamespaceThenMoveNextAsync();
                }
                while (true)
                {
                    int lt;
                    if (_pos < _len && _buf[_pos] == (byte)'<')
                    {
                        lt = _pos;
                    }
                    else
                    {
                        ValueTask<int> ltTask = IndexOfAsync((byte)'<');
                        if (!ltTask.IsCompletedSuccessfully)
                        {
                            return AwaitThenRestartAsync(ltTask);
                        }
                        lt = ltTask.Result;
                    }
                    if (lt < 0)
                    {
                        return new ValueTask<bool>(false);
                    }
                    _pos = lt;

                    ValueTask ensureTask = EnsureAsync(_ns is null ? 12 : _ns.HeadEnsure);
                    if (!ensureTask.IsCompletedSuccessfully)
                    {
                        return AwaitThenRestartAsync(ensureTask);
                    }

                    switch (ClassifyHead())
                    {
                        case HeadKind.End:
                            return FinishAsync();
                        case HeadKind.Row:
                            return ReadRowAsync();
                        default:
                            ValueTask<bool>? skipResult = SkipMarkupOrContinue();
                            if (skipResult is null)
                            {
                                break;
                            }
                            return skipResult.Value;
                    }
                }
            }

            private ValueTask<bool> ReadRowAsync()
            {
                ValueTask<bool> beginTask = BeginRowAsync();
                if (!beginTask.IsCompletedSuccessfully)
                {
                    return ReadRowBodyAfterAsync(beginTask);
                }
                if (beginTask.Result)
                {
                    return new ValueTask<bool>(true);
                }
                return ReadRowBodyAsync();
            }

            private async ValueTask<bool> ReadRowBodyAfterAsync(ValueTask<bool> beginTask)
            {
                if (await beginTask.ConfigureAwait(false))
                {
                    return true;
                }
                return await ReadRowBodyAsync().ConfigureAwait(false);
            }

            private ValueTask<bool> ReadRowBodyAsync()
            {
                int rowStart = _pos;
                if (ParseRowInWindow())
                {
                    return new ValueTask<bool>(true);
                }
                if (_eof)
                {
                    ParseTruncatedRow(rowStart);
                    return new ValueTask<bool>(true);
                }
                return ParseRowBodySlowAsync(rowStart);
            }

            [SuppressMessage("Reliability", "CA2012:Use ValueTasks correctly",
                Justification = "The ValueTask is either returned through AwaitThenRestartAsync or consumed once after confirming synchronous completion.")]
            private ValueTask<bool>? SkipMarkupOrContinue()
            {
                ValueTask<bool> skipTask = SkipMarkupAsync();
                if (!skipTask.IsCompletedSuccessfully)
                {
                    return AwaitThenRestartAsync(skipTask);
                }
                if (skipTask.Result)
                {
                    return null;
                }
                return new ValueTask<bool>(false);
            }

            private async ValueTask<bool> AwaitThenRestartAsync(ValueTask pending)
            {
                await pending.ConfigureAwait(false);
                return await MoveNextAsync().ConfigureAwait(false);
            }

            private async ValueTask<bool> AwaitThenRestartAsync<T>(ValueTask<T> pending)
            {
                await pending.ConfigureAwait(false);
                return await MoveNextAsync().ConfigureAwait(false);
            }

            private void ParseRowBody()
            {
                int rowStart = _pos;
                while (!ParseRowInWindow())
                {
                    if (_eof)
                    {
                        ParseTruncatedRow(rowStart);
                        return;
                    }
                    RestartRowAt(rowStart);
                    Fill();
                    rowStart = _pos;
                }
            }

            private async ValueTask<bool> ParseRowBodySlowAsync(int rowStart)
            {
                while (true)
                {
                    RestartRowAt(rowStart);
                    await FillAsync().ConfigureAwait(false);
                    rowStart = _pos;
                    if (ParseRowInWindow())
                    {
                        return true;
                    }
                    if (_eof)
                    {
                        ParseTruncatedRow(rowStart);
                        return true;
                    }
                }
            }

            private void RestartRowAt(int rowStart)
            {
                _pos = rowStart;
                _acc.Reset();
                _nextCol = 0;
            }

            private void ParseTruncatedRow(int rowStart)
            {
                _endedMidMarkup = true;
                RestartRowAt(rowStart);
                ParseRow(_len);
            }

            private void DetectNamespace()
            {
                _nsChecked = true;
                Ensure(256);
                DetectNamespaceFromBuffer();
            }

            private async ValueTask<bool> DetectNamespaceThenMoveNextAsync()
            {
                _nsChecked = true;
                await EnsureAsync(256).ConfigureAwait(false);
                DetectNamespaceFromBuffer();
                return await MoveNextAsync().ConfigureAwait(false);
            }

            private void DetectNamespaceFromBuffer()
            {
                ReadOnlySpan<byte> prefix = XlsxXml.DetectElementPrefix(_buf.AsSpan(_pos, _len - _pos));
                if (!prefix.IsEmpty)
                {
                    _ns = new NsTokens(prefix);
                }
            }

            private bool BeginRow()
            {
                int gt = IndexOf((byte)'>');
                if (gt < 0)
                {
                    return MissingRowOpenTag();
                }
                return BeginRowAt(gt);
            }
            private bool ParseRowInWindow()
            {
                byte[] buf = _buf;
                int len = _len;
                int p = _pos;
                ReadOnlySpan<byte> rowEnd = _ns is null ? "</row"u8 : _ns.RowEnd;
                while (true)
                {
                    if (_ns is null)
                    {
                        p = ParseCanonicalCells(buf.AsSpan(0, len), p);
                        if (buf.AsSpan(p, Math.Min(6, len - p)).SequenceEqual("</row>"u8))
                        {
                            _pos = p + 6;
                            return true;
                        }
                    }
                    int lt = p < len && buf[p] == (byte)'<' ? p : IndexOfBounded(buf, len, p, (byte)'<');
                    if (lt < 0)
                    {
                        return false;
                    }
                    p = lt;
                    if (IsCellStart(buf, len, p))
                    {
                        p = ParseCellSpan(buf, len, p);
                        continue;
                    }
                    if (buf.AsSpan(p, Math.Min(rowEnd.Length, len - p)).StartsWith(rowEnd))
                    {
                        int gt = IndexOfBounded(buf, len, p, (byte)'>');
                        if (gt < 0)
                        {
                            return false;
                        }
                        _pos = gt + 1;
                        return true;
                    }
                    if (!SkipMarkupSpan(buf, len, ref p))
                    {
                        return false;
                    }
                }
            }

            private void ParseRow(int rowEnd)
            {
                byte[] buf = _buf;
                int len = _len;
                int p = _pos;
                while (true)
                {
                    int lt = p < len && buf[p] == (byte)'<' ? p : IndexOfBounded(buf, len, p, (byte)'<');
                    if (lt < 0 || lt >= rowEnd)
                    {
                        break;
                    }
                    p = lt;
                    if (IsCellStart(buf, len, p))
                    {
                        p = ParseCellSpan(buf, len, p);
                    }
                    else if (!SkipMarkupSpan(buf, len, ref p))
                    {
                        break;
                    }
                }
                _pos = rowEnd;
                int gt = IndexOfBounded(buf, len, _pos, (byte)'>');
                _pos = gt < 0 ? len : gt + 1;
            }

            private int ParseCellSpan(byte[] buf, int len, int p)
            {
                if (!TryScanCanonicalCellTag(buf, len, p + PrefixLength, out int gt, out int col, out int style, out Kind kind))
                {
                    gt = IndexOfBounded(buf, len, p, (byte)'>');
                    if (gt < 0)
                    {
                        return len;
                    }
                    ScanCellTagGeneric(buf.AsSpan(p, gt - p + 1), out col, out style, out kind);
                }
                if (col < 0)
                {
                    col = _nextCol;
                }
                _nextCol = col + 1;
                p = gt + 1;
                if (buf[gt - 1] == (byte)'/')
                {
                    return p;
                }

                ReadOnlySpan<byte> vOpen = VOpen;
                if (buf.AsSpan(p, Math.Min(vOpen.Length, len - p)).StartsWith(vOpen))
                {
                    int valueStart = p + vOpen.Length;
                    if (kind == Kind.Shared)
                    {
                        int end = TryEmitSharedIndex(buf, len, valueStart, col, style);
                        if (end >= 0)
                        {
                            return end;
                        }
                    }
                    int lt = IndexOfBounded(buf, len, valueStart, (byte)'<');
                    ReadOnlySpan<byte> valueCellClose = ValueCellClose;
                    if (lt >= 0 && buf.AsSpan(lt, Math.Min(valueCellClose.Length, len - lt)).StartsWith(valueCellClose))
                    {
                        ReadOnlySpan<byte> value = buf.AsSpan(valueStart, lt - valueStart);
                        if (kind == Kind.Shared)
                        {
                            EmitShared(value, col, style);
                        }
                        else
                        {
                            EmitScalarValueFast(kind, value, valueStart, col, style);
                        }
                        return lt + valueCellClose.Length;
                    }
                }
                else if (kind == Kind.Inline)
                {
                    int end = TryEmitPlainInline(buf.AsSpan(0, len), p, col, style);
                    if (end >= 0)
                    {
                        return end;
                    }
                }

                ReadOnlySpan<byte> cClose = CClose;
                int cEnd = IndexOfSeqBounded(buf, len, p, cClose);
                if (cEnd < 0)
                {
                    return len;
                }
                EmitCell(kind, buf.AsSpan(p, cEnd - p), col, style);
                return cEnd + cClose.Length;
            }

            // Consumes a run of cells in the shape Excel writes, <c r=".." s=".." t=".."><v>..</v></c> or <c .../>,
            // and stops at the first anything else, before touching any state, so ParseCellSpan takes it from there.
            private int ParseCanonicalCells(ReadOnlySpan<byte> buf, int p)
            {
                int nextCol = _nextCol;
                while (true)
                {
                    int end = TryParseCanonicalCell(buf, p, ref nextCol);
                    if (end < 0)
                    {
                        break;
                    }
                    p = end;
                }
                _nextCol = nextCol;
                return p;
            }

            [MethodImpl(MethodImplOptions.AggressiveInlining)]
            private int TryParseCanonicalCell(ReadOnlySpan<byte> buf, int p, ref int nextCol)
            {
                if (buf.Length - p < 6 || buf[p] != (byte)'<' || buf[p + 1] != (byte)'c')
                {
                    return -1;
                }
                int i = ScanCanonicalAttributes(buf, p + 2, out int col, out int style, out Kind kind);
                if (i < 0)
                {
                    return -1;
                }
                if (col < 0)
                {
                    col = nextCol;
                }
                if (buf[i] == (byte)'/')
                {
                    if (buf[i + 1] != (byte)'>')
                    {
                        return -1;
                    }
                    nextCol = col + 1;
                    return i + 2;
                }
                if (!buf.Slice(i, 4).SequenceEqual("><v>"u8))
                {
                    int end = TryParseCanonicalCellBody(buf, i, col, style, kind);
                    if (end >= 0)
                    {
                        nextCol = col + 1;
                    }
                    return end;
                }
                int start = i + 4;
                int v = ScanCanonicalValue(buf, start, kind, out int sharedIndex);
                if (v < 0 || buf.Length - v < 8 || !buf.Slice(v, 8).SequenceEqual("</v></c>"u8))
                {
                    return -1;
                }
                nextCol = col + 1;
                EmitCanonicalCell(kind, buf, start, v, col, style, sharedIndex);
                return v + 8;
            }

            [MethodImpl(MethodImplOptions.NoInlining)]
            private int TryParseCanonicalCellBody(ReadOnlySpan<byte> buf, int i, int col, int style, Kind kind)
            {
                if (buf[i] != (byte)'>')
                {
                    return -1;
                }
                if (kind == Kind.Inline)
                {
                    return TryEmitPlainInline(buf, i + 1, col, style);
                }
                int start = SkipFormula(buf, i + 1);
                if (start < 0 || !buf[start..].StartsWith("<v>"u8))
                {
                    return -1;
                }
                start += 3;
                int v = ScanCanonicalValue(buf, start, kind, out int sharedIndex);
                if (v < 0 || !buf[v..].StartsWith("</v></c>"u8))
                {
                    return -1;
                }
                EmitCanonicalCell(kind, buf, start, v, col, style, sharedIndex);
                return v + 8;
            }

            // Formula text and attributes hold no raw '<', so the next '<' after the start tag is the end tag.
            private static int SkipFormula(ReadOnlySpan<byte> buf, int p)
            {
                if (buf.Length - p < 3 || buf[p] != (byte)'<' || buf[p + 1] != (byte)'f' || !IsBoundary(buf[p + 2]))
                {
                    return -1;
                }
                int gt = buf[(p + 2)..].IndexOfAny((byte)'<', (byte)'>');
                if (gt < 0 || buf[p + 2 + gt] != (byte)'>')
                {
                    return -1;
                }
                gt += p + 2;
                if (buf[gt - 1] == (byte)'/')
                {
                    return gt + 1;
                }
                int lt = buf[(gt + 1)..].IndexOf((byte)'<');
                if (lt < 0)
                {
                    return -1;
                }
                lt += gt + 1;
                return buf[lt..].StartsWith("</f>"u8) ? lt + 4 : -1;
            }

            // A shared string's value must be its index in at most 9 digits; any other value runs to the next markup.
            [MethodImpl(MethodImplOptions.AggressiveInlining)]
            private static int ScanCanonicalValue(ReadOnlySpan<byte> buf, int start, Kind kind, out int sharedIndex)
            {
                sharedIndex = 0;
                int v = start;
                if (kind != Kind.Shared)
                {
                    while ((uint)v < (uint)buf.Length && buf[v] != (byte)'<')
                    {
                        v++;
                    }
                    return v;
                }
                while ((uint)v < (uint)buf.Length && (uint)(buf[v] - '0') <= 9)
                {
                    sharedIndex = (sharedIndex * 10) + (buf[v] - '0');
                    v++;
                }
                if (v - start is 0 or > 9)
                {
                    return -1;
                }
                return v;
            }

            // Returns the index of the byte after the attributes, which leaves at least 6 bytes in buf, or -1.
            [MethodImpl(MethodImplOptions.AggressiveInlining)]
            private static int ScanCanonicalAttributes(ReadOnlySpan<byte> buf, int i, out int col, out int style, out Kind kind)
            {
                col = -1;
                style = 0;
                kind = Kind.Number;
                while (true)
                {
                    if (buf.Length - i < 6)
                    {
                        return -1;
                    }
                    if (buf[i] != (byte)' ')
                    {
                        return i;
                    }
                    if (buf[i + 2] != (byte)'=' || buf[i + 3] != (byte)'"')
                    {
                        return -1;
                    }
                    byte name = buf[i + 1];
                    i += 4;
                    int valueStart = i;
                    switch (name)
                    {
                        case (byte)'r':
                            int letters = 0;
                            while ((uint)i < (uint)buf.Length && (uint)(buf[i] - 'A') <= 25)
                            {
                                letters = (letters * 26) + (buf[i] - 'A' + 1);
                                i++;
                            }
                            if (i - valueStart is 0 or > 3)
                            {
                                return -1;
                            }
                            col = letters - 1;
                            while ((uint)i < (uint)buf.Length && (uint)(buf[i] - '0') <= 9)
                            {
                                i++;
                            }
                            break;
                        case (byte)'s':
                            int value = 0;
                            while ((uint)i < (uint)buf.Length && (uint)(buf[i] - '0') <= 9)
                            {
                                value = (value * 10) + (buf[i] - '0');
                                i++;
                            }
                            if (i - valueStart is 0 or > 9)
                            {
                                return -1;
                            }
                            style = value;
                            break;
                        case (byte)'t':
                            while ((uint)i < (uint)buf.Length && buf[i] != (byte)'"')
                            {
                                i++;
                            }
                            kind = ClassifyKind(buf[valueStart..i]);
                            break;
                        default:
                            return -1;
                    }
                    if ((uint)i >= (uint)buf.Length || buf[i] != (byte)'"')
                    {
                        return -1;
                    }
                    i++;
                }
            }

            [MethodImpl(MethodImplOptions.AggressiveInlining)]
            private void EmitCanonicalCell(Kind kind, ReadOnlySpan<byte> buf, int start, int end, int col, int style, int sharedIndex)
            {
                switch (kind)
                {
                    case Kind.Shared:
                        var (sharedStart, sharedLength, validIndex) = WorkbookLookups.SharedAt(_sharedOffsets, sharedIndex);
                        _acc.Add(col, sharedStart, sharedLength, CellType.ExcelString, style, CellValueSource.Shared, sharedIndex: validIndex);
                        break;
                    case Kind.Number:
                        ReadOnlySpan<byte> number = buf[start..end];
                        CellType cellType = WorkbookLookups.IsDateStyle(_styleIsDate, style) ? CellType.Date : CellType.Number;
                        bool hasNumber = FastDouble.TryParseLossless(number, out double parsed);
                        _acc.Add(col, start, number.Length, cellType, style, CellValueSource.RowBuffer, number: parsed, hasNumber: hasNumber);
                        break;
                    default:
                        EmitScalarValueFast(kind, buf[start..end], start, col, style);
                        break;
                }
            }

            private int TryEmitSharedIndex(byte[] buf, int len, int valueStart, int col, int style)
            {
                int i = valueStart;
                int index = 0;
                while (i < len && (uint)(buf[i] - '0') <= 9)
                {
                    index = (index * 10) + (buf[i] - '0');
                    i++;
                }
                ReadOnlySpan<byte> valueCellClose = ValueCellClose;
                if (i - valueStart is 0 or > 9 || !buf.AsSpan(i, Math.Min(valueCellClose.Length, len - i)).StartsWith(valueCellClose))
                {
                    return -1;
                }
                var (start, length, sharedIndex) = WorkbookLookups.SharedAt(_sharedOffsets, index);
                _acc.Add(col, start, length, CellType.ExcelString, style, CellValueSource.Shared, sharedIndex: sharedIndex);
                return i + valueCellClose.Length;
            }

            private int TryEmitPlainInline(ReadOnlySpan<byte> buf, int p, int col, int style)
            {
                if (!buf[p..].StartsWith("<is><t>"u8))
                {
                    return -1;
                }
                int textStart = p + 7;
                int rel = XlsxXml.IndexOfMarkup(buf[textStart..], out bool mayEscape);
                if (rel < 0)
                {
                    return -1;
                }
                int lt = textStart + rel;
                bool plain = buf[lt] == (byte)'<' && !(mayEscape && buf.Slice(textStart, rel).IndexOf("_x"u8) >= 0);
                if (!plain)
                {
                    int close = buf[lt..].IndexOf((byte)'<');
                    if (close < 0)
                    {
                        return -1;
                    }
                    lt += close;
                }
                if (!buf[lt..].StartsWith("</t></is></c>"u8))
                {
                    return -1;
                }
                if (plain)
                {
                    _acc.Add(col, textStart, rel, CellType.ExcelString, style, CellValueSource.RowBuffer);
                    return lt + 13;
                }
                // Entities, _xHHHH_ escapes and carriage returns: the single run holds no '<', so no CDATA either.
                int vStart = _acc.ValueLength;
                AppendDecoded(buf[textStart..lt]);
                _acc.Add(col, vStart, _acc.ValueLength - vStart, CellType.ExcelString, style, CellValueSource.RowValues);
                return lt + 13;
            }

            private enum HeadKind { End, Row, Skip }

            private HeadKind ClassifyHead()
            {
                int avail = _len - _pos;
                if (avail < 2)
                {
                    return HeadKind.Skip;
                }
                if (_ns is not null)
                {
                    return ClassifyHeadPrefixed(_buf.AsSpan(_pos, avail));
                }
                switch (_buf[_pos + 1])
                {
                    case (byte)'r':
                        var rowHead = _buf.AsSpan(_pos, Math.Min(5, avail));
                        return rowHead.StartsWith("<row"u8) && (rowHead.Length < 5 || IsBoundary(rowHead[4]))
                            ? HeadKind.Row
                            : HeadKind.Skip;
                    case (byte)'/':
                        var endHead = _buf.AsSpan(_pos, Math.Min(11, avail));
                        return endHead.StartsWith("</sheetData"u8) || endHead.StartsWith("</worksheet"u8)
                            ? HeadKind.End
                            : HeadKind.Skip;
                    default:
                        return HeadKind.Skip;
                }
            }

            private HeadKind ClassifyHeadPrefixed(ReadOnlySpan<byte> head)
            {
                if (StartsWithElement(head, _ns!.RowOpen))
                {
                    return HeadKind.Row;
                }
                if (head.StartsWith(_ns.SheetDataEnd) || head.StartsWith(_ns.WorksheetEnd))
                {
                    return HeadKind.End;
                }
                return HeadKind.Skip;
            }

            private static bool StartsWithElement(ReadOnlySpan<byte> span, ReadOnlySpan<byte> token)
            {
                return span.StartsWith(token) && (span.Length == token.Length || IsBoundary(span[token.Length]));
            }

            [MethodImpl(MethodImplOptions.AggressiveInlining)]
            private bool IsCellStart(byte[] buf, int len, int p)
            {
                int avail = len - p;
                if (_ns is not null)
                {
                    return StartsWithElement(buf.AsSpan(p, avail), _ns.CellOpen);
                }
                if (avail < 2 || buf[p + 1] != (byte)'c')
                {
                    return false;
                }
                var cellHead = buf.AsSpan(p, Math.Min(3, avail));
                return cellHead.StartsWith("<c"u8) && (cellHead.Length < 3 || IsBoundary(cellHead[2]));
            }

            private ValueTask<bool> BeginRowAsync()
            {
                int rel = _buf.AsSpan(_pos, _len - _pos).IndexOf((byte)'>');
                if (rel >= 0)
                {
                    return new ValueTask<bool>(BeginRowAt(_pos + rel));
                }
                return _eof ? new ValueTask<bool>(MissingRowOpenTag()) : BeginRowSlowAsync();
            }

            private async ValueTask<bool> BeginRowSlowAsync()
            {
                int gt = await IndexOfSlowAsync((byte)'>').ConfigureAwait(false);
                if (gt < 0)
                {
                    return MissingRowOpenTag();
                }
                return BeginRowAt(gt);
            }

            private bool BeginRowAt(int gt)
            {
                if (_trackRowIndex)
                {
                    AdvanceRowIndex(_buf.AsSpan(_pos, gt - _pos));
                }
                _pos = gt + 1;
                _acc.Reset();
                _nextCol = 0;
                return _buf[gt - 1] == '/';
            }

            private bool MissingRowOpenTag()
            {
                _endedMidMarkup = true;
                if (_trackRowIndex)
                {
                    _rowIndex++;
                }
                _pos = _len;
                _acc.Reset();
                _nextCol = 0;
                return true;
            }

            [MethodImpl(MethodImplOptions.NoInlining)]
            private void AdvanceRowIndex(ReadOnlySpan<byte> rowTag)
            {
                int rowNumber = XlsxXml.ParseIntOr(XlsxXml.Attr(rowTag, "r"u8), 0);
                if (rowNumber > 0)
                {
                    _rowIndex = rowNumber - 1;
                    return;
                }
                // A row without r follows the previous one; a chunk cut mid-sheet has no previous one to follow.
                if (_rowIndex >= 0 || !_startsMidSheet)
                {
                    _rowIndex++;
                }
            }

            [MethodImpl(MethodImplOptions.AggressiveInlining)]
            private static bool TryScanCanonicalCellTag(byte[] buf, int len, int i, out int gt, out int col, out int style, out Kind kind)
            {
                gt = -1;
                col = -1;
                style = 0;
                kind = Kind.Number;
                i += 2;
                while (true)
                {
                    if (len - i < 6)
                    {
                        return false;
                    }
                    byte b = buf[i];
                    if (b == (byte)'>')
                    {
                        gt = i;
                        return true;
                    }
                    if (b == (byte)'/')
                    {
                        gt = i + 1;
                        return buf[gt] == (byte)'>';
                    }
                    if (b != (byte)' ' || buf[i + 2] != (byte)'=' || buf[i + 3] != (byte)'"')
                    {
                        return false;
                    }
                    byte name = buf[i + 1];
                    i += 4;
                    int valueStart = i;
                    switch (name)
                    {
                        case (byte)'r':
                            int letters = 0;
                            while (i < len && (uint)(buf[i] - 'A') <= 25)
                            {
                                letters = (letters * 26) + (buf[i] - 'A' + 1);
                                i++;
                            }
                            if (i - valueStart is 0 or > 3)
                            {
                                return false;
                            }
                            col = letters - 1;
                            while (i < len && (uint)(buf[i] - '0') <= 9)
                            {
                                i++;
                            }
                            break;
                        case (byte)'s':
                            int value = 0;
                            while (i < len && (uint)(buf[i] - '0') <= 9)
                            {
                                value = (value * 10) + (buf[i] - '0');
                                i++;
                            }
                            if (i - valueStart is 0 or > 9)
                            {
                                return false;
                            }
                            style = value;
                            break;
                        case (byte)'t':
                            while (i < len && buf[i] != (byte)'"')
                            {
                                i++;
                            }
                            kind = ClassifyKind(buf.AsSpan(valueStart, i - valueStart));
                            break;
                        default:
                            return false;
                    }
                    if (i >= len || buf[i] != (byte)'"')
                    {
                        return false;
                    }
                    i++;
                }
            }

            [MethodImpl(MethodImplOptions.NoInlining)]
            private static void ScanCellTagGeneric(ReadOnlySpan<byte> open, out int col, out int style, out Kind kind)
            {
                ScanCellAttributes(open, out var rRef, out var sVal, out var tVal);
                col = XlsxXml.ColumnIndex(rRef);
                style = XlsxXml.ParseIntOr(sVal, 0);
                kind = ClassifyKind(tVal);
            }

            private static void ScanCellAttributes(
                ReadOnlySpan<byte> open,
                out ReadOnlySpan<byte> rRef,
                out ReadOnlySpan<byte> sVal,
                out ReadOnlySpan<byte> tVal)
            {
                rRef = sVal = tVal = default;
                int pos = XlsxXml.ElementNameEnd(open);
                while (XlsxXml.NextAttribute(open, ref pos, out ReadOnlySpan<byte> name, out ReadOnlySpan<byte> value))
                {
                    if (name.Length != 1)
                    {
                        continue;
                    }
                    if (name[0] == (byte)'r') { rRef = value; }
                    else if (name[0] == (byte)'s') { sVal = value; }
                    else if (name[0] == (byte)'t') { tVal = value; }
                }
            }

            private enum Kind { Number, Shared, Inline, Bool, Error, Formula, IsoDate }

            [MethodImpl(MethodImplOptions.AggressiveInlining)]
            private static Kind ClassifyKind(ReadOnlySpan<byte> t)
            {
                return t.Length switch
                {
                    1 => t[0] switch
                    {
                        (byte)'s' => Kind.Shared,
                        (byte)'b' => Kind.Bool,
                        (byte)'e' => Kind.Error,
                        (byte)'d' => Kind.IsoDate,
                        _ => Kind.Number,
                    },
                    3 => Kind.Formula,
                    9 => Kind.Inline,
                    _ => Kind.Number,
                };
            }

            private void EmitShared(ReadOnlySpan<byte> indexText, int col, int style)
            {
                if (Utf8Parser.TryParse(indexText, out int index, out _) && index >= 0)
                {
                    var (start, len, sharedIndex) = WorkbookLookups.SharedAt(_sharedOffsets, index);
                    _acc.Add(col, start, len, CellType.ExcelString, style, CellValueSource.Shared, sharedIndex: sharedIndex);
                    return;
                }
                _acc.Add(col, _acc.ValueLength, 0, CellType.ExcelString, style, CellValueSource.RowValues);
            }

            private void EmitCell(Kind kind, ReadOnlySpan<byte> inner, int col, int style)
            {
                if (kind == Kind.Shared)
                {
                    EmitShared(ElementText(inner, VOpen, VClose), col, style);
                    return;
                }

                if (kind != Kind.Inline)
                {
                    ReadOnlySpan<byte> value = ElementText(inner, VOpen, VClose);
                    if (value.IsEmpty && kind is Kind.Number or Kind.Bool or Kind.Error or Kind.IsoDate)
                    {
                        return;
                    }
                    EmitScalarValue(kind, value, col, style);
                    return;
                }

                int vStart = _acc.ValueLength;
                Span<byte> dst = _acc.ReserveValueSpan(inner.Length);
                int written = _ns is null
                    ? XlsxXml.WriteTextRuns(inner, dst)
                    : XlsxXml.WriteTextRuns(inner, dst, _ns.TOpen, _ns.TClose, _ns.RPhOpen, _ns.RPhClose);
                _acc.Advance(written);
                _acc.Add(col, vStart, _acc.ValueLength - vStart, CellType.ExcelString, style, CellValueSource.RowValues);
            }

            private void EmitScalarValue(Kind kind, ReadOnlySpan<byte> v, int col, int style)
            {
                if (kind == Kind.IsoDate)
                {
                    EmitIsoDate(v, col, style);
                    return;
                }
                CellType cellType = kind switch
                {
                    Kind.Bool => CellType.Boolean,
                    Kind.Error => CellType.Error,
                    Kind.Formula => CellType.ExcelString,
                    _ => WorkbookLookups.IsDateStyle(_styleIsDate, style) ? CellType.Date : CellType.Number,
                };
                int vStart = _acc.ValueLength;
                if (kind == Kind.Formula)
                {
                    AppendDecoded(v);
                    _acc.Add(col, vStart, _acc.ValueLength - vStart, cellType, style, CellValueSource.RowValues);
                    return;
                }
                AppendRaw(v);
                double number = 0;
                bool hasNumber = kind == Kind.Number && FastDouble.TryParseLossless(v, out number);
                _acc.Add(col, vStart, _acc.ValueLength - vStart, cellType, style, CellValueSource.RowValues,
                    number: number, hasNumber: hasNumber);
            }

            private void EmitScalarValueFast(Kind kind, ReadOnlySpan<byte> v, int valueStart, int col, int style)
            {
                if (kind == Kind.IsoDate || (kind == Kind.Formula && (v.IndexOfAny((byte)'&', (byte)'\r') >= 0 || v.IndexOf("_x"u8) >= 0)))
                {
                    EmitScalarValue(kind, v, col, style);
                    return;
                }
                CellType cellType = kind switch
                {
                    Kind.Bool => CellType.Boolean,
                    Kind.Error => CellType.Error,
                    Kind.Formula => CellType.ExcelString,
                    _ => WorkbookLookups.IsDateStyle(_styleIsDate, style) ? CellType.Date : CellType.Number,
                };
                double number = 0;
                bool hasNumber = kind == Kind.Number && FastDouble.TryParseLossless(v, out number);
                _acc.Add(col, valueStart, v.Length, cellType, style, CellValueSource.RowBuffer,
                    number: number, hasNumber: hasNumber);
            }

            private void EmitIsoDate(ReadOnlySpan<byte> v, int col, int style)
            {
                if (TryParseIsoDate(v, _reader.IsDate1904, out DateTime dt))
                {
                    if (!ExcelEpoch.TryOADateToSerial(dt.ToOADate(), _reader.IsDate1904, out double serial))
                    {
                        // No serial exists before the workbook epoch; Cell.TryGetDateTime parses the kept text instead.
                        int textStart = _acc.ValueLength;
                        AppendRaw(v);
                        _acc.Add(col, textStart, _acc.ValueLength - textStart, CellType.Date, style, CellValueSource.RowValues);
                        return;
                    }
                    int start = _acc.ValueLength;
                    Span<byte> dst = _acc.ReserveValueSpan(32);
                    CellFormatter.TryFormatDouble(serial, dst, out int written);
                    _acc.Advance(written);
                    _acc.Add(col, start, written, CellType.Date, style, CellValueSource.RowValues, number: serial, hasNumber: true);
                    return;
                }
                int s = _acc.ValueLength;
                AppendRaw(v);
                _acc.Add(col, s, _acc.ValueLength - s, CellType.ExcelString, style, CellValueSource.RowValues);
            }

            [SkipLocalsInit]
            private static bool TryParseIsoDate(ReadOnlySpan<byte> utf8, bool date1904, out DateTime value)
            {
                if (utf8.Length is 0 or > 40)
                {
                    value = default;
                    return false;
                }
                if (FastDate.TryParse(utf8, out value))
                {
                    return value.Year >= 100 || RejectDate(out value);
                }
                Span<char> chars = stackalloc char[40];
                for (int i = 0; i < utf8.Length; i++)
                {
                    chars[i] = (char)utf8[i];
                }
                // A cell has no time zone: keep the clock time as written and drop any offset, so the
                // result never depends on the machine's zone.
                const DateTimeStyles dateParseFlag = DateTimeStyles.AssumeUniversal | DateTimeStyles.AllowWhiteSpaces;
                if (!DateTimeOffset.TryParse(chars[..utf8.Length], CultureInfo.InvariantCulture, dateParseFlag, out DateTimeOffset parsed))
                {
                    value = default;
                    return false;
                }
                int colon = utf8.IndexOf((byte)':');
                bool timeOnly = colon >= 0 && utf8[..colon].IndexOfAny((byte)'-', (byte)'/') < 0;
                if (!timeOnly)
                {
                    value = parsed.DateTime;
                    return value.Year >= 100 || RejectDate(out value);
                }
                value = (date1904 ? new DateTime(1904, 1, 1) : new DateTime(1899, 12, 31)) + parsed.TimeOfDay;
                return true;
            }

            private static bool RejectDate(out DateTime value)
            {
                value = default;
                return false;
            }

            private static ReadOnlySpan<byte> ElementText(ReadOnlySpan<byte> inner, ReadOnlySpan<byte> openTag, ReadOnlySpan<byte> closeTag)
            {
                int s = inner.IndexOf(openTag);
                if (s < 0)
                {
                    return AttributedElementText(inner, openTag, closeTag);
                }
                s += openTag.Length;
                int e = inner[s..].IndexOf(closeTag);
                return e < 0 ? default : inner.Slice(s, e);
            }

            // Excel writes <v xml:space="preserve"> for a formula's text result with whitespace at either end.
            [MethodImpl(MethodImplOptions.NoInlining)]
            private static ReadOnlySpan<byte> AttributedElementText(ReadOnlySpan<byte> inner, ReadOnlySpan<byte> openTag, ReadOnlySpan<byte> closeTag)
            {
                ReadOnlySpan<byte> name = openTag[..^1];
                int from = 0;
                while (true)
                {
                    int s = inner[from..].IndexOf(name);
                    if (s < 0)
                    {
                        return default;
                    }
                    int afterName = from + s + name.Length;
                    if (afterName < inner.Length && inner[afterName] is (byte)' ' or (byte)'\t' or (byte)'\r' or (byte)'\n')
                    {
                        int gt = inner[afterName..].IndexOf((byte)'>');
                        if (gt < 0 || inner[afterName + gt - 1] == (byte)'/')
                        {
                            return default;
                        }
                        int textStart = afterName + gt + 1;
                        int e = inner[textStart..].IndexOf(closeTag);
                        return e < 0 ? default : inner.Slice(textStart, e);
                    }
                    from = afterName;
                }
            }

            private void AppendDecoded(ReadOnlySpan<byte> src)
            {
                if (src.IsEmpty)
                {
                    return;
                }
                Span<byte> dst = _acc.ReserveValueSpan(src.Length);
                _acc.Advance(XlsxXml.UnescapeXString(dst[..XlsxXml.Decode(src, dst)]));
            }

            private void AppendRaw(ReadOnlySpan<byte> src)
            {
                if (src.IsEmpty)
                {
                    return;
                }
                Span<byte> dst = _acc.ReserveValueSpan(src.Length);
                src.CopyTo(dst);
                _acc.Advance(src.Length);
            }

            private bool SkipMarkup()
            {
                Ensure(9);
                if (_buf.AsSpan(_pos, Math.Min(4, _len - _pos)).StartsWith("<!--"u8))
                {
                    int end = IndexOfSeq("-->"u8);
                    _pos = end < 0 ? _len : end + 3;
                    return end >= 0;
                }
                if (_buf.AsSpan(_pos, Math.Min(9, _len - _pos)).StartsWith("<![CDATA["u8))
                {
                    int end = IndexOfSeq("]]>"u8);
                    _pos = end < 0 ? _len : end + 3;
                    return end >= 0;
                }

                int skip = IndexOf((byte)'>');
                if (skip < 0)
                {
                    return false;
                }
                _pos = skip + 1;
                return true;
            }

            private async ValueTask<bool> SkipMarkupAsync()
            {
                await EnsureAsync(9).ConfigureAwait(false);
                if (_buf.AsSpan(_pos, Math.Min(4, _len - _pos)).StartsWith("<!--"u8))
                {
                    int end = await IndexOfSeqAsync(MarkupSeq.CommentEnd).ConfigureAwait(false);
                    _pos = end < 0 ? _len : end + 3;
                    return end >= 0;
                }
                if (_buf.AsSpan(_pos, Math.Min(9, _len - _pos)).StartsWith("<![CDATA["u8))
                {
                    int end = await IndexOfSeqAsync(MarkupSeq.CDataEnd).ConfigureAwait(false);
                    _pos = end < 0 ? _len : end + 3;
                    return end >= 0;
                }

                int skip = await IndexOfAsync((byte)'>').ConfigureAwait(false);
                if (skip < 0)
                {
                    return false;
                }
                _pos = skip + 1;
                return true;
            }

            private static bool SkipMarkupSpan(byte[] buf, int len, ref int p)
            {
                if (buf.AsSpan(p, Math.Min(4, len - p)).StartsWith("<!--"u8))
                {
                    int end = IndexOfSeqBounded(buf, len, p, "-->"u8);
                    p = end < 0 ? len : end + 3;
                    return end >= 0;
                }
                if (buf.AsSpan(p, Math.Min(9, len - p)).StartsWith("<![CDATA["u8))
                {
                    int end = IndexOfSeqBounded(buf, len, p, "]]>"u8);
                    p = end < 0 ? len : end + 3;
                    return end >= 0;
                }

                int skip = IndexOfBounded(buf, len, p, (byte)'>');
                if (skip < 0)
                {
                    return false;
                }
                p = skip + 1;
                return true;
            }

            internal static bool IsBoundary(byte b)
            {
                return b is (byte)' ' or (byte)'>' or (byte)'/' or (byte)'\t' or (byte)'\r' or (byte)'\n';
            }

            private int IndexOf(byte b)
            {
                while (true)
                {
                    int rel = _buf.AsSpan(_pos, _len - _pos).IndexOf(b);
                    if (rel >= 0)
                    {
                        return _pos + rel;
                    }
                    if (_eof)
                    {
                        return -1;
                    }
                    Fill();
                }
            }

            private int IndexOfSeq(ReadOnlySpan<byte> seq)
            {
                while (true)
                {
                    int rel = _buf.AsSpan(_pos, _len - _pos).IndexOf(seq);
                    if (rel >= 0)
                    {
                        return _pos + rel;
                    }
                    if (_eof)
                    {
                        return -1;
                    }
                    Fill();
                }
            }

            private static int IndexOfBounded(byte[] buf, int boundExclusive, int from, byte b)
            {
                int rel = buf.AsSpan(from, boundExclusive - from).IndexOf(b);
                return rel < 0 ? -1 : from + rel;
            }

            private static int IndexOfSeqBounded(byte[] buf, int boundExclusive, int from, ReadOnlySpan<byte> seq)
            {
                int rel = buf.AsSpan(from, boundExclusive - from).IndexOf(seq);
                return rel < 0 ? -1 : from + rel;
            }

            private ValueTask<int> IndexOfAsync(byte b)
            {
                int rel = _buf.AsSpan(_pos, _len - _pos).IndexOf(b);
                if (rel >= 0)
                {
                    return new ValueTask<int>(_pos + rel);
                }
                return _eof ? new ValueTask<int>(-1) : IndexOfSlowAsync(b);
            }

            private async ValueTask<int> IndexOfSlowAsync(byte b)
            {
                do
                {
                    await FillAsync().ConfigureAwait(false);
                    int rel = _buf.AsSpan(_pos, _len - _pos).IndexOf(b);
                    if (rel >= 0)
                    {
                        return _pos + rel;
                    }
                }
                while (!_eof);
                return -1;
            }

            private enum MarkupSeq { CommentEnd, CDataEnd }

            private int FindSeq(MarkupSeq seq, int start)
            {
                int rel = seq == MarkupSeq.CommentEnd
                    ? _buf.AsSpan(start, _len - start).IndexOf("-->"u8)
                    : _buf.AsSpan(start, _len - start).IndexOf("]]>"u8);
                return rel < 0 ? -1 : start + rel;
            }

            private ValueTask<int> IndexOfSeqAsync(MarkupSeq seq)
            {
                int index = FindSeq(seq, _pos);
                if (index >= 0)
                {
                    return new ValueTask<int>(index);
                }
                return _eof ? new ValueTask<int>(-1) : IndexOfSeqFromAsync(seq);
            }

            private async ValueTask<int> IndexOfSeqFromAsync(MarkupSeq seq)
            {
                do
                {
                    await FillAsync().ConfigureAwait(false);
                    int index = FindSeq(seq, _pos);
                    if (index >= 0)
                    {
                        return index;
                    }
                }
                while (!_eof);
                return -1;
            }

        }
    }
}
