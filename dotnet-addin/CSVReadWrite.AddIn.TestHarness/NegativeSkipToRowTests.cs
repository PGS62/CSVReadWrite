using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using CSVReadWrite.AddIn.Core;

namespace CSVReadWrite.AddIn.TestHarness
{
    // Negative SkipToRow counts from the end of the file: -1 is the last row. It must give exactly
    // what the equivalent positive SkipToRow gives. The workbook's tests 337 to 348 cover the
    // same ground for modCSVReadWrite.bas.
    internal static class NegativeSkipToRowTests
    {
        private sealed class Args
        {
            internal object ConvertTypes = false;
            internal object Delimiter = ",";
            internal bool IgnoreRepeated;
            internal string Comment = "";
            internal bool IgnoreEmptyLines;
            internal int HeaderRowNum;
            internal int SkipToRow;
            internal int NumRows;
            internal object SkipToCol = 1;
            internal object Encoding;
            internal CallContext Context = CallContext.Com;
        }

        private static object Read(string fileName, Args a, out object headerRow)
        {
            headerRow = null;
            return CsvReader.CSVRead(fileName, a.ConvertTypes, a.Delimiter, a.IgnoreRepeated, "Y-M-D", a.Comment, a.IgnoreEmptyLines,
                a.HeaderRowNum, a.SkipToRow, a.SkipToCol, a.NumRows, 0, null, null, null, "", a.Encoding, "", ref headerRow, a.Context);
        }

        private static bool SameCells(object observed, object[,] expected)
        {
            var obs = observed as Array;
            if (obs == null || obs.Rank != 2) return false;
            if (obs.GetLength(0) != expected.GetLength(0) || obs.GetLength(1) != expected.GetLength(1)) return false;
            for (int i = 0; i < expected.GetLength(0); i++)
                for (int j = 0; j < expected.GetLength(1); j++)
                    if (!Equals(obs.GetValue(i + obs.GetLowerBound(0), j + obs.GetLowerBound(1)), expected[i, j])) return false;
            return true;
        }

        internal static void Run(Action<string, bool, object> check)
        {
            string folder = Path.Combine(Path.GetTempPath(), "CSVReadWriteHarness_" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(folder);
            try
            {
                FixedCases(check, Path.Combine(folder, "case.csv"));
                GeneratedFiles(check, Path.Combine(folder, "gen.csv"), 80, false);
                GeneratedFiles(check, Path.Combine(folder, "gen.csv"), 300, true);
                RandomCharacters(check, Path.Combine(folder, "random.csv"));
                ShortReads(check);
            }
            finally
            {
                Directory.Delete(folder, true);
            }
        }

        // Each case is read as CSV text and from a file. expected is the cells, or an error string.
        private static void FixedCases(Action<string, bool, object> check, string file)
        {
            Action<string, string, Args, object, object[,]> test = (name, csv, a, expected, expectedHeader) =>
            {
                File.WriteAllText(file, csv, new UTF8Encoding(false));
                foreach (bool fromFile in new[] { false, true })
                {
                    object hr;
                    object observed = Read(fromFile ? file : csv, a, out hr);
                    var cells = expected as object[,];
                    bool ok = cells == null ? Equals(observed, expected) : SameCells(observed, cells);
                    string what = "Negative SkipToRow: " + name + (fromFile ? ", from file" : ", from text");
                    check(what, ok, observed);
                    if (expectedHeader != null) check(what + ", HeaderRow", SameCells(hr, expectedHeader), hr);
                }
            };

            const string simple = "h,i\n1,2\n3,4\n5,6\n";
            var header = new object[,] { { "h", "i" } };
            test("-1 is the last row", simple, new Args { SkipToRow = -1 }, new object[,] { { "5", "6" } }, null);
            test("no line ending after the last row", "1,2\r\n3,4", new Args { SkipToRow = -1 }, new object[,] { { "3", "4" } }, null);
            test("carriage return line endings", "1,2\r3,4\r5,6\r", new Args { SkipToRow = -2 },
                new object[,] { { "3", "4" }, { "5", "6" } }, null);
            test("-2 with NumRows 1", simple, new Args { SkipToRow = -2, NumRows = 1 }, new object[,] { { "3", "4" } }, null);
            test("NumRows beyond the end is padded", simple, new Args { SkipToRow = -1, NumRows = 2 },
                new object[,] { { "5", "6" }, { "", "" } }, null);
            test("the first row", simple, new Args { SkipToRow = -4, NumRows = 1 }, new object[,] { { "h", "i" } }, null);
            test("a file of one row", "1,2\n", new Args { SkipToRow = -1 }, new object[,] { { "1", "2" } }, null);
            test("as wide as the skipped rows", "a,b,c\n1,2\n", new Args { SkipToRow = -1 }, new object[,] { { "1", "2", "" } }, null);
            test("line ending in a quoted field", "a,b\n1,\"x\ny\"\n", new Args { SkipToRow = -1 }, new object[,] { { "1", "x\ny" } }, null);
            test("doubled quotes", "a,b\n1,\"x\"\"\n\"\"y\"\n", new Args { SkipToRow = -1 }, new object[,] { { "1", "x\"\n\"y" } }, null);
            test("unmatched quote runs to the end", "a,b\n1,\"x\n3,4\n", new Args { SkipToRow = -1 },
                new object[,] { { "1", "\"x\n3,4\n" } }, null);

            // Neither comments nor empty lines are rows; a quote in a comment doesn't open a field,
            // and a line that only looks like a comment inside a quoted field isn't one.
            const string comments = "#c\n1,2\n\n#don\"t\n3,\"4\n#x\"\n\n#last\n\n";
            test("Comment and IgnoreEmptyLines", comments, new Args { SkipToRow = -1, Comment = "#", IgnoreEmptyLines = true },
                new object[,] { { "3", "4\n#x" } }, null);
            test("empty lines count unless ignored", "1,2\n\n", new Args { SkipToRow = -2, NumRows = 1 },
                new object[,] { { "1", "2" } }, null);
            test("IgnoreRepeated", ",,1,,2,,\n,,3,,4,,\n", new Args { SkipToRow = -1, IgnoreRepeated = true },
                new object[,] { { "3", "4" } }, null);
            test("delimiter holding a quote", "a|\"|b\nc|\"|d\n", new Args { SkipToRow = -1, Delimiter = "|\"|" },
                new object[,] { { "c", "d" } }, null);

            test("header row returned in HeaderRow", simple, new Args { HeaderRowNum = 1, SkipToRow = -1, ConvertTypes = "N" },
                new object[,] { { 5.0, 6.0 } }, header);
            test("landing on the header returns it", "1,i\n1,2\n", new Args { HeaderRowNum = 1, SkipToRow = -2, ConvertTypes = "N" },
                new object[,] { { "1", "i" }, { 1.0, 2.0 } }, new object[,] { { "1", "i" } });
            test("SkipToCol by header", simple, new Args { HeaderRowNum = 1, SkipToRow = -1, SkipToCol = "i" },
                new object[,] { { "6" } }, null);
            test("above the header is an error", simple, new Args { HeaderRowNum = 3, SkipToRow = -3 },
                "#CSVRead: SkipToRow (-3) is row 2 of the file, which is above HeaderRowNum (3)!", null);

            test("before the first row is an error", simple, new Args { SkipToRow = -5 },
                "#CSVRead: SkipToRow (-5) counts back further than the number of rows in the file (4)!", null);
            test("before the first row is an error with NumRows too", simple, new Args { SkipToRow = -5, NumRows = 2 },
                "#CSVRead: SkipToRow (-5) counts back further than the number of rows in the file (4)!", null);
            test("the most negative SkipToRow", simple, new Args { SkipToRow = int.MinValue },
                "#CSVRead: SkipToRow (-2147483648) counts back further than the number of rows in the file (4)!", null);
            test("the error says which rows were counted", comments, new Args { SkipToRow = -3, Comment = "#", IgnoreEmptyLines = true },
                "#CSVRead: SkipToRow (-3) counts back further than the number of not commented, not empty rows in the file (2)!", null);

            // Read as plain text: quotes, Comment and IgnoreEmptyLines play no part.
            const string text = "a,\"b\n#c\n\nd,e\"\n";
            test("Delimiter FALSE", text, new Args { SkipToRow = -3, Delimiter = false, Comment = "#", IgnoreEmptyLines = true },
                new object[,] { { "#c" }, { "" }, { "d,e\"" } }, null);
            test("Delimiter FALSE, before the first line", text, new Args { SkipToRow = -5, Delimiter = false },
                "#CSVRead: SkipToRow (-5) counts back further than the number of lines in the file (4)!", null);

            // The Function Wizard evaluates on every keystroke, so the file must not be counted.
            test("in the Function Wizard the file is not read", simple,
                new Args { SkipToRow = -99, Context = new CallContext { LowerBound = 1, InFunctionWizard = true } },
                "#Disabled in Function Wizard!", null);
        }

        // SkipToRow -k must equal N - k + 1, N being the number of rows a read of the whole file
        // returns. The files are either bigger than the streamed read's chunks, or small and read
        // in tiny chunks, so that a chunk ends at every kind of place.
        private static void GeneratedFiles(Action<string, bool, object> check, string file, int numFiles, bool tinyChunks)
        {
            var rnd = new Random(20261229);
            string[] delimiters = { ",", "\t", "::", ":-:", "|\"|", ";\n" };
            int compared = 0, mismatches = 0;
            string firstMismatch = null;
            for (int f = 0; f < numFiles; f++)
            {
                string delimiter = delimiters[f % delimiters.Length];
                string csv = tinyChunks ? Program.GenerateCsv(rnd, delimiter, 20, 400) : Program.GenerateCsv(rnd, delimiter);
                if (rnd.Next(4) == 0) csv += "x" + delimiter + "\"unmatched\r\nq" + delimiter + "z\n";
                File.WriteAllText(file, csv, new UTF8Encoding(false));
                foreach (object delim in new object[] { delimiter, false })
                    foreach (bool skipping in new[] { false, true })
                        foreach (bool ignoreRepeated in new[] { false, true })
                        {
                            Func<string, int, int, Tuple<object, object>> read = (source, skipToRow, numRows) =>
                            {
                                object hr;
                                object data = Read(source, new Args { Delimiter = delim, Comment = skipping ? "#" : "", IgnoreEmptyLines = skipping,
                                    IgnoreRepeated = ignoreRepeated, HeaderRowNum = skipToRow == 1 ? 0 : 1, SkipToRow = skipToRow,
                                    NumRows = numRows, Encoding = "UTF-8" }, out hr);
                                return Tuple.Create(data, hr);
                            };
                            var all = read(file, 1, 0).Item1 as Array;
                            if (all == null) continue;
                            int n = all.GetLength(0);
                            if (n < 2) continue;
                            foreach (int k in new[] { 1, 1 + rnd.Next(n - 1), n - 1 })
                                foreach (int numRows in new[] { 0, 1, 3 })
                                    foreach (string source in new[] { file, csv })
                                    {
                                        var expected = read(source, n - k + 1, numRows);
                                        var observed = WithChunks(tinyChunks ? 1 + rnd.Next(7) : Parser.StreamChunkSize,
                                            tinyChunks ? 1 + rnd.Next(20) : Parser.DiscardChunk, () => read(source, -k, numRows));
                                        compared++;
                                        if (expected.Item1 is Array && Program.SameValue(expected.Item1, observed.Item1) &&
                                            Program.SameValue(expected.Item2, observed.Item2)) continue;
                                        mismatches++;
                                        if (firstMismatch == null)
                                            firstMismatch = "file " + f + " delimiter " + Program.Escape(delim.ToString()) + (source == csv ? " as text" : "") +
                                                " skipping " + skipping + " IgnoreRepeated " + ignoreRepeated + " rows " + n + " SkipToRow " + -k +
                                                " NumRows " + numRows + ": " + (observed.Item1 is Array ? "different cells" : observed.Item1);
                                    }
                        }
            }
            check("Negative SkipToRow: generated files" + (tinyChunks ? " in tiny chunks" : "") + ", " + compared + " reads the same as with a positive SkipToRow",
                compared > 1000 && mismatches == 0, mismatches + " mismatches, the first: " + firstMismatch);
        }

        private static T WithChunks<T>(int streamChunk, int discardChunk, Func<T> f)
        {
            int oldStreamChunk = Parser.StreamChunkSize, oldDiscardChunk = Parser.DiscardChunk;
            Parser.StreamChunkSize = streamChunk;
            Parser.DiscardChunk = discardChunk;
            try
            {
                return f();
            }
            finally
            {
                Parser.StreamChunkSize = oldStreamChunk;
                Parser.DiscardChunk = oldDiscardChunk;
            }
        }

        // Short texts of random characters, mostly malformed: the count of rows must be the
        // number that a read of the whole text finds.
        private static void RandomCharacters(Action<string, bool, object> check, string file)
        {
            var rnd = new Random(337);
            string[] pieces = { "a", "b", ",", ",", "\"", "\"", "\n", "\r", "\r\n", "#", " " };
            string[] delimiters = { ",", ",,", "a\"", "a\n", ",\r", "a\"a" };
            int compared = 0, mismatches = 0;
            string firstMismatch = null;
            for (int f = 0; f < 4000; f++)
            {
                var sb = new StringBuilder();
                for (int n = rnd.Next(1, 40); n > 0; n--) sb.Append(pieces[rnd.Next(pieces.Length)]);
                string csv = sb.ToString();
                File.WriteAllText(file, csv, new UTF8Encoding(false));
                string delimiter = delimiters[rnd.Next(delimiters.Length)];
                string comment = rnd.Next(2) == 0 ? "#" : "";
                bool ignoreEmptyLines = rnd.Next(2) == 0, ignoreRepeated = rnd.Next(2) == 0;
                foreach (bool lines in new[] { false, true })
                {
                    long expected;
                    object unused = null;
                    try
                    {
                        expected = lines ? Parser.ParseTextFile(csv, null, 1, 0, CallContext.Com).GetLength(0)
                            : Parser.ParseCSVContents(csv, null, Vba.DQ, delimiter, comment, ignoreEmptyLines, ignoreRepeated,
                                1, 0, 0, 0, ref unused).NumRowsFound;
                    }
                    catch (CsvException)
                    {
                        expected = 0; // no rows
                    }
                    long fromText = lines ? Parser.CountLines(csv, null) : Parser.CountRows(csv, null, delimiter, comment, ignoreEmptyLines);
                    long fromFile = WithChunks(1 + rnd.Next(5), 1 + rnd.Next(10), () =>
                    {
                        using (var ts = new TextSource(file, "utf-8"))
                            return lines ? Parser.CountLines(null, ts) : Parser.CountRows(null, ts, delimiter, comment, ignoreEmptyLines);
                    });
                    compared++;
                    if (fromText == expected && fromFile == expected) continue;
                    mismatches++;
                    if (firstMismatch == null)
                        firstMismatch = Program.Escape(csv) + " delimiter " + Program.Escape(delimiter) + " comment " + comment + " IgnoreEmptyLines " +
                            ignoreEmptyLines + " IgnoreRepeated " + ignoreRepeated + " lines " + lines + ": expected " + expected +
                            ", from text " + fromText + ", from file " + fromFile;
                }
            }
            check("Row count: " + compared + " texts of random characters", mismatches == 0, mismatches + " mismatches, the first: " + firstMismatch);
        }

        // A stream whose reads return fewer bytes than asked for, as a network share's may.
        private sealed class ShortReadStream : MemoryStream
        {
            internal ShortReadStream(byte[] bytes) : base(bytes) { }

            public override int Read(byte[] buffer, int offset, int count)
            {
                return base.Read(buffer, offset, Math.Min(count, 1000));
            }
        }

        // A short read part-way through a file must not be taken for its end.
        private static void ShortReads(Action<string, bool, object> check)
        {
            var sb = new StringBuilder();
            for (int i = 1; i <= 3000; i++) sb.Append(i).Append(",x\r\n");
            byte[] bytes = Encoding.ASCII.GetBytes(sb.ToString());
            using (var ts = new TextSource(new ShortReadStream(bytes), "utf-8"))
            {
                long count = Parser.CountRows(null, ts, ",", "", false);
                check("Short reads: rows counted", count == 3000, count);
            }
            using (var ts = new TextSource(new ShortReadStream(bytes), "utf-8"))
            {
                object hr = null;
                var r = Parser.ParseCSVContents(null, ts, Vba.DQ, ",", "", false, false, 3000, 0, 1, 0, ref hr);
                string field = r.NumFields == 0 ? "" : r.Buffer.Mid(r.Starts[1], r.Lengths[1]);
                check("Short reads: streamed read of the last row", r.NumRowsFound == 1 && field == "3000", r.NumRowsFound + " rows, " + field);
            }
        }

        // "bigfile <folder>": a file of over 2 GB, written to folder and then deleted. Its last
        // rows, and its first, must be readable. Not in the default run, as it takes a while.
        internal static void BigFile(Action<string, bool, object> check, string folder)
        {
            Directory.CreateDirectory(folder);
            string file = Path.Combine(folder, "CSVReadWriteHarness_big.csv");
            var block = new StringBuilder();
            // 1,000 rows of 1,008 characters, one field of each holding a line feed
            string row = new string('a', 500) + ",\"" + new string('b', 250) + "\n" + new string('c', 250) + "\",1\r\n";
            for (int i = 0; i < 1000; i++) block.Append(row);
            byte[] bytes = Encoding.ASCII.GetBytes(block.ToString());
            byte[] last = Encoding.ASCII.GetBytes("y,8,9\r\nz,10,11\r\n");
            try
            {
                using (var s = new FileStream(file, FileMode.Create, FileAccess.Write, FileShare.None, 1 << 20))
                {
                    while (s.Length <= int.MaxValue) s.Write(bytes, 0, bytes.Length);
                    s.Write(last, 0, last.Length);
                }
                var sw = System.Diagnostics.Stopwatch.StartNew();
                object hr;
                object observed = Read(file, new Args { SkipToRow = -2 }, out hr);
                check("File over 2 GB: last two rows (" + sw.Elapsed.TotalSeconds.ToString("0.0") + " s)",
                    SameCells(observed, new object[,] { { "y", "8", "9" }, { "z", "10", "11" } }), observed);
                observed = Read(file, new Args { SkipToRow = -1, Delimiter = false }, out hr);
                check("File over 2 GB: last line, Delimiter FALSE", SameCells(observed, new object[,] { { "z,10,11" } }), observed);
                observed = Read(file, new Args { SkipToCol = 3, NumRows = 1 }, out hr);
                check("File over 2 GB: first row, with NumRows", SameCells(observed, new object[,] { { "1" } }), observed);
                observed = Read(file, new Args(), out hr);
                check("File over 2 GB: reading it all is still an error", observed is string && ((string)observed).Contains("too large"), observed);
            }
            finally
            {
                File.Delete(file);
            }
        }
    }
}
