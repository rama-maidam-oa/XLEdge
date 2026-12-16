using System;
using System.Collections.Generic;
using System.Linq;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace XLEdge.Tests
{
    /// <summary>
    /// The ported helpers behave exactly as XLEdge 11.1.2's: the same inputs (GoldenCases) give the outputs 11.1.2's own build
    /// gave (GoldenValues), evaluated inside a loader-like AppDomain over the core.
    /// </summary>
    [TestClass]
    public class CoreHelperGoldenTests
    {
        [TestMethod]
        public void PortedHelpers_GiveXLEdge11_1_2sResults()
        {
            var (domain, probe) = CoreProbe.Create("CoreGolden");
            string[] actual;
            try { actual = probe.RunGoldenCases(); }
            finally { AppDomain.Unload(domain); }

            string[] expected = GoldenValues.Lines;
            Assert.AreEqual(expected.Length, actual.Length, "the case list and the golden table are out of step: regenerate GoldenValues");
            var differences = new List<string>();
            for (int i = 0; i < expected.Length; i++)
                if (expected[i] != actual[i]) differences.Add($"11.1.2: {expected[i]}{Environment.NewLine}   core: {actual[i]}");
            Assert.AreEqual(0, differences.Count, string.Join(Environment.NewLine, differences.Take(15)));
        }

        [TestMethod]
        public void ParseCsv_KeepsARecordWhole_WhenAValueHoldsACarriageReturn()
        {
            var (domain, probe) = CoreProbe.Create("CoreCsv");
            try
            {
                // OISR-23151: process/excel-data leaves "CRLF\r" unquoted; report/runner quotes it. Both give one record.
                CollectionAssert.AreEqual(new[] { "A|B", "10|CRLF\n|2,100.00", "20|x|1" },
                    probe.CsvRecords("A,B\r\n10,CRLF\r,\"2,100.00\"\r\n20,x,1\r\n"));
                CollectionAssert.AreEqual(new[] { "A|B", "10|CRLF\n|2100" }, probe.CsvRecords("\"A\",\"B\"\n\"10\",\"CRLF\r\",\"2100\"\n"));
                // OISR-22143: a quoted line break still keeps the record whole.
                CollectionAssert.AreEqual(new[] { "1|a\nb|2" }, probe.CsvRecords("1,\"a\r\nb\",2"));
            }
            finally { AppDomain.Unload(domain); }
        }

        [TestMethod]
        public void GoldenTable_CoversEveryCultureAndTheBranchesThatMatter()
        {
            string[] lines = GoldenValues.Lines;
            foreach (string culture in new[] { "en-US ", "de-DE ", "th-TH " })
                Assert.IsTrue(lines.Count(l => l.StartsWith(culture, StringComparison.Ordinal)) > 50, culture);
            // Empty attachment anchors (OISR-22767) and HTML error pages are among the cases.
            Assert.IsTrue(lines.Any(l => l.StartsWith("AttachmentLinkHelper.IsEmptyAttachmentAnchor(\"<a href=''></a>\") = b:True", StringComparison.Ordinal)),
                "OISR-22767 empty anchor case");
            Assert.IsTrue(lines.Any(l => l.StartsWith("ApiErrorMessageExtractor.IsHtmlResponse(\"<!DOCTYPE html>", StringComparison.Ordinal) && l.EndsWith("b:True")));
            // The request writer (NumericJsonConverter.WriteDictionary: ORACLE_* always strings, numeric-looking strings).
            Assert.IsTrue(lines.Any(l => l.StartsWith("en-US JSONW.RequestBody() = s:{\"ORACLE_RESP_ID\":\"50559\"", StringComparison.Ordinal)), "request body case");
            // Real EBS/Fusion attachment cells and download URLs.
            Assert.IsTrue(lines.Any(l => l.Contains("linkValue=s:ATTACHMENT|businessObjectId=34|documentId=12|get-fusion-file")), "attachment link parse");
            Assert.IsTrue(lines.Any(l => l.EndsWith("= s:https://host/web/secure/get-fusion-file?businessObjectId=34&documentId=12")), "download URL");
            // OISR-22766: the formula's {businessObjectId} placeholder becomes the report's id, not the word "businessObjectId".
            Assert.IsTrue(lines.Any(l => l.StartsWith("AttachmentLinkHelper.TryParseAttachmentLink(\"<a target='_blank'", StringComparison.Ordinal) &&
                                         l.Contains(",52026289,null,null) = b:True") &&
                                         l.EndsWith("linkValue=s:ATTACHMENT|businessObjectId=52026289|documentId=6693168|fusion-attachments")), "OISR-22766 placeholder");
            // OISR-22697: a date before 1900 is text in the column's format; 01-Jan-1900 is Excel's serial 1, not 2.
            Assert.IsTrue(lines.Contains("en-US XLEdgeValueFormatter.ToExcelCellValue(\"22-Dec-1781 00:00:00\",\"DATE\",\"dd-MMM-YYYY\") = s:'22-Dec-1781"), "OISR-22697 pre-1900");
            Assert.IsTrue(lines.Contains("en-US XLEdgeValueFormatter.ToExcelCellValue(\"01-Jan-1900 00:00:00\",\"DATE\",\"dd-MMM-YYYY\") = d:1"), "OISR-22697 1900 leap-year bug");
            // The numeric drilldown branches (int, decimal, BigInteger).
            foreach (string kind in new[] { "= i:42", "= m:12.50", "= bi:123456789012345678901234" })
                Assert.IsTrue(lines.Any(l => l.StartsWith("en-US XLEdgeValueFormatter.FormatDrilldownValue(", StringComparison.Ordinal) && l.EndsWith(kind)), kind);
            // Stage 2d: a BigInteger through both request writers - quoted by ReportParameterRequestSerializer, raw by NumericJsonConverter.
            string scalars = lines.Single(l => l.StartsWith("en-US REQ.Serialize(\"scalars\") = ", StringComparison.Ordinal));
            StringAssert.Contains(scalars, "serializer:{\"reportId\":\"42\"");
            StringAssert.Contains(scalars, "{\"name\":\"big\",\"value\":\"123456789012345678901234\"");
            StringAssert.Contains(scalars, "| stj:{\"reportId\":42");
            StringAssert.Contains(scalars, "{\"name\":\"big\",\"value\":123456789012345678901234,");
            // Stored drilldown parameters: every lookup branch (values, values1, value, value1, array value, no match).
            foreach (string result in new[] { "Values=[i:1,", "Values=[s:x]", "Value=s:2026-10-28T00:00:00", "Value=s:0234-01-01T00:00:00", "Values=[s:a,s:b]",
                                              "Name=s:Missing,Operator=null,Value=null,Values=null" })
                Assert.IsTrue(lines.Any(l => l.StartsWith("en-US DrilldownRequestBuilder.ResolveStoredParamValue(", StringComparison.Ordinal) && l.Contains(result)), result);
        }
    }
}
