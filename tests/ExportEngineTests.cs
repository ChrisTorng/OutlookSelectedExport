using System;
using System.IO;
using System.Linq;
using System.Text;
using System.Collections.Generic;

namespace OutlookSelectedExport
{
    internal static class ExportEngineTests
    {
        private static void Check(bool condition, string description)
        {
            if (!condition) throw new Exception("FAIL: " + description);
            Console.WriteLine("PASS: " + description);
        }

        public static int Main()
        {
            var dir = Path.Combine(Path.GetTempPath(), "ose-tests-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(dir);
            try
            {
                Check(ExportEngine.SafeName("   ") == "(No Subject)", "empty subject");
                Check(ExportEngine.SafeName(" A:B?\t C. ") == "A：B？ C", "fullwidth and whitespace");
                Check(ExportEngine.SafeName("con") == "(con)", "reserved Windows name");
                Check(ExportEngine.SafeName(new string('a', 151)).Length == 150, "subject length");
                Check(ExportEngine.SafeName(new string('a', 149) + char.ConvertFromUtf32(0x1F600)).Length == 149, "surrogate boundary");

                var t = new DateTime(2024, 1, 2, 3, 4, 6);
                var logs = new List<string>();
                Func<string, DateTime, int, MailRecord> mail = (subject, time, i) => new MailRecord {
                    Subject = subject, Body = "  body " + i + "  ", SentOn = time,
                    ReceivedTime = time.AddMinutes(2), Index = i, SaveMsg = path => File.WriteAllText(path, "fake " + i)
                };
                File.WriteAllText(Path.Combine(dir, "test (1).msg"), "existing");
                var mails = new[] { mail("test", t.AddMinutes(1), 1), mail("TEST", t, 2), mail("test", t, 3) };
                var result = new ExportResult();
                ExportEngine.ExportMsg(mails, dir, result, logs.Add);
                Check(result.Success == 3 && result.Failed == 0, "MSG count");
                Check(File.ReadAllText(Path.Combine(dir, "test (1).msg")) == "existing", "do not overwrite MSG");
                Check(File.ReadAllText(Path.Combine(dir, "test (2).msg")) == "fake 2" &&
                      File.ReadAllText(Path.Combine(dir, "test (3).msg")) == "fake 3" &&
                      File.ReadAllText(Path.Combine(dir, "test (4).msg")) == "fake 1", "case-insensitive suffix and chronological order");
                Check(File.GetCreationTime(Path.Combine(dir, "test (2).msg")) == t &&
                      File.GetLastWriteTime(Path.Combine(dir, "test (2).msg")) == t.AddMinutes(2), "MSG timestamps");
                Check(logs[0].StartsWith("1/3 01-02 03:04:06 "), "progress format");
                var output = ExportEngine.TxtPath(dir);
                result = new ExportResult();
                ExportEngine.ExportTxt(mails, output, false, result, logs.Add);
                var bytes = File.ReadAllBytes(output);
                Check(bytes.Take(3).SequenceEqual(new byte[] { 239, 187, 191 }), "UTF-8 BOM");
                var expected = "標題：TEST\r\n發出時間：2024-01-02 03:04:06\r\n\r\nbody 2\r\n---\r\n" +
                               "標題：test\r\n發出時間：2024-01-02 03:04:06\r\n\r\nbody 3\r\n---\r\n" +
                               "標題：test\r\n發出時間：2024-01-02 03:05:06\r\n\r\nbody 1";
                Check(File.ReadAllText(output) == expected && result.Success == 3, "exact merged TXT format");
                bool collision = false;
                try { ExportEngine.ExportTxt(new[] { mails[0] }, output, false, new ExportResult(), logs.Add); }
                catch (IOException) { collision = true; }
                Check(collision && File.ReadAllText(output) == expected, "TXT collision without consent");
                ExportEngine.ExportTxt(new[] { mails[0] }, output, true, new ExportResult(), logs.Add);
                Check(File.ReadAllText(output) == ExportEngine.TxtBlock(mails[0]), "TXT overwrite with consent");
                Check(!Directory.GetFiles(dir, "*.tmp").Any(), "temporary files cleaned");
                Check(ExportEngine.TxtPath(@"C:\") == @"C:\Outlook - OutlookSelected.txt", "drive root path");
                return 0;
            }
            catch (Exception ex) { Console.Error.WriteLine(ex); return 1; }
            finally { Directory.Delete(dir, true); }
        }
    }
}
