using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;

namespace OutlookSelectedExport
{
    internal sealed class MailRecord
    {
        public string Subject, Body;
        public DateTime SentOn, ReceivedTime;
        public int Index;
        public Action<string> SaveMsg;
    }

    internal sealed class ExportResult
    {
        public int Success, Skipped, Failed;
        public string OutputFile;
    }

    internal static class ExportEngine
    {
        internal const int MaxBaseNameLength = 150;

        internal static string SafeName(string subject)
        {
            if (String.IsNullOrWhiteSpace(subject)) subject = "(No Subject)";
            const string invalid = "<>:\"/\\|?*";
            const string fullwidth = "＜＞：＂／＼｜？＊";
            for (var i = 0; i < invalid.Length; i++)
                subject = subject.Replace(invalid[i], fullwidth[i]);
            subject = Regex.Replace(subject, @"[\x00-\x1F]", " ");
            subject = Regex.Replace(subject, @"\s+", " ").Trim().TrimEnd('.');
            subject = Truncate(subject, MaxBaseNameLength).Trim().TrimEnd('.');
            if (String.IsNullOrWhiteSpace(subject)) return "(No Subject)";
            if (Regex.IsMatch(subject, @"^(CON|PRN|AUX|NUL|COM[1-9]|LPT[1-9])(?:\..*)?$", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant))
                subject = "(" + subject + ")";
            return subject;
        }

        private static string Truncate(string text, int max)
        {
            if (text.Length <= max) return text;
            // Avoid splitting a surrogate pair at the file-name boundary.
            if (Char.IsHighSurrogate(text[max - 1])) max--;
            return text.Substring(0, max);
        }

        internal static string AvailableMsgPath(string directory, string name, bool numbered, int number)
        {
            while (true)
            {
                var suffix = numbered ? " (" + number.ToString(CultureInfo.InvariantCulture) + ")" : "";
                var candidate = Truncate(name, Math.Max(1, MaxBaseNameLength - suffix.Length)).TrimEnd(' ', '.');
                var path = Path.Combine(directory, candidate + suffix + ".msg");
                if (!File.Exists(path) && !Directory.Exists(path)) return path;
                if (!numbered) { numbered = true; number = 1; }
                else number++;
            }
        }

        internal static List<MailRecord> Sort(IEnumerable<MailRecord> mails)
        {
            return mails.OrderBy(m => m.SentOn).ThenBy(m => m.Index).ToList();
        }

        internal static string TxtPath(string directory)
        {
            var name = Path.GetFileName(directory.TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar));
            // Drive and UNC roots have no actual leaf folder.
            if (String.IsNullOrWhiteSpace(name) || name.EndsWith(":") ||
                String.Equals(directory.TrimEnd('\\'), Path.GetPathRoot(directory).TrimEnd('\\'), StringComparison.OrdinalIgnoreCase))
                name = "Outlook";
            return Path.Combine(directory, name + " - OutlookSelected.txt");
        }

        private static string Progress(int index, int total, DateTime sent, string subject)
        {
            return index.ToString().PadLeft(total.ToString().Length) + "/" + total + " " +
                sent.ToString("MM-dd HH:mm:ss", CultureInfo.InvariantCulture) + " " + subject;
        }

        internal static void ExportMsg(IEnumerable<MailRecord> mails, string directory, ExportResult result, Action<string> log)
        {
            var sorted = Sort(mails);
            var counts = sorted.GroupBy(m => m.Subject, StringComparer.OrdinalIgnoreCase)
                .ToDictionary(g => g.Key, g => g.Count(), StringComparer.OrdinalIgnoreCase);
            var indexes = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            for (int i = 0; i < sorted.Count; i++)
            {
                var mail = sorted[i];
                int index;
                indexes.TryGetValue(mail.Subject, out index);
                indexes[mail.Subject] = ++index;
                var path = "";
                try
                {
                    path = AvailableMsgPath(directory, mail.Subject, counts[mail.Subject] > 1, index);
                    mail.SaveMsg(path);
                    if (mail.SentOn.Year > 1900) File.SetCreationTime(path, mail.SentOn);
                    if (mail.ReceivedTime.Year > 1900) File.SetLastWriteTime(path, mail.ReceivedTime);
                    result.Success++;
                    log(Progress(i + 1, sorted.Count, mail.SentOn, Path.GetFileNameWithoutExtension(path)));
                }
                catch (Exception ex)
                {
                    result.Failed++;
                    log("匯出失敗：" + (path == "" ? mail.Subject : Path.GetFileName(path)) + "：" + ex.Message);
                }
            }
        }

        internal static string TxtBlock(MailRecord mail)
        {
            return "標題：" + (mail.Subject ?? "") + "\r\n發出時間：" +
                mail.SentOn.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture) +
                "\r\n\r\n" + (mail.Body ?? "").Trim();
        }

        internal static void ExportTxt(IEnumerable<MailRecord> mails, string outputFile, bool overwrite, ExportResult result, Action<string> log)
        {
            var sorted = Sort(mails);
            if (sorted.Count == 0) return;
            // Write in the destination directory before committing the final file.
            var temp = Path.Combine(Path.GetDirectoryName(outputFile), "." + Guid.NewGuid().ToString("N") + ".tmp");
            try
            {
                using (var writer = new StreamWriter(temp, false, new UTF8Encoding(true)))
                {
                    for (int i = 0; i < sorted.Count; i++)
                    {
                        if (i > 0) writer.Write("\r\n---\r\n");
                        writer.Write(TxtBlock(sorted[i]));
                        log(Progress(i + 1, sorted.Count, sorted[i].SentOn, sorted[i].Subject));
                    }
                }
                if (overwrite && File.Exists(outputFile)) File.Replace(temp, outputFile, null);
                else File.Move(temp, outputFile);
                result.Success = sorted.Count;
                result.OutputFile = outputFile;
            }
            finally
            {
                if (File.Exists(temp)) File.Delete(temp);
            }
        }
    }
}
