using System;
using System.Collections.Generic;
using System.IO;
using System.Text;

namespace OutlookQuickMove
{
    // Each replacement commits one complete file. A failed read must not seed a rewrite.
    internal static class StateFile
    {
        public static bool TryRead(string name, out string text)
        {
            text = string.Empty;
            try
            {
                text = File.ReadAllText(QuickMovePaths.DataFile(name), Encoding.UTF8);
                return true;
            }
            catch (FileNotFoundException)
            {
                return true;
            }
            catch (DirectoryNotFoundException)
            {
                return true;
            }
            catch (Exception ex)
            {
                QuickMoveLog.Write("Failed to read " + name + ".", ex);
                return false;
            }
        }

        public static bool TryReadCap(string name, int fallback, int maximum, out int count)
        {
            count = fallback;
            string raw;
            if (!TryRead(name, out raw))
            {
                return false;
            }

            if (string.IsNullOrWhiteSpace(raw))
            {
                return true;
            }

            int value;
            if (!int.TryParse(raw, out value))
            {
                QuickMoveLog.Write("Invalid count in " + name + ".");
                return false;
            }

            count = Math.Max(0, Math.Min(value, maximum));
            return true;
        }

        public static bool TryReadRecords<T>(string name, Func<string, T> parse, out List<T> records)
            where T : class
        {
            records = new List<T>();
            string raw;
            if (!TryRead(name, out raw))
            {
                return false;
            }

            foreach (var line in raw.Split(new[] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries))
            {
                var record = parse(line);
                if (record == null)
                {
                    QuickMoveLog.Write("Invalid record in " + name + ". Keeping the original file.");
                    records.Clear();
                    return false;
                }

                records.Add(record);
            }

            return true;
        }

        public static bool TryWrite(string name, string content)
        {
            string pending = null;
            try
            {
                var path = QuickMovePaths.DataFile(name);
                Directory.CreateDirectory(Path.GetDirectoryName(path));
                pending = path + "." + Guid.NewGuid().ToString("N") + ".tmp";
                File.WriteAllText(pending, content, Encoding.UTF8);
                if (File.Exists(path))
                {
                    File.Replace(pending, path, null);
                }
                else
                {
                    File.Move(pending, path);
                }

                pending = null;
                return true;
            }
            catch (Exception ex)
            {
                QuickMoveLog.Write("Failed to save " + name + ".", ex);
                return false;
            }
            finally
            {
                if (pending != null)
                {
                    try
                    {
                        File.Delete(pending);
                    }
                    catch (Exception ex)
                    {
                        QuickMoveLog.Write("Failed to clean up temporary file for " + name + ".", ex);
                    }
                }
            }
        }
    }
}
