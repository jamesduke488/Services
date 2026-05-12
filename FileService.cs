using System;
using System.Collections.Generic;
using System.Data;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace Services
{
    public class FileService
    {
        public static DataTable ConvertCsvToDataTable(string filePath, int maxHeaders)
        {
            DataTable table = new DataTable();
            using (StreamReader sr = new StreamReader(filePath))
            {

                string headers = sr.ReadLine();
                for (int idx = 0; idx < maxHeaders; idx++)
                {
                    table.Columns.Add($"Column_{idx + 1}");

                }

                int lastRow = 0;
                while (!sr.EndOfStream)
                {

                    var line = sr.ReadLine();
                    if (string.IsNullOrWhiteSpace(line))
                    {
                        break;
                    }

                    lastRow++;

                    string[] rows = line.Split(',').Take(maxHeaders).ToArray();
                    DataRow dr = table.NewRow();
                    for (int i = 0; i < table.Columns.Count; i++)
                    {
                        dr[i] = rows[i];
                    }
                    table.Rows.Add(dr);
                }

                Debug.WriteLine($"Total rows: {table.Rows.Count}");

            }

            return table;
        }

        public static string GetLatestMatchingFile(
        string folderPath,
        string endsWith,
        string extension)
        {
            if (!Directory.Exists(folderPath))
                throw new DirectoryNotFoundException($"Folder not found: {folderPath}");

            // Normalize extension (ensure it starts with ".")
            if (!extension.StartsWith("."))
                extension = "." + extension;

            var matchingFiles = Directory
                .EnumerateFiles(folderPath)
                .Where(file =>
                    Path.GetExtension(file)
                        .Equals(extension, StringComparison.OrdinalIgnoreCase) &&
                    Path.GetFileNameWithoutExtension(file)
                        .EndsWith(endsWith, StringComparison.OrdinalIgnoreCase)
                );

            // Return most recently created (or modified if you prefer)
            var latestFile = matchingFiles
                .OrderByDescending(File.GetCreationTime) // or GetLastWriteTime
                .FirstOrDefault();

            return latestFile; // null if none found
        }

        public static string GetLatestMatchingFileContaining(
            string folderPath,
            string contains,
            string extension)
        {
            if (!Directory.Exists(folderPath))
                throw new DirectoryNotFoundException($"Folder not found: {folderPath}");

            if (!extension.StartsWith("."))
                extension = "." + extension;

            var matchingFiles = Directory
                .EnumerateFiles(folderPath)
                .Where(file =>
                    Path.GetExtension(file)
                        .Equals(extension, StringComparison.OrdinalIgnoreCase) &&
                    Path.GetFileNameWithoutExtension(file)
                        .IndexOf(contains, StringComparison.OrdinalIgnoreCase) >= 0
                );

            var latestFile = matchingFiles
                .OrderByDescending(File.GetCreationTime)
                .FirstOrDefault();

            return latestFile;
        }
    }
}
