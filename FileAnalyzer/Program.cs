using System;
using System.IO;
using System.Linq;
using System.Text;
using System.Collections.Generic;
using System.Windows.Forms;
using DocumentFormat.OpenXml.Packaging;
using iTextSharp.text.pdf;               
using iTextSharp.text.pdf.parser;
using System.Text.RegularExpressions;
using DocumentFormat.OpenXml.Drawing;

class Program
{
    [STAThread]
    static void Main(string[] args)
    {
        Console.OutputEncoding = Encoding.UTF8;
        Logger("Application started.");

        try
        {
            string path = SelectFile();
            if (string.IsNullOrEmpty(path))
            {
                Console.WriteLine("Dosya yı seçmediniz. Çıkılıyor.");
                Logger("User cancelled file selection.");
                return;
            }

            Console.WriteLine("Seçilen dosya: " + path);
            Logger("Selected file: " + path);

            string ext = System.IO.Path.GetExtension(path).ToLowerInvariant();
            string content;

            try
            {
                content = ReadContentByExtension(path, ext);
            }
            catch (Exception ex)
            {
                Console.WriteLine("Dosya okunurken hata: " + ex.Message);
                Logger("Read error: " + ex.ToString());
                return;
            }

            if (string.IsNullOrWhiteSpace(content))
            {
                Console.WriteLine("Dosya içeriği boş ya da okunamadı (şifreli PDF olabilir).");
                Logger("Content empty after reading.");
                return;
            }



            //COMMİT DENEME

            // ANALYSIS
            Console.WriteLine("\n=== Analiz Başlıyor ===\n");
            Logger("Analysis started.");

            var punctuationCounts = CountPunctuation(content);

            var words = GetWords(content);

            var stopWords = new HashSet<string>(new[] {
                "ve","ile","mi","mı","mu","mü","ama","fakat","ya","veya","de","da","ki","bir","bu","o","acaba","fakat"
            }, StringComparer.OrdinalIgnoreCase);

            var filteredWords = words
                .Where(w => !stopWords.Contains(w))
                .Where(w => !Regex.IsMatch(w, @"^\d+$"))
                .ToList();

            var freq = filteredWords
                .GroupBy(w => w)
                .ToDictionary(g => g.Key, g => g.Count());

            var orderedFreq = freq.OrderByDescending(kv => kv.Value)
                                  .ThenBy(kv => kv.Key, StringComparer.OrdinalIgnoreCase)
                                  .ToList();

            int charCount = content.Length;
            int totalWords = filteredWords.Count;
            int uniqueWords = orderedFreq.Count;
            int lineCount = content.Split(new[] { '\n' }).Length;
            int sentenceCount = CountSentences(content);
            string mostCommon = orderedFreq.Any() ? $"{orderedFreq.First().Key} ({orderedFreq.First().Value})" : "Yok";
            string longest = filteredWords.Any() ? filteredWords.OrderByDescending(w => w.Length).First() : "Yok";
            string shortest = filteredWords.Any() ? filteredWords.OrderBy(w => w.Length).First() : "Yok";

            Console.WriteLine($"Toplam karakter: {charCount}");
            Console.WriteLine($"Toplam satır: {lineCount}");
            Console.WriteLine($"Yaklaşık cümle sayısı: {sentenceCount}");
            Console.WriteLine($"Toplam kelime (stopwords çıkarıldı): {totalWords}");
            Console.WriteLine($"Benzersiz kelime sayısı: {uniqueWords}");
            Console.WriteLine($"En çok geçen kelime: {mostCommon}");
            Console.WriteLine($"En uzun kelime: {longest}");
            Console.WriteLine($"En kısa kelime: {shortest}");

            Console.WriteLine("\n--- Noktalama İşaretleri ---");
            foreach (var p in punctuationCounts.OrderByDescending(k => k.Value))
                Console.WriteLine($"{p.Key} : {p.Value}");

            Console.WriteLine("\n--- En Çok Geçen 20 Kelime ---");
            Console.WriteLine();
            foreach (var kv in orderedFreq.Take(20))
                Console.WriteLine($"{kv.Key} : {kv.Value}");

            Console.Write("\nPDF raporu oluşturulsun mu? (e/h): ");
            var answer = Console.ReadLine();
            if (!string.IsNullOrEmpty(answer) && answer.Trim().ToLower().StartsWith("e"))
            {
                try
                {
                    string pdfPath = ReportGenerator.CreatePdfReport(path, content, orderedFreq, punctuationCounts);
                    Console.WriteLine($"PDF raporu oluşturuldu: {pdfPath}");
                    Logger("PDF report created: " + pdfPath);
                }
                catch (Exception ex)
                {
                    Console.WriteLine("PDF oluşturulurken hata: " + ex.Message);
                    Logger("PDF error: " + ex.ToString());
                }
            }

            Logger("Analysis finished successfully.");
        }
        catch (Exception exMain)
        {
            Console.WriteLine("Beklenmeyen hata: " + exMain.Message);
            Logger("Fatal error: " + exMain.ToString());
        }

        Console.WriteLine("\nBitiş: bir tuşa basın...");
        Console.ReadKey();
    }

    static string SelectFile()
    {
        using (OpenFileDialog dialog = new OpenFileDialog())
        {
            dialog.Title = "Bir dosya seçin";
            dialog.Filter = "Tüm Dosyalar|*.*|Metin (*.txt)|*.txt|Word (*.docx)|*.docx|PDF (*.pdf)|*.pdf";
            dialog.FilterIndex = 1;
            dialog.Multiselect = false;

            var res = dialog.ShowDialog();
            if (res == DialogResult.OK)
                return dialog.FileName;
            return null;
        }
    }

    static string ReadContentByExtension(string path, string ext)
    {
        if (ext == ".txt")
            return File.ReadAllText(path, Encoding.UTF8);

        if (ext == ".docx")
            return ReadDocx(path);

        if (ext == ".pdf")
            return ReadPdf(path);

        throw new NotSupportedException("This file type is not supported.");
    }

    static string ReadDocx(string path)
    {
        try
        {
            using (var doc = WordprocessingDocument.Open(path, false))
            {
                var body = doc.MainDocumentPart?.Document?.Body;
                return body?.InnerText ?? string.Empty;
            }
        }
        catch (Exception ex)
        {
            throw new Exception("DOCX okunurken hata: " + ex.Message, ex);
        }
    }

    static string ReadPdf(string path)
    {
        var sb = new StringBuilder();

        try
        {
            using (var reader = new PdfReader(path))
            {
                for (int i = 1; i <= reader.NumberOfPages; i++)
                {
                    var strategy = new SimpleTextExtractionStrategy();
                    string page = PdfTextExtractor.GetTextFromPage(reader, i, strategy);
                    sb.AppendLine(page);
                }
            }
        }
        catch (Exception ex)
        {
    
            throw new Exception("Lütfen Doğru Dosya dizini seçiniz... (şifreli veya bozuk olabilir): " + ex.Message, ex);
        }

        return sb.ToString();
    }

    static Dictionary<char, int> CountPunctuation(string text)
    {
        var puncts = new[] { '.', ',', ';', ':', '?', '!', '-', '(', ')', '[', ']', '"', '\'', '—', '…' };
        var dict = new Dictionary<char, int>();
        foreach (char p in puncts)
        {
            int c = text.Count(ch => ch == p);
            if (c > 0) dict[p] = c;
        }
        return dict;
    }

    static int CountSentences(string text)
    {
        return text.Split(new[] { '.', '!', '?' }, StringSplitOptions.RemoveEmptyEntries).Length;
    }

    static List<string> GetWords(string text)
    {
        char[] separators = new char[] {
            ' ', '\n', '\r', '\t', '.', ',', '!', '?', ';', ':', '-', '(', ')', '[', ']', '"', '\'', '/', '\\', '„', '“', '»', '«'
        };

        var raw = text.ToLowerInvariant()
                      .Split(separators, StringSplitOptions.RemoveEmptyEntries)
                      .Select(w => w.Trim())
                      .Where(w => w.Length > 0)
                      .ToList();

        for (int i = 0; i < raw.Count; i++)
            raw[i] = Regex.Replace(raw[i], @"^[^\p{L}\p{Nd}]+|[^\p{L}\p{Nd}]+$", "");

        return raw.Where(w => !string.IsNullOrWhiteSpace(w)).ToList();
    }

    static void Logger(string message)
    {
        try
        {
            File.AppendAllText("fileanalyzer_log.txt", $"[{DateTime.Now}] {message}{Environment.NewLine}");
        }
        catch
        {
        }
    }

    static class ReportGenerator
    {
        public static string CreatePdfReport(string sourcePath, string content, List<KeyValuePair<string, int>> orderedFreq, Dictionary<char, int> puncts)
        {
            if (string.IsNullOrWhiteSpace(sourcePath))
                throw new ArgumentException("sourcePath is null or empty.");

            string fullSourcePath;
            try
            {
                fullSourcePath = System.IO.Path.GetFullPath(sourcePath);
            }
            catch (Exception)
            {
                fullSourcePath = sourcePath;
            }

            string baseDir = System.IO.Path.GetDirectoryName(fullSourcePath);
            if (string.IsNullOrWhiteSpace(baseDir))
            {
                baseDir = Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory);
                if (string.IsNullOrWhiteSpace(baseDir))
                    baseDir = Environment.CurrentDirectory;
            }

            string outDir = System.IO.Path.Combine(baseDir, "KelimeAnaliz_Raporlari");
            try
            {
                Directory.CreateDirectory(outDir);
            }
            catch (Exception)
            {
                outDir = System.IO.Path.GetTempPath();
            }

            string nameOnly = System.IO.Path.GetFileNameWithoutExtension(fullSourcePath);
            foreach (char c in System.IO.Path.GetInvalidFileNameChars())
                nameOnly = nameOnly.Replace(c, '_');

            string outFileName = $"{nameOnly}_analiz_{DateTime.Now:yyyyMMdd_HHmmss}.pdf";
            string outPath = System.IO.Path.Combine(outDir, outFileName);

           
            try
            {
                using (var fs = new FileStream(outPath, FileMode.Create, FileAccess.Write, FileShare.None))
                {
                    var doc = new iTextSharp.text.Document(iTextSharp.text.PageSize.A4, 36, 36, 36, 36);
                    var writer = iTextSharp.text.pdf.PdfWriter.GetInstance(doc, fs);
                    doc.Open();

                    var titleFont = iTextSharp.text.FontFactory.GetFont("Times-Roman", 18);
                    var bold = iTextSharp.text.FontFactory.GetFont("Times-Roman", 12, iTextSharp.text.Font.BOLD);
                    var normal = iTextSharp.text.FontFactory.GetFont("Times-Roman", 11);

                    doc.Add(new iTextSharp.text.Paragraph("Kelime Analizi Raporu", titleFont));
                    doc.Add(new iTextSharp.text.Paragraph($"Kaynak: {System.IO.Path.GetFileName(fullSourcePath)}", normal));
                    doc.Add(iTextSharp.text.Chunk.NEWLINE);

                    doc.Add(new iTextSharp.text.Paragraph("En Çok Geçen Kelimeler:", bold));
                    int shown = 0;
                    foreach (var kv in orderedFreq)
                    {
                        doc.Add(new iTextSharp.text.Paragraph($"{kv.Key} : {kv.Value}", normal));
                        shown++;
                        if (shown >= 100) break;
                    }

                    doc.Add(iTextSharp.text.Chunk.NEWLINE);
                    doc.Add(new iTextSharp.text.Paragraph("Noktalama Sayıları:", bold));
                    foreach (var p in puncts)
                        doc.Add(new iTextSharp.text.Paragraph($"{p.Key} : {p.Value}", normal));

                    doc.Close();
                    writer.Close();
                }
            }
            catch (Exception exWrite)
            {
                string fallback = System.IO.Path.Combine(System.IO.Path.GetTempPath(), outFileName);
                try
                {
                    using (var fs = new FileStream(fallback, FileMode.Create, FileAccess.Write, FileShare.None))
                    {
                        var doc = new iTextSharp.text.Document(iTextSharp.text.PageSize.A4, 36, 36, 36, 36);
                        var writer = iTextSharp.text.pdf.PdfWriter.GetInstance(doc, fs);
                        doc.Open();

                        var titleFont = iTextSharp.text.FontFactory.GetFont("Times-Roman", 18);
                        var bold = iTextSharp.text.FontFactory.GetFont("Times-Roman", 12, iTextSharp.text.Font.BOLD);
                        var normal = iTextSharp.text.FontFactory.GetFont("Times-Roman", 11);

                        doc.Add(new iTextSharp.text.Paragraph("Kelime Analizi Raporu (Fallback)", titleFont));
                        doc.Add(new iTextSharp.text.Paragraph($"Kaynak: {System.IO.Path.GetFileName(fullSourcePath)}", normal));
                        doc.Add(iTextSharp.text.Chunk.NEWLINE);

                        doc.Add(new iTextSharp.text.Paragraph("En Çok Geçen Kelimeler:", bold));
                        int shown = 0;
                        foreach (var kv in orderedFreq)
                        {
                            doc.Add(new iTextSharp.text.Paragraph($"{kv.Key} : {kv.Value}", normal));
                            shown++;
                            if (shown >= 100) break;
                        }

                        doc.Add(iTextSharp.text.Chunk.NEWLINE);
                        doc.Add(new iTextSharp.text.Paragraph("Noktalama Sayıları:", bold));
                        foreach (var p in puncts)
                            doc.Add(new iTextSharp.text.Paragraph($"{p.Key} : {p.Value}", normal));

                        doc.Close();
                        writer.Close();
                    }

                    outPath = fallback;
                }
                catch (Exception ex2)
                {
                    throw new Exception("PDF yazılamadı. Orijinal hata: " + exWrite.Message + " | Fallback hata: " + ex2.Message, ex2);
                }
            }

            return outPath;
        }
    }
}