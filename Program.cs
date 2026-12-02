using DocumentFormat.OpenXml.ExtendedProperties;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Vml;
using iText.Kernel.Pdf;
using iText.Kernel.Pdf;
using iText.Kernel.Pdf.Canvas.Parser;
using PdfConvert;
using Spire.Pdf;
using Spire.Pdf.General;
using System;
using System.Drawing;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Linq.Expressions;
using System.Text;
using System.Text;
using System.Text.RegularExpressions;
using Path = System.IO.Path;
using PdfDocument = Spire.Pdf.PdfDocument;

// See https://aka.ms/new-console-template for more information

if (args.Length == 0)
{
  Console.WriteLine("Usage: InvoiceParser <pdf_file_path>");
  Console.ReadKey();
  return;
}

string pdfPath = args[0];
if (string.IsNullOrWhiteSpace(pdfPath) || !File.Exists(pdfPath))
{
  Console.WriteLine($"Invalid PDF file and path: {pdfPath}.");
  Console.WriteLine("Press any key to terrminate");
  Console.ReadKey();
  return;
}

try
{
  StringBuilder sb1 = new StringBuilder();

  using (iText.Kernel.Pdf.PdfReader reader = new iText.Kernel.Pdf.PdfReader(pdfPath))
  using (iText.Kernel.Pdf.PdfDocument pdfDoc = new iText.Kernel.Pdf.PdfDocument(reader))
  {
    for (int i = 1; i <= pdfDoc.GetNumberOfPages(); i++)
    {
      string pageText = PdfTextExtractor.GetTextFromPage(pdfDoc.GetPage(i));
      sb1.AppendLine(pageText);
    }
  }

  string text1 = sb1.ToString();
  //Console.WriteLine(text1);

  PdfDocument pdf = new PdfDocument();
  pdf.LoadFromFile(pdfPath);

  // Read all text from PDF
  StringBuilder sb = new StringBuilder();
  foreach (PdfPageBase page in pdf.Pages)
  {
    sb.Append(page.ExtractText());
  }

  string text = sb.ToString();

  List<Article> articles = new List<Article>();

  if (text.Contains("МАКИТА БЪЛГАРИЯ"))
  {
    ReadMakita(ref articles, text);
  }
  else if (text.Contains("Роберт Бош"))
  {
    ReadBosh(ref articles, text);
  }
  else if (text.Contains("Стенли Блек енд"))
  {
    ReadStenly(ref articles, text);
  }
  else if (text.Contains("АГРОЛАНД-БЪЛГАРИЯ") || text1.Contains("Loncin"))
  {
    ReadAgroland(ref articles, text);
  }
  else if (text.Contains("IWELD Kereskedelmi"))
  {
    ReadIweld(ref articles, text);
  }
  else if (text.Contains("Techtronic Industries"))
  {
    ReadTechtronic(ref articles, text);
  }
  else if (text1.Contains("GEKO Spółka z ograniczoną odpowiedzialnością"))
  {
    ReadGeko(ref articles, text1);
  }
  else if (text1.Contains("SOLA-Messwerkzeuge GmbH"))
  {
    ReadSola(ref articles, text1);
  }


  foreach (var a in articles)
  {
    Console.WriteLine($"Line: {a.Line} Code: {a.Code} Name: {a.Name} Qty: {a.Quantity} Unit: {a.Unit} Price: {a.Price} Total: {a.Total}");
  }

  string rexPath = Path.Combine("C:\\Temp\\", Path.GetFileNameWithoutExtension(pdfPath) + ".rex");

  Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
  Encoding win1251 = Encoding.GetEncoding(1251);
  using (StreamWriter writer = new StreamWriter(rexPath, false, win1251))
  {
    // Header (optional)
    writer.WriteLine("Line\tCode\tName\tUnit\tQuantity\tPrice\tTotal");

    foreach (var a in articles)
    {
      writer.WriteLine($"{a.Line}\t{a.Code}\t{a.Name}\t{a.Unit}\t{a.Quantity}\t{a.Price}\t{a.Total}");
    }
  }

  pdf.Close();
  Console.WriteLine($"Conversion successful! Output: {rexPath}");
}
catch (Exception ex)
{
  Console.WriteLine($"Error: {ex.Message}");
}

void ReadTechtronic(ref List<Article> articles, string text)
{
  string pattern = @"^\s*(\d+)\s+(\d+)\s+(.*?)(\d+)\s*(\D+?)\s+([\d,]+)\s*/\s*[\d,]+.*?Цена\s+([\d\.,]+)";

  var matches = Regex.Matches(text, pattern, RegexOptions.Multiline | RegexOptions.IgnoreCase);

  foreach (Match match in matches)
  {
    var article = new Article
    {
      Line = match.Groups[1].Value,
      Code = match.Groups[2].Value,
      Name = match.Groups[3].Value.Trim(),
      Quantity = match.Groups[4].Value.Replace(",", "."),
      Unit = match.Groups[5].Value.Trim(),
      Price = match.Groups[6].Value.Replace(",", "."),
      Total = match.Groups[7].Value.Replace(",", ".")
    };

    articles.Add(article);
  }
}

void ReadIweld(ref List<Article> articles, string text)
{
  var articleRegex = new Regex(@"^\s*(\d+)\.\s+([A-Z0-9]+)\s+\d+\s+([\d,]+)\s+\w+\(s\)\s+([\d,]+)\s+([\d,]+)%\s+([\d\s,]+)\s+EUR", RegexOptions.Multiline);

  var lines = text.Split('\n');

  for (int i = 0; i < lines.Length; i++)
  {
    var match = articleRegex.Match(lines[i]);

    if (!match.Success)
    {
      continue;
    }

    string description = "";

    if (i + 1 < lines.Length)
    {
      description = lines[i + 1].Trim();
      int lastSpaceIndex = description.LastIndexOf(' ');
      if (lastSpaceIndex != -1)
      {
        // Remove everything after the last space (inclusive or exclusive depending on your need)
        description = description.Substring(0, lastSpaceIndex).Trim();
      }
    }

    var article = new Article
    {
      Line = match.Groups[1].Value,
      Code = match.Groups[2].Value,
      Quantity = match.Groups[3].Value.Replace(",", "."),
      Price = match.Groups[4].Value.Replace(",", "."),
      Total = match.Groups[6].Value.Replace(" ", "").Replace(",", "."),
      Name = description
    };
    articles.Add(article);
  }
}

void ReadAgroland(ref List<Article> articles, string text)
{
  var lines = text.Split(new[] { "\r\n", "\n" }, StringSplitOptions.RemoveEmptyEntries);
  var articlePattern = new Regex(
    @"^\s*(\d+)\s+([A-Z0-9]+)\s+(.+?)\s{2,}(\d+)\s+([\d., ]+)\s+([\d., ]+)\s+(\d+)\s+([\d., ]+)\s+(\d+)\s+([\d., ]+)\s+([\d., ]+)\s*$",
    RegexOptions.Multiline);
  var continuationPattern = new Regex(@"^\s*(\d+)\s{5,}(.+?)\s*$");

  Console.WriteLine("Articles found:");

  Article? current = null;

  foreach (var rawLine in lines)
  {
    var line = rawLine.TrimEnd();
    var match = articlePattern.Match(line);

    if (match.Success)
    {
      current = new Article
      {
        Line = match.Groups[1].Value,
        Code = match.Groups[2].Value,
        Name = match.Groups[3].Value.Trim(),
        Quantity = match.Groups[4].Value,
        Total = match.Groups[11].Value
      };

      current.Price = CalculateUnitPrice(current.Total, current.Quantity);
      articles.Add(current);
      continue;
    }

    if (current == null)
    {
      continue;
    }

    var continuation = continuationPattern.Match(line);
    if (!continuation.Success)
    {
      continue;
    }

    string continuationText = continuation.Groups[2].Value.Trim();
    if (string.IsNullOrWhiteSpace(continuationText))
    {
      continue;
    }

    current.Name = $"{current.Name} {continuationText}".Trim();
  }
}

void ReadGeko(ref List<Article> articles, string text)
{
  var lines = text.Split(new[] { "\r\n", "\n" }, StringSplitOptions.RemoveEmptyEntries);
  var articlePattern = new Regex(
    @"^\s*(\d+)\s+([A-Z0-9\-]+)\s+\d+\s+(\d[\d ]*)\s+(\p{L}+)\.\s+([\d,]+)\s+([\d, ]+)\s+\d+%\s*$",
    RegexOptions.Multiline);

  Console.WriteLine("Articles found:");

  for (int i = 0; i < lines.Length; i++)
  {
    var match = articlePattern.Match(lines[i].Trim());
    if (!match.Success)
    {
      continue;
    }

    string description = i + 1 < lines.Length ? lines[i + 1].Trim() : string.Empty;

    var article = new Article
    {
      Line = match.Groups[1].Value,
      Code = match.Groups[2].Value,
      Quantity = NormalizeNumber(match.Groups[3].Value),
      Unit = match.Groups[4].Value,
      Price = match.Groups[5].Value,
      Total = NormalizeNumber(match.Groups[6].Value),
      Name = description
    };

    articles.Add(article);
  }
}

void ReadSola(ref List<Article> articles, string text)
{
  var lines = text.Split(new[] { "\r\n", "\n" }, StringSplitOptions.RemoveEmptyEntries);
  var articlePattern = new Regex(
    @"^\s*(\d{8})\s+(.+?)\s+([\d,]+)\s*/([A-Za-z.]+)\s+([\d, ]+)\s*$",
    RegexOptions.Multiline);

  Console.WriteLine("Articles found:");

  Article? current = null;

  foreach (var rawLine in lines)
  {
    var line = rawLine.Trim();
    var match = articlePattern.Match(line);

    if (match.Success)
    {
      string descriptionAndQuantity = match.Groups[2].Value.Trim();
      string price = match.Groups[3].Value;
      string total = NormalizeNumber(match.Groups[5].Value);
      var parsed = ParseSolaDescriptionAndQuantity(descriptionAndQuantity, price, total);

      current = new Article
      {
        Line = (articles.Count + 1).ToString(),
        Code = match.Groups[1].Value,
        Name = parsed.Name,
        Quantity = parsed.Quantity,
        Price = price,
        Unit = match.Groups[4].Value.Trim('.'),
        Total = total
      };

      articles.Add(current);
      continue;
    }

    if (current == null)
    {
      continue;
    }

    if (!IsSolaContinuationLine(line))
    {
      continue;
    }

    current.Name = $"{current.Name} {line}".Trim();
  }
}

string CalculateUnitPrice(string total, string quantity)
{
  decimal totalValue = decimal.Parse(NormalizeNumber(total), CultureInfo.InvariantCulture);
  decimal quantityValue = decimal.Parse(NormalizeNumber(quantity), CultureInfo.InvariantCulture);

  if (quantityValue == 0)
  {
    return totalValue.ToString("0.###", CultureInfo.InvariantCulture);
  }

  return Math.Round(totalValue / quantityValue, 3).ToString("0.###", CultureInfo.InvariantCulture);
}

string NormalizeNumber(string value)
{
  return value.Replace(" ", "").Replace(',', '.');
}

(string Name, string Quantity) ParseSolaDescriptionAndQuantity(string descriptionAndQuantity, string price, string total)
{
  var tokens = descriptionAndQuantity.Split(' ', StringSplitOptions.RemoveEmptyEntries);
  decimal expectedQuantity = decimal.Parse(total, CultureInfo.InvariantCulture) / decimal.Parse(NormalizeNumber(price), CultureInfo.InvariantCulture);

  if (tokens.Length >= 2)
  {
    string joinedCandidate = $"{tokens[^2]} {tokens[^1]}";
    if (MatchesExpectedQuantity(joinedCandidate, expectedQuantity))
    {
      return (string.Join(' ', tokens.Take(tokens.Length - 2)), NormalizeNumber(joinedCandidate));
    }
  }

  if (tokens.Length >= 1 && MatchesExpectedQuantity(tokens[^1], expectedQuantity))
  {
    return (string.Join(' ', tokens.Take(tokens.Length - 1)), NormalizeNumber(tokens[^1]));
  }

  return (descriptionAndQuantity, "1");
}

bool MatchesExpectedQuantity(string candidate, decimal expectedQuantity)
{
  if (!decimal.TryParse(
    NormalizeNumber(candidate),
    NumberStyles.Number,
    CultureInfo.InvariantCulture,
    out decimal value))
  {
    return false;
  }

  return Math.Abs(value - expectedQuantity) < 0.01m;
}

bool IsSolaContinuationLine(string line)
{
  return Regex.IsMatch(
    line,
    @"^(display|display-box|red,)",
    RegexOptions.IgnoreCase);
}

void ReadStenly(ref List<Article> articles, string text)
{
  var lines = text.Split(new[] { "\r\n", "\n" }, StringSplitOptions.RemoveEmptyEntries);

  Article current = null;

  foreach (var raw in lines)
  {
    string line = raw.Trim();

    // product code (DW... or DCS... etc)
    if (Regex.IsMatch(line, @"^[A-Z0-9\-]{5,}$"))
    {
      current = new Article();
      current.Code = line;
      articles.Add(current);
      continue;
    }

    // EAN (13 digits)
    if (Regex.IsMatch(line, @"^\d{13}$") && current != null)
    {
      current.EAN = line;
      continue;
    }

    // quantity line
    if (Regex.IsMatch(line, @"^\d+$") && current != null && current.Quantity == null)
    {
      current.Quantity = line;
      continue;
    }

    // price
    if (Regex.IsMatch(line, @"^\d+,\d{2}$") && current != null)
    {
      if (current.Price == null)
        current.Price = line;
      else
        current.Total = line;

      continue;
    }

    // description
    if (current != null && current.Name == null && line.Length > 5)
    {
      current.Name = line;
    }
  }
}

void ReadMakita(ref List<Article> articles, string text)
{
  // Pattern: Article code (alphanumeric), quantity (integer), price (decimal)
  var articlePattern = new Regex(
    @"^\s*(\d+)\s+([A-Z0-9\-]+)\s+(.+?)\s+(БР|ОП)\s+(\d+)\s+([\d,]+)\s+(\d+)\s+(\d+)\s+([\d,]+)\s+([\d,]+)",
    RegexOptions.Multiline);

  Console.WriteLine("Articles found:");

  foreach (Match match in articlePattern.Matches(text))
  {
    var article = new Article
    {
      Line = match.Groups[1].Value,
      Code = match.Groups[2].Value,
      Name = match.Groups[3].Value.Trim(),
      Unit = match.Groups[4].Value,
      Quantity = match.Groups[5].Value,
      Price = match.Groups[9].Value,
      Total = match.Groups[10].Value
    };

    articles.Add(article);
  }
}

void ReadBosh(ref List<Article> articles, string text)
{
  // Pattern: Article code (alphanumeric), quantity (integer), price (decimal)
  var articlePattern = new Regex(
     //@"^\s*(\d+)\s+([0-9A-Z\.]+)\s+(\d+)\s+(Бр)\s+([\d,]+)\s+([\d,]+)\s+EUR\s*\r?\n\s*(.+?)\s+(Бр)",
     @"^\s*(\d+)\s+([0-9A-Z\.]+)\s+(\d+)\s+(Бр)\s+([\d,]+)\s+([\d,]+)\s+EUR\s*\r?\n\s*(.+?)\s+Бр",
    RegexOptions.Multiline);

  Console.WriteLine("Articles found:");

  foreach (Match match in articlePattern.Matches(text))
  {
    var article = new Article
    {
      Line = match.Groups[1].Value,
      Code = match.Groups[2].Value,
      Quantity = match.Groups[3].Value,
      Unit = match.Groups[4].Value,
      Price = match.Groups[5].Value,
      Total = match.Groups[6].Value,
      Name = match.Groups[7].Value.Trim()
    };

    articles.Add(article);
  }
}
