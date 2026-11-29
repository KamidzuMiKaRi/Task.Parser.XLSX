using System.IO;
using System.Text;
using System.Xml;

namespace Task.Parser.XLSX.Services;

/// <summary>
/// Сохраняет отчёт: таблицу (заголовки + строки, все изменения уже применены
/// в памяти) в файл XML Spreadsheet 2003. Это текстовый XML-формат Excel,
/// который открывается без жёсткой блокировки (в отличие от бинарного .xls,
/// собранного вручную). Приложение сохраняет файл с расширением .xls — Excel
/// при первом открытии спросит подтверждение формата файла. Все значения
/// пишутся как текст (ss:Type="String") — дословно те же строки, что и в CSV.
/// </summary>
public static class XmlSpreadsheetReportWriter
{
    /// <summary>Имя листа в книге отчёта.</summary>
    private const string SheetName = "Лист1";

    public static void Save(string path, IReadOnlyList<string> headers, IEnumerable<IReadOnlyList<string>> rows)
    {
        var rowsList = rows.ToList();

        // Проверка данных на входе: таблица с нулём столбцов или строками
        // разной длины не может быть записана корректно.
        if (headers.Count == 0)
            throw new InvalidDataException("Нечего сохранять: таблица без заголовков.");
        if (rowsList.Any(r => r.Count != headers.Count))
            throw new InvalidDataException("Строки таблицы имеют разное число ячеек.");

        using var writer = new StreamWriter(path, false, new UTF8Encoding(encoderShouldEmitUTF8Identifier: true));
        writer.WriteLine("<?xml version=\"1.0\" encoding=\"UTF-8\"?>");
        // Директива заставляет Excel открыть файл как книгу без лишних вопросов.
        writer.WriteLine("<?mso-application progid=\"Excel.Sheet\"?>");
        writer.WriteLine("<Workbook xmlns=\"urn:schemas-microsoft-com:office:spreadsheet\"");
        writer.WriteLine(" xmlns:o=\"urn:schemas-microsoft-com:office:office\"");
        writer.WriteLine(" xmlns:x=\"urn:schemas-microsoft-com:office:excel\"");
        writer.WriteLine(" xmlns:ss=\"urn:schemas-microsoft-com:office:spreadsheet\"");
        writer.WriteLine(" xmlns:html=\"http://www.w3.org/TR/REC-html40\">");
        writer.WriteLine(" <DocumentProperties xmlns=\"urn:schemas-microsoft-com:office:office\">");
        writer.WriteLine("  <Author>Task.Parser.XLSX</Author>");
        writer.WriteLine("  <LastAuthor>Task.Parser.XLSX</LastAuthor>");
        writer.WriteLine("  <Created>" +
            XmlConvert.ToString(DateTime.Now, XmlDateTimeSerializationMode.Local) + "</Created>");
        writer.WriteLine(" </DocumentProperties>");
        writer.WriteLine(" <Worksheet ss:Name=\"" + EscapeAttribute(SheetName) + "\">");
        writer.WriteLine("  <Table>");
        WriteRow(writer, headers);
        foreach (var row in rowsList)
            WriteRow(writer, row);
        writer.WriteLine("  </Table>");
        writer.WriteLine(" </Worksheet>");
        writer.WriteLine("</Workbook>");
    }

    private static void WriteRow(TextWriter writer, IReadOnlyList<string> cells)
    {
        writer.Write("   <Row>");
        foreach (var cell in cells)
        {
            writer.Write("<Cell><Data ss:Type=\"String\">");
            writer.Write(EscapeText(Sanitize(cell)));
            writer.Write("</Data></Cell>");
        }
        writer.WriteLine("</Row>");
    }

    /// <summary>
    /// Заменяет управляющие символы, недопустимые в XML 1.0 (кроме табуляции,
    /// перевода строки и возврата каретки), пробелами.
    /// </summary>
    private static string Sanitize(string value)
    {
        bool clean = true;
        foreach (char c in value)
        {
            if (char.IsControl(c) && c is not '\t' and not '\n' and not '\r')
            {
                clean = false;
                break;
            }
        }
        if (clean)
            return value;

        var sb = new StringBuilder(value.Length);
        foreach (char c in value)
        {
            sb.Append(char.IsControl(c) && c is not '\t' and not '\n' and not '\r' ? ' ' : c);
        }
        return sb.ToString();
    }

    private static string EscapeText(string value) =>
        value.Replace("&", "&amp;").Replace("<", "&lt;").Replace(">", "&gt;")
             // Пробельные символы — ссылками на символы: как данные они не
             // схлопываются при разборе XML (так пишет и сам Excel).
             .Replace("\t", "&#9;").Replace("\n", "&#10;").Replace("\r", "&#13;");

    private static string EscapeAttribute(string value) =>
        value.Replace("&", "&amp;").Replace("<", "&lt;").Replace(">", "&gt;")
             .Replace("\"", "&quot;").Replace("'", "&apos;");
}
