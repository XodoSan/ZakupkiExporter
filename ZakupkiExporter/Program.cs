using OfficeOpenXml;
using System.Text;
using System.Text.Json;

class Program
{
    static readonly HttpClient http = new HttpClient();

    // Шаблоны эндпоинтов. Для 44-ФЗ — common-info и supplier-results.
    static readonly Dictionary<string, string[]> EndpointsByLaw = new()
    {
        // { lawType, array of endpoint templates (regNumber placeholder {0}) }
        ["44-ФЗ"] = new[]
        {
            "https://zakupki.gov.ru/api/mobile/proxy/917/epz/order/notice/ea44/view/common-info.html?regNumber={0}",
            "https://zakupki.gov.ru/api/mobile/proxy/917/epz/order/notice/ea44/view/supplier-results.html?regNumber={0}"
        },
        ["223-ФЗ"] = new[]
        {
            // общая информация (для 223 ФЗ используется другой шаблон)
            "https://zakupki.gov.ru/api/mobile/proxy/917/223/purchase/public/purchase/info/common-info.html?regNumber={0}"
        }
    };

    static async Task<int> Main(string[] args)
    {
        Console.OutputEncoding = Encoding.UTF8;
        ExcelPackage.License.SetNonCommercialPersonal("Xodosan");

        if (args.Length == 0)
        {
            Console.WriteLine("Usage: dotnet run <regNumber>");
            Console.WriteLine("Программа будет запрашивать данные для 44-ФЗ и 223-ФЗ по данному regNumber и сохранять Excel-файлы.");
            return 1;
        }

        string regNumber = args[0].Trim();
        if (string.IsNullOrEmpty(regNumber))
        {
            Console.WriteLine("Пустой regNumber.");
            return 1;
        }

        Console.WriteLine($"Обработка регистрационного номера: {regNumber}");

        foreach (var kv in EndpointsByLaw)
        {
            string law = kv.Key;
            string[] templates = kv.Value;

            var pairs = new List<KeyValuePair<string, string>>();

            foreach (var template in templates)
            {
                var url = string.Format(template, Uri.EscapeDataString(regNumber));
                Console.WriteLine($"GET {law} -> {url}");
                try
                {
                    var respText = await FetchWithRetry(url);
                    if (string.IsNullOrWhiteSpace(respText))
                    {
                        Console.WriteLine($"Пустой ответ для {url}");
                        continue;
                    }

                    // Попытаемся распарсить как JSON. Если удалось — flatten JSON.
                    bool parsedJson = false;
                    try
                    {
                        using var doc = JsonDocument.Parse(respText);
                        if (doc.RootElement.ValueKind != JsonValueKind.Undefined)
                        {
                            FlattenJsonElement(doc.RootElement, $"{GetSourcePrefix(template)}", pairs);
                            parsedJson = true;
                        }
                    }
                    catch (JsonException)
                    {
                        parsedJson = false;
                    }

                    if (!parsedJson)
                    {
                        var key = $"{GetSourcePrefix(template)}:raw";
                        pairs.Add(new KeyValuePair<string, string>(key, Truncate(respText, 32000)));
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Ошибка запроса {url}: {ex.Message}");
                    pairs.Add(new KeyValuePair<string, string>($"{GetSourcePrefix(template)}:error", ex.Message));
                }
            }

            if (pairs.Count == 0)
            {
                Console.WriteLine($"Для {law} данных не найдено по номеру {regNumber}.");
                continue;
            }

            // Сохраняем в Excel
            var datePart = DateTime.Now.ToString("yyyyMMdd_HHmmss");
            // Формат имени: 44-ФЗ-{дата}-{номер}.xlsx
            var safeLaw = MakeFileNameSafe(law);
            var fileName = $"{safeLaw}-{datePart}-{MakeFileNameSafe(regNumber)}.xlsx";
            var outPath = Path.Combine(Directory.GetCurrentDirectory(), fileName);
            SaveToExcel(pairs, outPath, law, regNumber);
            Console.WriteLine($"Сохранено: {outPath}");
        }

        Console.WriteLine("Готово.");
        return 0;
    }

    static async Task<string> FetchWithRetry(string url, int tries = 3)
    {
        for (int i = 1; i <= tries; i++)
        {
            try
            {
                using var req = new HttpRequestMessage(HttpMethod.Get, url);
                req.Headers.UserAgent.ParseAdd("ZakupkiExporter/1.0");
                using var resp = await http.SendAsync(req);
                var text = await resp.Content.ReadAsStringAsync();
                if (resp.IsSuccessStatusCode)
                    return text;
                else
                {
                    // Если 404 или иное — вернуть текст, но логировать
                    Console.WriteLine($"HTTP {(int)resp.StatusCode} {resp.ReasonPhrase} для {url}");
                    return text;
                }
            }
            catch (Exception ex) when (i < tries)
            {
                Console.WriteLine($"Попытка {i} не удалась: {ex.Message}. Ретрай...");
                await Task.Delay(500 * i);
            }
        }
        throw new Exception("Все попытки запроса завершились неудачей.");
    }

    static string GetSourcePrefix(string template)
    {
        // Попробуем получить читаемый префикс исходя из шаблона URL
        if (template.Contains("/ea44/")) return "ea44";
        if (template.Contains("/223/")) return "223";
        if (template.Contains("/zk504/")) return "zk504";
        if (template.Contains("/zk20/")) return "zk20";
        if (template.Contains("/rpec/")) return "rpec";
        if (template.Contains("supplier-results")) return "supplier-results";
        if (template.Contains("common-info")) return "common-info";
        return "source";
    }

    static void FlattenJsonElement(JsonElement el, string prefix, List<KeyValuePair<string, string>> output)
    {
        switch (el.ValueKind)
        {
            case JsonValueKind.Object:
                foreach (var prop in el.EnumerateObject())
                {
                    var newPrefix = string.IsNullOrEmpty(prefix) ? prop.Name : $"{prefix}.{prop.Name}";
                    FlattenJsonElement(prop.Value, newPrefix, output);
                }
                break;
            case JsonValueKind.Array:
                int i = 0;
                foreach (var item in el.EnumerateArray())
                {
                    var newPrefix = $"{prefix}[{i}]";
                    FlattenJsonElement(item, newPrefix, output);
                    i++;
                }
                if (i == 0)
                {
                    output.Add(new KeyValuePair<string, string>(prefix, "[]"));
                }
                break;
            case JsonValueKind.String:
                output.Add(new KeyValuePair<string, string>(prefix, el.GetString() ?? ""));
                break;
            case JsonValueKind.Number:
                output.Add(new KeyValuePair<string, string>(prefix, el.GetRawText()));
                break;
            case JsonValueKind.True:
            case JsonValueKind.False:
                output.Add(new KeyValuePair<string, string>(prefix, el.GetRawText()));
                break;
            case JsonValueKind.Null:
                output.Add(new KeyValuePair<string, string>(prefix, ""));
                break;
            default:
                output.Add(new KeyValuePair<string, string>(prefix, el.GetRawText()));
                break;
        }
    }

    static void SaveToExcel(List<KeyValuePair<string, string>> pairs, string filePath, string lawType, string regNumber)
    {
        using var p = new ExcelPackage();
        var ws = p.Workbook.Worksheets.Add("Export");

        // Заголовок
        ws.Cells[1, 1].Value = "Field";
        ws.Cells[1, 2].Value = "Value";
        ws.Row(1).Style.Font.Bold = true;

        int row = 2;
        foreach (var kv in pairs)
        {
            ws.Cells[row, 1].Value = kv.Key;
            ws.Cells[row, 2].Value = kv.Value;
            row++;
        }

        // Подстройка ширины
        ws.Column(1).AutoFit();
        ws.Column(2).Width = Math.Min(200, Math.Max(30, ws.Column(2).Width));
        ws.Cells[1, 1, row - 1, 2].Style.WrapText = true;

        // Сохранение
        var fi = new FileInfo(filePath);
        p.SaveAs(fi);
    }

    static string MakeFileNameSafe(string s)
    {
        foreach (var c in Path.GetInvalidFileNameChars())
            s = s.Replace(c, '_');
        return s.Replace("/", "_").Replace("\\", "_");
    }

    static string Truncate(string s, int max)
    {
        if (string.IsNullOrEmpty(s)) return s;
        if (s.Length <= max) return s;
        return s.Substring(0, max - 3) + "...";
    }
}
