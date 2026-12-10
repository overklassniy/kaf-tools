using System.Text;
using System.Text.Encodings.Web;
using System.Text.Json;
using System.Text.Json.Serialization;
using System.Text.Unicode;
using utils;

Console.InputEncoding = Encoding.Unicode;
Console.OutputEncoding = Encoding.Unicode;

// Входной каталог
string xlsdir = ".\\";

// Имя выходного JSON-файла
string outJsonName = "";

bool noFileOutput = false;

// Признак вывода результата в стандартный поток
bool toStd = false;

for (int i = 0; i < args.Length; ++i)
{
    switch (args[i])
    {
        case "-?":
            Console.WriteLine();
            Console.WriteLine("gparce [ПАРАМЕТРЫ]");
            Console.WriteLine();
            Console.WriteLine("ПАРАМЕТРЫ:");
            Console.WriteLine("   -i DIR — каталог входных файлов xls/xlsx со списками групп, по умолчанию ./");
            Console.WriteLine("   -o FILE — выходной JSON-файл, по умолчанию не задаётся");
            Console.WriteLine("   -s — дополнительно вывести JSON в стандартный поток");
            Console.WriteLine();

            return;
        case "-i": xlsdir = args[++i]; break;
        case "-o": outJsonName = args[++i]; break;
        case "-s": toStd = true; break;

    }
}

try
{
    GroupList groups = XlsGroupParser.ParseDirectory(xlsdir);

    JsonSerializerOptions options = new JsonSerializerOptions();
    options.WriteIndented = true;
    options.Encoder = JavaScriptEncoder.Create(UnicodeRanges.All);
    options.DefaultIgnoreCondition = JsonIgnoreCondition.WhenWritingDefault;

    string jsonString = JsonSerializer.Serialize(groups, options);

    if (outJsonName != "")
        File.WriteAllText(outJsonName, jsonString);

    if (toStd)
    {
        Console.WriteLine(jsonString);
    }

}
catch (Exception ex)
{
    Console.WriteLine(ex.ToString());
}
finally
{

}
