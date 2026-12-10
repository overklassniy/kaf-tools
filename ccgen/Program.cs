
using OfficeOpenXml;



using System.Text.Json;
using System.Text.Json.Serialization;
using System.Text;
using System.Text.Encodings.Web;

using System.Security.Cryptography.X509Certificates;
using System.Text.RegularExpressions;

using utils;


ExcelPackage.License.SetNonCommercialPersonal("Gavrilov AG");

Console.InputEncoding = Encoding.Unicode;
Console.OutputEncoding = Encoding.Unicode;

string inputJson = "";
string outFileName = "";
string paternFile = "";


FileInfo fi = new FileInfo("pattern.xlsx");
bool singleFile = false;


for (int i = 0; i < args.Length; ++i)
{
    switch (args[i])
    {
        case "-?":
            Console.WriteLine();
            Console.WriteLine("ccgen [OPTIONS]");
            Console.WriteLine();
            Console.WriteLine("OPTIONS:");
            Console.WriteLine("   -i FILE - входной файл");
            Console.WriteLine("   -o PATH - путь до файла или директории с результатом");
            Console.WriteLine("   -g - вывод в один файл");
            Console.WriteLine("   -p FILE - файл шаблона с группами");
            Console.WriteLine("      Теги в файле с шаблоном:");
            Console.WriteLine("      %group% - имя группы");
            Console.WriteLine("      %nstud% - номер первого студента");
            Console.WriteLine("      %studN% - ФИО первого студента, где N=");
            Console.WriteLine("         1 - ФИО занимает 3 ячейки");
            Console.WriteLine("         2 - ФИО занимает 1 ячейку");
            Console.WriteLine("         3 - ФИО занимает 1 ячейку и записывается в формате Фамилия И. О.");
            Console.WriteLine("         4 - ФИО занимает 1 ячейку и записывается в формате Фамилия Имя");
            Console.WriteLine("         5 - ФИО занимает 1 ячейку и записывается в формате Фамилия Имя О.");
            Console.WriteLine();
            return;
            break;
        case "-i": inputJson = args[++i]; break;
        case "-o": outFileName = args[++i]; break;
        case "-p": paternFile = args[++i]; break;
        case "-g": singleFile = true; break;
      

    }
}

FileInfo out_fi = new FileInfo(outFileName);

if (!Console.IsInputRedirected && inputJson == "")
{
    Console.WriteLine("Для программы нет входных данных");
    return;
}

if (Console.IsInputRedirected && inputJson != "")
{
    Console.WriteLine("Неоднозначный ввод");
    return;
}

string json = "";
string line = "";

if (Console.IsInputRedirected)
{
    var sr = new StringBuilder();

    while ((line = Console.ReadLine()) != null && line != "")
    {
        sr.AppendLine(line);
    }
    json = sr.ToString();
}
else
{
    json = File.ReadAllText(inputJson, Encoding.UTF8);
}



JsonSerializerOptions options = new JsonSerializerOptions
{
    Encoder = JavaScriptEncoder.Create(),
};

var grlist = JsonSerializer.Deserialize<GroupList>(json, options);

Console.WriteLine(json);


ExcelPackage? package  = null;
//ExcelWorksheet? paternSheet = null;

if (paternFile == "")
{
    package = new ExcelPackage(new FileInfo(paternFile));
    //paternSheet = package.Workbook.Worksheets[0];

}
else
{
    package = new ExcelPackage(new FileInfo(paternFile));
    //paternSheet = package.Workbook.Worksheets[0];
}


List<(ExcelPackage?,string)> packages = new List<(ExcelPackage?,string)>();
if (singleFile)
{
    packages.Add((new ExcelPackage(),new FileInfo(outFileName).Name));
}

    foreach (utils.Group gr in grlist.Groups)
    {
        if (!singleFile)
        {
            packages.Add((new ExcelPackage(), gr.Name));
        }

        int num = 1;
        foreach (var paternSheet in package.Workbook.Worksheets)
        {
            
            List<(int, int)> grnamecells = new List<(int, int)>();
            List<(int, int)> studcells = new List<(int, int)>();
            List<(int, int)> studnumcells = new List<(int, int)>();

            Dictionary<string, List<(int, int)>> tags = new Dictionary<string, List<(int, int)>>();
            tags["%group%"] = new List<(int, int)>();
            tags["%stud1%"] = new List<(int, int)>();
            tags["%stud2%"] = new List<(int, int)>();
            tags["%stud3%"] = new List<(int, int)>();
            tags["%stud4%"] = new List<(int, int)>();
            tags["%stud5%"] = new List<(int, int)>();
            tags["%nstud%"] = new List<(int, int)>();

            var tagregexes = tags.Keys.Select(x => new Regex(x)).ToList();  

            for (int i = 1; i < 100; ++i)
                for (int j = 1; j < 100; ++j)
                {
                    var s = paternSheet.Cells[i, j].Value?.ToString();
                    if (s == null) continue;

                    if (tags.Keys.Contains(s))
                        tags[s].Add((i, j));
                }
        string sheetname = gr.Name + " " + (num).ToString();
        num++;
            Console.WriteLine(sheetname);
            var curSheet = packages.Last().Item1?.Workbook.Worksheets.Add(sheetname,paternSheet);

            tags["%group%"].ForEach(x => curSheet.Cells[x.Item1, x.Item2].Value = gr.Name);


            for (int i = 0; i < gr.Students.Count; ++i)
            {

                foreach (var cell_index in tags["%nstud%"])
                {
                    var cell = curSheet.Cells[cell_index.Item1, cell_index.Item2];
                    curSheet.Cells[cell.Start.Row + i, cell.Start.Column].Value = i + 1;

                    if (gr.Students[i].IsHeadman)
                    {
                        curSheet.Cells[cell.Start.Row + i, cell.Start.Column].Style.Font.Bold = true;
                    }
                }

            

            var studtags = tags.Where(x => x.Key == "%stud1%" || x.Key == "%stud2%" || x.Key == "%stud3%" || x.Key == "%stud4%" || x.Key == "%stud5%").ToArray();
            foreach (var x in studtags)
            {
                int mode = int.Parse(x.Key[x.Key.Length - 2].ToString());

                foreach (var cell_index in x.Value)
                {
                    var cell = curSheet.Cells[cell_index.Item1, cell_index.Item2];

                    switch (mode)
                    {
                        case 1:
                            {

                                curSheet.Cells[cell.Start.Row + i, cell.Start.Column + 0].Value = gr.Students[i].Surname;
                                curSheet.Cells[cell.Start.Row + i, cell.Start.Column + 1].Value = gr.Students[i].Name;
                                curSheet.Cells[cell.Start.Row + i, cell.Start.Column + 2].Value = gr.Students[i].Lastname;

                                if (gr.Students[i].IsHeadman)
                                {
                                    curSheet.Cells[cell.Start.Row + i, cell.Start.Column + 0].Style.Font.Bold = true;
                                    curSheet.Cells[cell.Start.Row + i, cell.Start.Column + 1].Style.Font.Bold = true;
                                    curSheet.Cells[cell.Start.Row + i, cell.Start.Column + 2].Style.Font.Bold = true;
                                }

                                break;
                            }
                        case 2:
                            {
                                var fio = gr.Students[i].Surname;

                                if (gr.Students[i].Name != "")
                                    fio += " "+gr.Students[i].Name;

                                if (gr.Students[i].Surname != "")
                                    fio += " "+gr.Students[i].Surname;

                                if (!String.IsNullOrWhiteSpace(gr.Students[i].Lastname))
                                    fio += " " + gr.Students[i].Lastname;

                                curSheet.Cells[cell.Start.Row + i, cell.Start.Column + 0].Value = fio;


                                if (gr.Students[i].IsHeadman)
                                {
                                    curSheet.Cells[cell.Start.Row + i, cell.Start.Column + 0].Style.Font.Bold = true;
                                }
                                break;
                            }
                        case 3:
                            {
                                var fio = gr.Students[i].Surname;

                                if (!String.IsNullOrWhiteSpace(gr.Students[i].Name))
                                    fio += " " + gr.Students[i].Name[0] + ".";

                                if (!String.IsNullOrWhiteSpace(gr.Students[i].Lastname))
                                    fio += " " + gr.Students[i].Lastname[0] + ".";

                                curSheet.Cells[cell.Start.Row + i, cell.Start.Column + 0].Value = fio;


                                if (gr.Students[i].IsHeadman)
                                {
                                    curSheet.Cells[cell.Start.Row + i, cell.Start.Column + 0].Style.Font.Bold = true;
                                }
                                break;
                                
                            }
                        case 4:
                            {
                                var fio = gr.Students[i].Surname;

                                if (!String.IsNullOrWhiteSpace(gr.Students[i].Name))
                                    fio += " "+gr.Students[i].Name;

                                curSheet.Cells[cell.Start.Row + i, cell.Start.Column + 0].Value = fio;


                                if (gr.Students[i].IsHeadman)
                                {
                                    curSheet.Cells[cell.Start.Row + i, cell.Start.Column + 0].Style.Font.Bold = true;
                                }
                                break;
                            }
                        case 5:
                            {
                                var fio = gr.Students[i].Surname;

                                if (!String.IsNullOrWhiteSpace(gr.Students[i].Name))
                                    fio +=" "+gr.Students[i].Name;

                                if (!String.IsNullOrWhiteSpace(gr.Students[i].Lastname))
                                    fio += " "+gr.Students[i].Lastname[0] + ".";

                                curSheet.Cells[cell.Start.Row + i, cell.Start.Column + 0].Value = fio;


                                if (gr.Students[i].IsHeadman)
                                {
                                    curSheet.Cells[cell.Start.Row + i, cell.Start.Column + 0].Style.Font.Bold = true;
                                }
                                break;
                            }
                    }
                }
            }

              

            }
        }

        

    }

if (singleFile)
{
    packages[0].Item1.SaveAs($"{outFileName}.xlsx");
}
else
{
    Directory.CreateDirectory($"{outFileName}");
    foreach (var p in packages)
    {
        p.Item1.SaveAs($"{outFileName}\\{p.Item2}.xlsx");
    }
}


//Console.ReadKey();