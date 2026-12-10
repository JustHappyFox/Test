// Проверка 10.12: доп. соглашение пакета юр лица - столбец «Показания» перед «ТРЭТ» (и со старым шаблоном - добавляется сам).
// Данные вымышленные. Аргумент: папка программы.
using System; using System.Windows.Forms; using System.Reflection; using System.IO; using System.Text;
public static class T {
    static BindingFlags BF = BindingFlags.NonPublic | BindingFlags.Instance | BindingFlags.Public;
    static object F(object o, string n) { return o.GetType().GetField(n, BF).GetValue(o); }
    static int bad = 0;
    static void Has(string what, bool ok, string got) { if (!ok) bad++; Console.WriteLine((ok ? "ОК   " : "ОШИБКА ") + what + ": «" + got + "»"); }
    [STAThread] public static void Main(string[] a) {
        Application.EnableVisualStyles();
        StartMenu m = new StartMenu(a[0], "проверка");
        Timer t = new Timer(); t.Interval = 2000; int step = 0;
        t.Tick += delegate {
            step++;
            if (step == 1) { m.OpenBs(m); return; }
            BsForm b = (BsForm)F(m, "bs");
            foreach (string[] x in new string[][] { new string[] { "dog_nom", "12345" }, new string[] { "abonent", "ООО «Тест»" }, new string[] { "obekt", "Базовая станция БС-0001" },
                    new string[] { "np_tip", "д." }, new string[] { "np", "Тестовка" }, new string[] { "pitanie", "ТП-0001" }, new string[] { "tret", "1,2" }, new string[] { "prim", "-" },
                    new string[] { "pu", "ЩУЭ|Тестовый-3Ф|11111111|3х230/400|5(60)|000123,45|2|2026|-|-|1|6+2" } })
                b.SetV(x[0], x[1]);
            string dir = b.Save(false, false);
            string xml = "";
            foreach (ZipEntry e in Zip.Read(Path.Combine(dir, "Доп. соглашение.docx"))) if (e.Name == "word/document.xml") xml = Encoding.UTF8.GetString(e.GetData());
            string tx = System.Text.RegularExpressions.Regex.Replace(xml.Replace("</w:tc>", "|"), "<[^>]+>", "");
            int h = tx.IndexOf("Показания|ТРЭТ|");
            Has("заголовок: «Показания» перед «ТРЭТ»", h >= 0, h >= 0 ? "Показания|ТРЭТ" : "нет");
            Has("в строке: показания перед ТРЭТ", tx.Contains("|000123,45|1,2|"), tx.Contains("000123,45") ? "есть 000123,45" : "нет");
            Console.WriteLine(bad == 0 ? "ВСЁ ОК" : "ОШИБОК: " + bad);
            t.Stop(); Environment.Exit(0);
        };
        t.Start(); Application.Run(m);
    }
}
