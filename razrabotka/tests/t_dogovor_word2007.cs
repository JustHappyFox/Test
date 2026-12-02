// Проверка 02.12: договор для старого Word (2007): в готовом docx нет имён ISO start/end (рамки ячеек, отступы, выравнивание) -
// иначе у таблиц приложения пропадают вертикальные рамки; кадастровый номер - в строке объекта «жилой дом (600/С-...)», не под 28.1.
// Данные вымышленные. Аргумент: папка программы; второй - куда положить готовый docx для рендера.
using System; using System.Windows.Forms; using System.Reflection; using System.IO; using System.Text;
public static class T {
    static BindingFlags BF = BindingFlags.NonPublic | BindingFlags.Instance | BindingFlags.Public;
    static int bad = 0;
    static void Eq(string what, bool ok, string got) { if (!ok) bad++; Console.WriteLine((ok ? "ОК   " : "ОШИБКА ") + what + ": «" + got + "»"); }
    [STAThread] public static void Main(string[] a) {
        DocPreview.Open = delegate(string p) { };
        Application.EnableVisualStyles();
        StartMenu m = new StartMenu(a[0], "проверка");
        Timer t = new Timer(); t.Interval = 2500; int step = 0;
        t.Tick += delegate {
            step++;
            if (step == 1) { m.OpenDogovor(); return; }
            DogovorForm d = m.Dogovor;
            if (step == 2) {
                foreach (string[] x in new string[][] {
                    new string[] { "ls", "099000001" }, new string[] { "fio", "Тестов Тест Тестович" }, new string[] { "obekt", "Жилой дом" },
                    new string[] { "kadastr", "600/С-000001" }, new string[] { "np", "Тестовка" }, new string[] { "ulica", "Лесная" }, new string[] { "dom", "5" },
                    new string[] { "moshn", "15" }, new string[] { "pu1_zav", "80000001" }, new string[] { "pu1_tip", "CE318BY S31.146.JPR.QUVFL" } })
                    d.SetV(x[0], x[1]);
                string f = d.Create(false, false);
                Console.WriteLine("   договор: " + (f != null ? Path.GetFileName(f) : "НЕТ"));
                if (f == null) { t.Stop(); Environment.Exit(1); }
                if (a.Length > 1) File.Copy(f, a[1], true);
                string xml = "";
                foreach (ZipEntry e in Zip.Read(f)) if (e.Name.StartsWith("word/") && e.Name.EndsWith(".xml") && e.Name != "word/numbering.xml") xml += Encoding.UTF8.GetString(e.GetData());
                int iso = 0;
                foreach (string s in new string[] { "<w:start ", "<w:end ", " w:start=\"", " w:end=\"", "w:val=\"start\"", "w:val=\"end\"" }) {
                    int i = -1; while ((i = xml.IndexOf(s, i + 1)) >= 0) { if (s == " w:start=\"" && xml.LastIndexOf("<w:pgNumType", i) > xml.LastIndexOf(">", i)) continue; iso++; }
                }
                Eq("имён ISO start/end в договоре нет", iso == 0, iso.ToString());
                string text = System.Text.RegularExpressions.Regex.Replace(xml, "<[^>]+>", "");
                Eq("кадастр в строке объекта", text.Contains("жилой дом (600/С-000001)"), text.Contains("жилой дом (600/С-000001)") ? "есть" : "нет");
                int k = 0, j = -1; while ((j = text.IndexOf("600/С-000001", j + 1)) >= 0) k++;
                Eq("кадастр - один раз (не под 28.1)", k == 1, k.ToString());
                Console.WriteLine(bad == 0 ? "ВСЁ ОК" : "ОШИБОК: " + bad);
                t.Stop(); Environment.Exit(0);
            }
        };
        t.Start(); Application.Run(m);
    }
}
