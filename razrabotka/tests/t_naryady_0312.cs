// Проверка 03.12: юр наряд - на бланке быта (альбомный лист, naryad.docx), после названия - договор-карточка, после адреса - телефон;
// быт наряд - лицевой после Ф.И.О., телефон после адреса. Данные вымышленные (юр база T_FTU). Аргумент: папка программы.
using System; using System.Windows.Forms; using System.Reflection; using System.IO; using System.Text;
public static class T {
    static BindingFlags BF = BindingFlags.NonPublic | BindingFlags.Instance | BindingFlags.Public;
    static object F(object o, string n) { return o.GetType().GetField(n, BF).GetValue(o); }
    static int bad = 0;
    static void Has(string what, string text, string part) {
        bool ok = text.Contains(part); if (!ok) bad++;
        Console.WriteLine((ok ? "ОК   " : "ОШИБКА ") + what + ": " + (ok ? "«" + part + "»" : "нет «" + part + "»"));
    }
    static string Xml(string docx) {
        foreach (ZipEntry e in Zip.Read(docx)) if (e.Name == "word/document.xml") return Encoding.UTF8.GetString(e.GetData());
        return "";
    }
    static string Text(string x) { return System.Text.RegularExpressions.Regex.Replace(x.Replace("</w:p>", "\n"), "<[^>]+>", ""); }
    [STAThread] public static void Main(string[] a) {
        Istochnik.Save(true, "", Environment.GetEnvironmentVariable("T_FTU"), "");
        DocPreview.Open = delegate(string p) { };
        Application.EnableVisualStyles();
        StartMenu m = new StartMenu(a[0], "проверка");
        Timer t = new Timer(); t.Interval = 2500; int step = 0;
        t.Tick += delegate {
            step++;
            if (step == 1) { m.OpenJurSpravka(m, null, null); return; }
            JurSpravkaForm s = (JurSpravkaForm)F(m, "jspr");
            if (step == 2) { s.SetV("kp", "11118"); s.SetV("nab", "26"); s.ByCard(); return; }
            if (step == 3) { s.SetV("prichina", "Прошу исключить из расчётов следующие приборы учета"); m.OpenJurNaryad(s, s.NaryadData()); return; }
            if (step == 4) {
                Console.WriteLine("--- юр наряд");
                JurNaryadForm n = (JurNaryadForm)F(m, "jnar");
                n.SetV("res", "РЭС-3"); n.SetV("mesto", "ТП-0001, РУ-0,4 кВ"); n.SetV("tel", "+375 29 000-00-00"); n.SetV("prichina", "Расторжение договора");
                string x = Xml(n.Save(false, false)), tx = Text(x);
                Has("бланк быта - альбомный лист", x, "w:orient=\"landscape\"");
                Has("название + договор-карточка", tx, "ООО «Тестстрой» (дог. 11118/26)");
                Has("адрес + телефон", tx, "Полевая, 34, тел. +375 29 000-00-00");
                Has("на отключение", tx, "на отключение электросети");
                Has("корешок", tx, "Отрывной корешок наряда");
                Console.WriteLine("   второго наряда нет: " + (tx.Contains("НАРЯД №") && tx.IndexOf("НАРЯД №") == tx.LastIndexOf("НАРЯД №")));
                m.OpenNaryad(m, null, null);
                return;
            }
            if (step == 5) {
                Console.WriteLine("--- быт наряд");
                NaryadForm b = (NaryadForm)F(m, "nar");
                foreach (string[] kv in new string[][] { new string[] { "ls", "5002099000001" }, new string[] { "fio", "Тестов Тест Тестович" }, new string[] { "tel", "+375 29 111-11-11" },
                        new string[] { "np", "Тестовка" }, new string[] { "ulica", "Лесная" }, new string[] { "dom", "5" }, new string[] { "obekt", "жилой дом" },
                        new string[] { "prichina", "Допуск в эксплуатацию" }, new string[] { "tp", "0001" }, new string[] { "komu", "РЭС-3" } })
                    b.SetV(kv[0], kv[1]);
                string tx = Text(Xml(b.Save(false, false)));
                Has("Ф.И.О. + лицевой", tx, "Гр. Тестов Тест Тестович (л/с 5002099000001)");
                Has("адрес + телефон", tx, "д. 5, тел. +375 29 111-11-11");
                Console.WriteLine(bad == 0 ? "ВСЁ ОК" : "ОШИБОК: " + bad);
                t.Stop(); Environment.Exit(0);
            }
        };
        t.Start(); Application.Run(m);
    }
}
