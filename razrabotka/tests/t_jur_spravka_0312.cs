// Проверка 03.12 (по фото пользователя): справка юр - «Абонент:» без «Наименование плательщика:», «Объект:» без отступа;
// без приложений нет «К справке прилагается:»; дата подписей идёт за датой данных ПУ; «Наряд…» - юр наряд по справке.
// Старый шаблон (до 03.12) исправляется в рабочей копии. Вымышленная юр база T_FTU. Аргументы: папка программы, старый шаблон (необяз.).
using System; using System.Windows.Forms; using System.Reflection; using System.IO; using System.Text; using System.Collections.Generic;
public static class T {
    static BindingFlags BF = BindingFlags.NonPublic | BindingFlags.Instance | BindingFlags.Public;
    static object F(object o, string n) { return o.GetType().GetField(n, BF).GetValue(o); }
    static int bad = 0;
    static void Eq(string what, string got, string want) {
        bool ok = got == want; if (!ok) bad++;
        Console.WriteLine((ok ? "ОК   " : "ОШИБКА ") + what + ": «" + got + "»" + (ok ? "" : " (ждали «" + want + "»)"));
    }
    static string Text(string docx) {
        foreach (ZipEntry e in Zip.Read(docx)) if (e.Name == "word/document.xml")
            return System.Text.RegularExpressions.Regex.Replace(System.Text.RegularExpressions.Regex.Replace(Encoding.UTF8.GetString(e.GetData()).Replace("</w:p>", "\n"), "<w:br\\s*/>", "\n"), "<[^>]+>", "");
        return "";
    }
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
            if (step == 2) {
                s.SetV("kp", "11118"); s.SetV("nab", "26"); s.ByCard();
                return;
            }
            if (step == 3) {
                s.SetV("prichina", "Прошу исключить из расчётов следующие приборы учета");
                s.SetV("att", "");
                s.SetV("data_pu", "25.11.2026");
                Eq("дата подписей - за датой данных ПУ", s.V("data_podp"), "25.11.2026");
                string f = s.Save(false, false);
                string x = Text(f);
                Eq("«Наименование плательщика» нет", x.Contains("Наименование плательщика") ? "есть" : "нет", "нет");
                Eq("строка абонента", x.Contains("\nАбонент: ") ? "с начала строки" : "?", "с начала строки");
                Eq("строка объекта без отступа", x.Contains("\nОбъект: ") ? "с начала строки" : "?", "с начала строки");
                Eq("без приложений - «К справке прилагается» нет", x.Contains("прилагается") ? "есть" : "нет", "нет");
                s.SetV("att", "Заявление абонента");
                x = Text(s.Save(false, false));
                Eq("с приложением - есть", x.Contains("К справке прилагается:") && x.Contains("Заявление абонента.") ? "есть" : "нет", "есть");
                Console.WriteLine("--- пломбы, свой текст, две копии (03.12)");
                Eq("две копии - по умолчанию", s.V("dve"), "1");
                // 15.12: пломбы - в строке счётчика (столбцы 11 КК, 12 ВА, 13 другие); в карточке 7 счётчиков - строка «ПУ № ...: »
                RowList pu = (RowList)F(s, "pu");
                pu.SetCell(0, 12, "4830542"); pu.SetCell(0, 11, "4830541"); pu.SetCell(0, 13, "ДСТП | 4828778");
                s.SetV("svoy", "Первая строка своего текста\nВторая строка");
                string f2 = s.Save(false, false);
                x = Text(f2);
                Eq("строка пломб", x.Contains("Пломбы: ПУ № 80504000: ВА № 4830542; КК № 4830541; ДСТП № 4828778.") ? "есть" : "нет", "есть");
                Eq("свой текст - две строки", x.Contains("\nПервая строка своего текста\nВторая строка") ? "есть" : "нет", "есть");
                int copies = 0, jj = -1; while ((jj = x.IndexOf("СПРАВКА", jj + 1)) >= 0) copies++;
                Eq("экземпляров на листе", copies.ToString(), "2");
                System.Collections.Generic.List<SealRegistry.Use> us = SealRegistry.All(a[0], Memory.For(Path.Combine(a[0], "nastroiki.txt")));
                string got = "";
                foreach (SealRegistry.Use u in us) if (u.Number == "4828778") got = u.Note + " | " + u.Ls + " | " + u.Date + " | " + u.Meter + " | " + u.Source;
                Eq("пломба в отчёте (место, договор/карточка, дата, счётчик)", got.Length > 0 ? got.Substring(0, got.IndexOf(" | справка юр")) : "нет",
                    "ДСТП | дог. 11118/26 | 25.11.2026 | 80504000");
                Console.WriteLine("--- «Наряд…»");
                m.OpenJurNaryad(s, s.NaryadData());
                return;
            }
            if (step == 4) {
                JurNaryadForm n = (JurNaryadForm)F(m, "jnar");
                Eq("наряд: потребитель / вид", n.V("potr") + " / " + n.V("vid"), s.V("abonent") + " / отключение");
                Eq("наряд: адрес", n.V("adres"), s.V("adres").TrimEnd('.'));
                Eq("«Назад» из наряда - в справку", F(n, "Back") == (object)s ? "справка" : "?", "справка");
                Console.WriteLine(bad == 0 ? "ВСЁ ОК" : "ОШИБОК: " + bad);
                t.Stop(); Environment.Exit(0);
            }
        };
        t.Start(); Application.Run(m);
    }
}
