// Проверка 05.12: пакет юр лица без прибора учёта (светофор и т.п.) - расчёт по установленной мощности: галочка снимает акт приемки
// и потери, справка «прибор учёта отсутствует», доп. соглашение - сумма мощностей и расчётное потребление в месяц. Данные вымышленные.
using System; using System.Windows.Forms; using System.Reflection; using System.IO; using System.Text;
public static class T {
    static BindingFlags BF = BindingFlags.NonPublic | BindingFlags.Instance | BindingFlags.Public;
    static object F(object o, string n) { return o.GetType().GetField(n, BF).GetValue(o); }
    static int bad = 0;
    static void Has(string what, string text, string part) {
        bool ok = text.Contains(part); if (!ok) bad++;
        Console.WriteLine((ok ? "ОК   " : "ОШИБКА ") + what + ": " + (ok ? "«" + part + "»" : "нет «" + part + "»"));
    }
    static string Text(string docx) {
        foreach (ZipEntry e in Zip.Read(docx)) if (e.Name == "word/document.xml") return System.Text.RegularExpressions.Regex.Replace(Encoding.UTF8.GetString(e.GetData()), "<[^>]+>", "");
        return "";
    }
    [STAThread] public static void Main(string[] a) {
        Application.EnableVisualStyles();
        StartMenu m = new StartMenu(a[0], "проверка");
        Timer t = new Timer(); t.Interval = 2000; int step = 0;
        t.Tick += delegate {
            step++;
            if (step == 1) { m.OpenBs(m); return; }
            BsForm b = (BsForm)F(m, "bs");
            foreach (string[] x in new string[][] { new string[] { "abonent", "ООО «Тестдор»" }, new string[] { "obekt", "Устройство светофорного регулирования" },
                    new string[] { "np_tip", "д." }, new string[] { "np", "Тестовка" }, new string[] { "pitanie", "ТП-0001" }, new string[] { "bez_pu", "1" },
                    new string[] { "moshn", "Светофор, 3 шт.|0,09|0,33|17 ч/сут.|Без выходных\nКонтроллер|0,05|1|24 ч/сут.|Без выходных" } })
                b.SetV(x[0], x[1]);
            Has("10.12: документы все (галочки не снимаются)", b.V("doc_akt") + "|" + b.V("doc_pot"), "1|1");
            b.SetV("doc_akt", ""); b.SetV("doc_pot", "");
            double p, k; b.Calc(out p, out k);
            Has("мощность и расчёт", Math.Round(p, 4).ToString(System.Globalization.CultureInfo.InvariantCulture) + " / " + Math.Round(k, 2).ToString(System.Globalization.CultureInfo.InvariantCulture), "0.14 / 52");
            string dir = b.Save(false, false);
            Has("документов 3", Directory.GetFiles(dir, "*.docx").Length.ToString(), "3");
            string spr = Text(Path.Combine(dir, "Справка для производства расчетов.docx")), ds = Text(Path.Combine(dir, "Доп. соглашение.docx"));
            Has("справка: причина", spr, "объект по установленной мощности (прибор учёта отсутствует)");
            Has("10.12: справка: ПУ - «без ПУ»", spr, "без ПУ");
            Has("справка: нагрузка", spr, "Светофор, 3 шт.");
            Has("10.12: доп. соглашение: «без ПУ»", ds, "без ПУ");
            Has("доп. соглашение: мощность и потребление", ds, "расчётное потребление 52,00 кВт·ч в месяц");
            Has("доп. соглашение: без разрешённой - сумма нагрузок", ds, "0,14 кВт");
            Has("без номера договора - без даты", ds, "от ____________");
            Console.WriteLine("--- «на всякий случай» - и акт, и потери (05.12)");
            b.SetV("doc_akt", "1"); b.SetV("doc_pot", "1"); b.SetV("dog_nom", "99999"); b.SetV("kart", "7");
            b.SetV("ds_mesto", "РУ-0,4 кВ"); b.SetV("ds_lico", "директора Тестова Т.Т."); b.SetV("ds_osnov", "устава"); b.SetV("linii", "0,22|АВВГ 3х6|0,231|5,17||"); b.SetV("razr_moshn", "1,5");
            b.GetType().GetMethod("RFor", BF).Invoke(b, new object[] { 0 });
            dir = b.Save(false, false);
            string akt = Text(Path.Combine(dir, "Акт приемки приборов учета.docx")), pot = Text(Path.Combine(dir, "Потери (Приложение 8).docx"));
            Has("акт: без строки пломбы клеммной крышки", akt.Contains("Клемная крышка") ? "есть" : "нет", "нет");
            Has("акт: без «прибор учета электроэнергии, отходящая»", akt.Contains("отходящая") ? "есть" : "нет", "нет");
            Has("потери: прибор отсутствует", pot, "Прибор расчетного учета отсутствует");
            Has("10.12: потери: строки «Wа = ... (установленная мощность)» нет", pot.Contains("установленная мощность") ? "есть" : "нет", "нет");
            Has("10.12: потери: без ссылок на таблицы/формулы ТКП", System.Text.RegularExpressions.Regex.IsMatch(pot, "таблица 6|формул[аы] \\(|п\\. 6\\.5") ? "есть" : "нет", "нет");
            // 17.12 (образец Приложения 8 по однофазной линии): реактивной энергии в расчёте нет; в таблице Rф = R0 = r0·L, в расчёте Rл = Rф + R0
            Has("17.12: потери: одна однофазная линия - без Wр и tgφ", pot.Contains("tgφ") || pot.Contains("реактивной энергии за") ? "есть" : "нет", "нет");
            Has("17.12: потери: шапка Rф = R0 = r0·L", pot, "Rф = R0 = r0·L, Ом");
            Has("17.12: потери: в таблице сопротивление одного провода", pot, "5,171,19427");
            // 17.12 (второе): «подставлял цифры и писал чему равен косинус - это не надо. Только формулы»
            Has("17.12: потери: Rл = Rф + R0 - формулой", pot, "=Rф+R0");
            Has("17.12: потери: без чисел в Rл = Rф + R0", pot.Contains("1,19427+") || pot.Contains("Rф+R0=") ? "есть" : "нет", "нет");
            Has("17.12: потери: без «cosφ = 0,995»", pot.Contains("0,995") ? "есть" : "нет", "нет");
            Has("17.12: потери: без «2·r0·L»", pot.Contains("2·r0·L") ? "есть" : "нет", "нет");
            Has("10.12: акт: «Абонент: дог., карт., наименование»", akt, "Абонент: дог. 99999/7, ООО «Тестдор»");
            Has("10.12: потери: «Абонент: дог., карт., наименование»", pot, "Абонент: дог. 99999/7, ООО «Тестдор»");
            Has("10.12: акт: Ки - прочерк", akt.Contains("0,33") ? "есть 0,33" : "нет", "нет");
            ds = Text(Path.Combine(dir, "Доп. соглашение.docx"));
            Has("доп. соглашение: разрешённая мощность по т.у.", ds, "1,5 кВт");
            Has("10.12: доп. соглашение: «по т.ч.у.»", ds, "по т.ч.у.");
            Has("10.12: доп. соглашение: «Абонент: дог., карт., наименование»", ds, "Абонент: дог. 99999/7, ООО «Тестдор»");
            Has("10.12: доп. соглашение: в преамбуле - одно наименование", ds, "и ООО «Тестдор», именуемое");
            Has("10.12: справка: «Абонент: дог., карт., наименование»", Text(Path.Combine(dir, "Справка для производства расчетов.docx")), "Абонент: дог. 99999/7, ООО «Тестдор»");
            spr = Text(Path.Combine(dir, "Справка для производства расчетов.docx"));
            Has("10.12: справка: без «Наименование плательщика»", spr.Contains("плательщика") ? "есть" : "нет", "нет");
            Has("10.12: справка: «Адрес:»", spr, "Адрес: ");
            Has("10.12: акт: «Адрес:»", akt, "Адрес: ");
            Has("10.12: потери: «Адрес:»", pot, "Адрес: ");
            Has("10.12: доп. соглашение: место установки", ds, "РУ-0,4 кВ");
            Has("10.12: доп. соглашение: в лице", ds, "в лице директора Тестова Т.Т.");
            Has("10.12: доп. соглашение: на основании", ds, "действующего на основании устава");
            Console.WriteLine(bad == 0 ? "ВСЁ ОК" : "ОШИБОК: " + bad);
            t.Stop(); Environment.Exit(0);
        };
        t.Start(); Application.Run(m);
    }
}
