// Проверка 15.12: пакет юр лица - пломбы в строке своего счётчика (pu: 12 КК, 13 ВА, 14 другие), общих полей КК/ВА/«другие» нет
// (маркировка и ток ВА - общие). Строка «Пломбы в акте»: пломбы только у первого счётчика - как раньше одной строкой, акт тот же;
// есть у других - «тип № номер: пломбы» по счётчикам, в акте на каждый счётчик с пломбами своё предложение (свой абзац);
// правка строки руками доходит до акта. «+» и «Новый по образцу» номера пломб не переносят. Старый пакет (общие plomba_klemm /
// plomba_vvod / plomba_drugoe) - пломбы к первому счётчику, строка в акте не считается правленой, сохраняется только по счётчикам.
// «Мои отчёты пломб» (SealRegistry.All): у каждой пломбы № её счётчика, «дог. <договор>», адрес коротко.
// Данные вымышленные (ООО «Тестовая», дог. 99999, д. Тестовка, счётчики 0123456x). Аргументы: папка программы, png-префикс.
// Запуск: SCREEN=1024x560 runtest.sh dogovor t_plomby_bs.cs <папка> <png> 26 (снимки делает сам тест: <png>_pu.png, <png>_pl.png)
using System; using System.Windows.Forms; using System.Reflection; using System.IO; using System.Text; using System.Collections;
using System.Collections.Generic; using System.Diagnostics; using System.Text.RegularExpressions;
public static class T {
    static BindingFlags BF = BindingFlags.NonPublic | BindingFlags.Instance | BindingFlags.Public;
    static object F(object o, string n) { FieldInfo fi = o.GetType().GetField(n, BF); return fi == null ? null : fi.GetValue(o); }
    static int bad = 0;
    static void Eq(string what, string got, string want) {
        bool ok = got == want; if (!ok) bad++;
        Console.WriteLine((ok ? "ОК   " : "ОШИБКА ") + what + ": «" + got + "»" + (ok ? "" : " (ждали «" + want + "»)"));
    }
    // ввод в ячейку строки «как руками» (TextChanged -> Edited -> Changed)
    static void Type(RowList l, int row, int col, string v) {
        IList rows = (IList)F(l, "rows");
        ((Control[])F(rows[row], "Cells"))[col].Text = v;
    }
    static string Xml(string docx) {
        foreach (ZipEntry e in Zip.Read(docx)) if (e.Name == "word/document.xml") return Encoding.UTF8.GetString(e.GetData());
        return "";
    }
    // абзацы акта о пломбах (текст каждого) и есть ли в них перенос строки
    static List<string> Sentences(string docx, out bool br) {
        List<string> r = new List<string>();
        br = false;
        foreach (string p in Xml(docx).Split(new string[] { "</w:p>" }, StringSplitOptions.None)) {
            string tx = Regex.Replace(p, "<[^>]+>", "");
            int k = tx.IndexOf("Клемная крышка");
            if (k < 0) continue;
            if (p.Contains("<w:br")) br = true;
            r.Add(tx.Substring(k));
        }
        return r;
    }
    static string Akt(BsForm b, string here, string name) {
        string f = Path.Combine(here, name + ".docx");
        b.Fill(BsForm.Docs[1], f);
        return f;
    }
    static string Uses(List<SealRegistry.Use> all, string source) {
        List<string> r = new List<string>();
        foreach (SealRegistry.Use u in all) if (u.Source == source) r.Add(u.Number + " " + u.Note + " | " + u.Meter + " | " + u.Ls + " | " + u.Address + " | " + u.Date);
        r.Sort(StringComparer.Ordinal);
        return string.Join("\n", r.ToArray());
    }
    static string Keys(string file) {
        List<string> r = new List<string>();
        foreach (string k in new string[] { "plomba_klemm", "plomba_vvod", "plomba_drugoe" }) if (DogovorForm.ReadData(file).ContainsKey(k)) r.Add(k);
        return r.Count == 0 ? "нет" : string.Join(", ", r.ToArray());
    }
    static void Snap(BsForm b, int card, string file) {
        Panel content = (Panel)F(b, "content");
        IList cards = (IList)F(b, "cards");
        Control p = (Control)F(cards[card], "Panel");
        content.AutoScrollPosition = new System.Drawing.Point(0, p.Top - content.AutoScrollPosition.Y - 4);
        Application.DoEvents();
        try { Process.Start("import", "-window root " + file).WaitForExit(); } catch { }
    }
    static void Common(BsForm b) {
        foreach (string[] x in new string[][] {
                new string[] { "dog_nom", "99999" }, new string[] { "dog_data", "01.02.2020" }, new string[] { "abonent", "ООО «Тестовая»" },
                new string[] { "obekt", "Возведение мобильной базовой станции БС-0009" }, new string[] { "np_tip", "д." }, new string[] { "np", "Тестовка" },
                new string[] { "ulica", "Тестовая" }, new string[] { "dom", "1" }, new string[] { "pitanie", "КТПБ-0009" },
                new string[] { "plomba_marka", "МЭСБ" }, new string[] { "va_tok", "63" }, new string[] { "data_akt", "01.12.2026" } })
            b.SetV(x[0], x[1]);
    }

    [STAThread] public static void Main(string[] a) {
        string here = a[0], png = a.Length > 1 ? a[1] : Path.Combine(here, "t");
        Application.EnableVisualStyles();
        StartMenu m = new StartMenu(here, "проверка");
        Memory mem = Memory.For(Path.Combine(here, "nastroiki.txt"));
        Timer t = new Timer(); t.Interval = 2000; int step = 0;
        string one = "МЭСБ 1111101; ВА(63)-МЭСБ 1111102, МЭСБ 1111103; ИК-МЭСБ 1111104;";
        t.Tick += delegate {
            step++;
            if (step == 1) { m.OpenBs(m); return; }
            BsForm b = (BsForm)F(m, "bs");
            RowList pu = (RowList)F(b, "pu");
            if (step == 2) {
                Console.WriteLine("--- раздел «Пломбы»: общих номеров нет, у строки счётчика свои столбцы");
                Dictionary<string, Control> inp = (Dictionary<string, Control>)F(b, "inp");
                Eq("общие поля КК/ВА", inp.ContainsKey("plomba_vvod") || inp.ContainsKey("plomba_klemm") ? "есть" : "нет", "нет");
                Eq("панель «другие пломбы»", F(b, "seals") == null ? "нет" : "есть", "нет");
                Eq("маркировка, ток ВА, строка в акт - остались", inp.ContainsKey("plomba_marka") && inp.ContainsKey("va_tok") && inp.ContainsKey("plomby") ? "да" : "нет", "да");
                Eq("строка в акт - в несколько строк", ((TextBox)inp["plomby"]).Multiline ? "да" : "нет", "да");
                Eq("столбцов в строке ПУ", pu.Caps.Length.ToString(), "15");
                Eq("столбцы 0-2 и 11 - на месте", pu.Caps[0] + " | " + pu.Caps[1] + " | " + pu.Caps[2] + " | " + pu.Caps[11], "Точка учёта | Тип счётчика | № счётчика | Разр.");
                Eq("столбцы 12-14", pu.Caps[12] + " | " + pu.Caps[13] + " | " + pu.Caps[14], "КК (пломбы) | ВА (пломбы) | Другие пломбы (ИК 333; ДСТП 444)");

                Console.WriteLine("--- один счётчик: строка пломб и акт - как раньше");
                Common(b);
                Type(pu, 0, 1, "СЕ 318 BY");
                Type(pu, 0, 2, "01234567");
                Type(pu, 0, 12, "1111101");
                Type(pu, 0, 13, "1111102, 1111103");
                Type(pu, 0, 14, "ик 1111104");
                Eq("пломбы в акте", b.V("plomby"), one);
                bool br;
                List<string> s = Sentences(Akt(b, here, "акт1"), out br);
                Eq("акт: предложение", string.Join(" / ", s.ToArray()), "Клемная крышка прибора учета СЕ 318 BY № 01234567 опломбирована пломбой " + one);
                Eq("старый ключ plomba_klemm = КК первого счётчика", b.V("plomba_klemm"), "1111101");

                Console.WriteLine("--- «+»: тип копируется, номера пломб - нет");
                ((Button)F(pu, "add")).PerformClick();
                Eq("строка 2: тип / пломбы", pu.Cell(1, 1) + " / «" + pu.Cell(1, 12) + pu.Cell(1, 13) + pu.Cell(1, 14) + "»", "СЕ 318 BY / «»");
                Eq("пломбы в акте не изменились", b.V("plomby"), one);
                Type(pu, 1, 2, "01234568");
                s = Sentences(Akt(b, here, "акт2"), out br);
                Eq("2 счётчика, пломбы только у первого: акт как раньше", string.Join(" / ", s.ToArray()),
                    "Клемная крышка прибора учета СЕ 318 BY № 01234567 опломбирована пломбой " + one);
            } else if (step == 3) {
                Console.WriteLine("--- три счётчика, пломбы у первого и третьего (второй без пломб - пропуск)");
                ((Button)F(pu, "add")).PerformClick();
                Type(pu, 2, 1, "СЕ 208 BY");
                Type(pu, 2, 2, "01234569");
                Type(pu, 2, 12, "1111107");
                Type(pu, 2, 14, "ДСТП 1111108");
                string two = "СЕ 318 BY № 01234567: " + one + "\r\nСЕ 208 BY № 01234569: МЭСБ 1111107; ДСТП-МЭСБ 1111108;";
                Eq("пломбы в акте - по счётчикам", b.V("plomby").Replace("\r\n", "¶"), two.Replace("\r\n", "¶"));
                bool br;
                List<string> s = Sentences(Akt(b, here, "акт3"), out br);
                Eq("акт: предложений (абзацев)", s.Count.ToString(), "2");
                Eq("акт: 1", s.Count > 0 ? s[0] : "", "Клемная крышка прибора учета СЕ 318 BY № 01234567 опломбирована пломбой " + one);
                Eq("акт: 2", s.Count > 1 ? s[1] : "", "Клемная крышка прибора учета СЕ 208 BY № 01234569 опломбирована пломбой МЭСБ 1111107; ДСТП-МЭСБ 1111108;");
                Eq("акт: каждое своим абзацем (без переноса строки)", br ? "перенос" : "абзацы", "абзацы");
                b.SetV("va_tok", "40");
                Eq("ток ВА - общий: строка пересобралась", b.V("plomby").Contains("ВА(40)-МЭСБ 1111102") ? "да" : "нет", "да");
                b.SetV("va_tok", "63");
                Snap(b, 4, png + "_pu.png");

                Console.WriteLine("--- пломбы только у третьего счётчика: в акте - он, не первый");
                Type(pu, 0, 12, ""); Type(pu, 0, 13, ""); Type(pu, 0, 14, "");
                Eq("пломбы в акте", b.V("plomby"), "СЕ 208 BY № 01234569: МЭСБ 1111107; ДСТП-МЭСБ 1111108;");
                s = Sentences(Akt(b, here, "акт4"), out br);
                Eq("акт", string.Join(" / ", s.ToArray()), "Клемная крышка прибора учета СЕ 208 BY № 01234569 опломбирована пломбой МЭСБ 1111107; ДСТП-МЭСБ 1111108;");
                Type(pu, 0, 12, "1111101"); Type(pu, 0, 13, "1111102, 1111103"); Type(pu, 0, 14, "ик 1111104");
                Eq("пломбы вернули - снова по счётчикам", b.V("plomby").Replace("\r\n", "¶"), two.Replace("\r\n", "¶"));
                Eq("повтора номеров нет - подсказка", ((Label)F(b, "plNote")).Text.StartsWith("Номера пломб") ? "подсказка" : ((Label)F(b, "plNote")).Text, "подсказка");
                Type(pu, 1, 13, "1111107");
                Eq("повтор номера у двух счётчиков - предупреждение", ((Label)F(b, "plNote")).Text.StartsWith("Повтор номера пломбы: 1111107") ? "есть" : ((Label)F(b, "plNote")).Text, "есть");
                Type(pu, 1, 13, "");
                Snap(b, 6, png + "_pl.png");
            } else if (step == 4) {
                Console.WriteLine("--- правка строки «Пломбы в акте» руками - доходит до акта");
                b.SetV("plomby", "СЕ 318 BY № 01234567: " + one + "\r\nСЕ 208 BY № 01234569: МЭСБ 1111107; ДСТП-МЭСБ 1111108 (поправлено);");
                bool br;
                List<string> s = Sentences(Akt(b, here, "акт5"), out br);
                Eq("акт: 2 после правки", s.Count > 1 ? s[1] : "", "Клемная крышка прибора учета СЕ 208 BY № 01234569 опломбирована пломбой МЭСБ 1111107; ДСТП-МЭСБ 1111108 (поправлено);");
                Type(pu, 2, 13, "1111109");
                Eq("правленая строка не пересобирается", b.V("plomby").Contains("(поправлено)") && !b.V("plomby").Contains("1111109") ? "да" : "нет", "да");
                Type(pu, 2, 13, "");
                b.SetV("plomby", "СЕ 318 BY № 01234567: " + one + "\r\nСЕ 208 BY № 01234569: МЭСБ 1111107; ДСТП-МЭСБ 1111108;");

                Console.WriteLine("--- сохранение пакета и «Мои отчёты пломб»");
                b.SetV("paket", "Тест новый");
                string dir = b.Save(false, false);
                Eq("пакет сформирован", dir != null ? Path.GetFileName(dir) : "НЕТ", "Тест новый");
                string file = Path.Combine(BsForm.DataFolder(here), "Тест новый.txt");
                Eq("в данных общих ключей пломб нет", Keys(file), "нет");
                string[] row3 = DogovorForm.ReadData(file)["pu"].Replace("\r", "").Split('\n')[2].Split('|');
                Eq("строка 3 в данных: №, КК, ВА, другие", row3.Length == 15 ? row3[2] + "|" + row3[12] + "|" + row3[13] + "|" + row3[14] : "полей " + row3.Length, "01234569|1111107||ДСТП 1111108");
                s = Sentences(Path.Combine(dir, "Акт приемки приборов учета.docx"), out br);
                Eq("акт в пакете: предложений", s.Count.ToString(), "2");
                Eq("отчёт пломб: у каждой пломбы свой счётчик", Uses(SealRegistry.All(here, mem), "пакет документов Тест новый"),
                    "1111101 КК | 01234567 | дог. 99999 | д. Тестовка, ул. Тестовая, д. 1 | 01.12.2026\n" +
                    "1111102 ВА | 01234567 | дог. 99999 | д. Тестовка, ул. Тестовая, д. 1 | 01.12.2026\n" +
                    "1111103 ВА | 01234567 | дог. 99999 | д. Тестовка, ул. Тестовая, д. 1 | 01.12.2026\n" +
                    "1111104 ИК | 01234567 | дог. 99999 | д. Тестовка, ул. Тестовая, д. 1 | 01.12.2026\n" +
                    "1111107 КК | 01234569 | дог. 99999 | д. Тестовка, ул. Тестовая, д. 1 | 01.12.2026\n" +
                    "1111108 ДСТП | 01234569 | дог. 99999 | д. Тестовка, ул. Тестовая, д. 1 | 01.12.2026");

                Console.WriteLine("--- снова открыть: строка в акте не правленая, по счётчикам");
                b.LoadSaved(file);
                Eq("открыт: пломбы третьего", pu.Cell(2, 12) + " | " + pu.Cell(2, 14), "1111107 | ДСТП 1111108");
                Dictionary<string, string> autos = (Dictionary<string, string>)F(b, "autos");
                Eq("строка в акте = собранной (не правлена)", autos["plomby"].Replace("\r\n", "\n") == b.V("plomby").Replace("\r\n", "\n") ? "да" : "нет", "да");

                Console.WriteLine("--- новый по образцу: номера пломб - заново");
                b.LoadSample(file);
                string left = "";
                for (int i = 0; i < pu.Count; i++) left += pu.Cell(i, 12) + pu.Cell(i, 13) + pu.Cell(i, 14);
                Eq("пломбы счётчиков", "«" + left + "»", "«»");
                Eq("строка в акте", "«" + b.V("plomby") + "»", "«»");
                Eq("типы счётчиков остались", pu.Cell(0, 1) + " / " + pu.Cell(2, 1), "СЕ 318 BY / СЕ 208 BY");
            } else if (step == 5) {
                Console.WriteLine("--- старый пакет (общие пломбы) - к первому счётчику");
                string dir = BsForm.DataFolder(here);
                Directory.CreateDirectory(dir);
                string file = Path.Combine(dir, "Тест старый.txt");
                string oldPlomby = "МЭСБ 1111111; ВА(63)-МЭСБ 1111112; ИК-МЭСБ 1111113; ТТ-МЭСБ 1111114, МЭСБ 1111115;";
                string[] lines = {
                    "# Данные пакета БС для программы «Оформление договора» (открыть заново, пломбы - в отчёт пломб)", "сохранён=01.12.2026 10:00",
                    "dog_nom=99999", "dog_data=01.02.2020", "abonent=ООО «Тестовая»", "obekt=Возведение мобильной базовой станции БС-0008",
                    "np_tip=д.", "np=Тестовка", "ulica_tip=ул.", "ulica=Старая", "dom=2", "adres_kr=д. Тестовка, ул. Старая, д. 2", "paket=Тест старый",
                    "pu=ЩУЭ|СЕ 318 BY|01234570|3х230/400|5(100)|000000,00|1|2026|-|-|1|6+2\\nЩУНИ|СЕ 318 BY|01234571|3х230/400|5(100)|000000,00|1|2026|-|-|1|6+2",
                    "moshn=ЩУЭ|20|-|24 ч/сут.|Без выходных", "plomba_marka=МЭСБ", "va_tok=63", "plomba_klemm=1111111", "plomba_vvod=1111112",
                    "plomby=" + oldPlomby, "data_akt=01.12.2026", "plomba_drugoe=ИК 1111113; ТТ 1111114, 1111115", "data=01.12.2026", "pu1_zav=01234570" };
                File.WriteAllText(file, string.Join("\r\n", lines) + "\r\n", new UTF8Encoding(true));
                string want = "1111111 КК | 01234570 | дог. 99999 | д. Тестовка, ул. Старая, д. 2 | 01.12.2026\n" +
                    "1111112 ВА | 01234570 | дог. 99999 | д. Тестовка, ул. Старая, д. 2 | 01.12.2026\n" +
                    "1111113 ИК | 01234570 | дог. 99999 | д. Тестовка, ул. Старая, д. 2 | 01.12.2026\n" +
                    "1111114 ТТ | 01234570 | дог. 99999 | д. Тестовка, ул. Старая, д. 2 | 01.12.2026\n" +
                    "1111115 ТТ | 01234570 | дог. 99999 | д. Тестовка, ул. Старая, д. 2 | 01.12.2026";
                Eq("отчёт пломб по старому пакету (как раньше: первый счётчик)", Uses(SealRegistry.All(here, mem), "пакет документов Тест старый"), want);
                b.LoadSaved(file);
                Eq("пломбы первого счётчика", pu.Cell(0, 12) + " | " + pu.Cell(0, 13) + " | " + pu.Cell(0, 14), "1111111 | 1111112 | ИК 1111113; ТТ 1111114, 1111115");
                Eq("у второго - нет", "«" + pu.Cell(1, 12) + pu.Cell(1, 13) + pu.Cell(1, 14) + "»", "«»");
                Eq("строка в акте - та же", b.V("plomby"), oldPlomby);
                Dictionary<string, string> autos = (Dictionary<string, string>)F(b, "autos");
                Eq("строка в акте не считается правленой", autos["plomby"] == b.V("plomby") ? "да" : "нет", "да");
                bool br;
                List<string> s = Sentences(Akt(b, here, "акт6"), out br);
                Eq("акт старого пакета", string.Join(" / ", s.ToArray()), "Клемная крышка прибора учета СЕ 318 BY № 01234570 опломбирована пломбой " + oldPlomby);
                b.SetV("va_tok", "40");
                Eq("ток ВА поменяли - строка пересобралась", b.V("plomby"), oldPlomby.Replace("ВА(63)", "ВА(40)"));
                b.SetV("va_tok", "63");
                string saved = b.Save(false, false);
                Eq("пересохранён", saved != null ? Path.GetFileName(saved) : "НЕТ", "Тест старый");
                Eq("общих ключей пломб больше нет", Keys(file), "нет");
                Eq("строка 1 в данных", DogovorForm.ReadData(file)["pu"].Replace("\r", "").Split('\n')[0],
                    "ЩУЭ|СЕ 318 BY|01234570|3х230/400|5(100)|000000,00|1|2026|-|-|1|6+2|1111111|1111112|ИК 1111113; ТТ 1111114, 1111115");
                Eq("отчёт пломб после пересохранения - то же, без повторов", Uses(SealRegistry.All(here, mem), "пакет документов Тест старый"), want);

                Console.WriteLine("--- без прибора учёта: строки о пломбе клеммной крышки в акте нет (и по счётчикам)");
                Type(pu, 1, 12, "1111116");
                Eq("пломбы и у второго - по счётчикам", b.V("plomby").Contains("\n") ? "да" : "нет", "да");
                b.SetV("bez_pu", "1");
                s = Sentences(Akt(b, here, "акт7"), out br);
                Eq("акт без ПУ: предложений о пломбах", s.Count.ToString(), "0");
                b.SetV("bez_pu", "");
                Console.WriteLine(bad == 0 ? "ВСЁ ОК" : "ОШИБОК: " + bad);
            } else { t.Stop(); Environment.Exit(0); }
        };
        t.Start();
        Application.Run(m);
    }
}
