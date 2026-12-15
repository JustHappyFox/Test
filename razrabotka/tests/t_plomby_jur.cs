// Проверка 15.12: справка юр - пломбы в строке своего счётчика (столбцы pu: 10 карточка, 11 КК, 12 ВА, 13 другие), общих полей пломб нет.
// В справке: один счётчик - строка пломб как раньше; несколько - по счётчикам с новой строки «ПУ № ...: ...» (без пломб - пропуск).
// Старая справка (общие plomba_vvod/plomba_klemm/plomba_drugoe) - пломбы к первому счётчику, сохраняется только по счётчикам.
// «Мои отчёты пломб» (SealRegistry.All): у каждой пломбы № своего счётчика, «дог. договор/карточка счётчика», адрес - точка учёта
// с цифрами или адрес справки. Повторный поиск по юр базе пломбы счётчиков сохраняет. «+» пломбы не копирует.
// Данные вымышленные (ООО «Тестовая», дог. 99999, д. Тестовка; юр база T_FTU - tests/gen_ftu.py). Аргументы: папка программы, png-префикс.
using System; using System.Windows.Forms; using System.Reflection; using System.IO; using System.Text; using System.Collections.Generic;
using System.Drawing;
public static class T {
    static BindingFlags BF = BindingFlags.NonPublic | BindingFlags.Instance | BindingFlags.Public;
    static object F(object o, string n) { FieldInfo fi = o.GetType().GetField(n, BF); return fi == null ? null : fi.GetValue(o); }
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
    static void Snap(string file) { Application.DoEvents(); try { System.Diagnostics.Process.Start("import", "-window root " + file).WaitForExit(); } catch { } }
    static Control CellCtl(RowList l, int row, int col) {
        System.Collections.IList rows = (System.Collections.IList)F(l, "rows");
        return ((Control[])F(rows[row], "Cells"))[col];
    }
    // пломбы в отчёте: «место | договор/карточка | счётчик | адрес» по номеру
    static string Use(List<SealRegistry.Use> us, string number, string source) {
        string r = "нет";
        int n = 0;
        foreach (SealRegistry.Use u in us) if (u.Number == number && u.Source == source) { r = u.Note + " | " + u.Ls + " | " + u.Meter + " | " + u.Address; n++; }
        return n > 1 ? "повтор " + n + ": " + r : r;
    }
    static int CountFrom(List<SealRegistry.Use> us, string source) { int n = 0; foreach (SealRegistry.Use u in us) if (u.Source == source) n++; return n; }
    static void Common(JurSpravkaForm s, string nab, string date, string adres) {
        s.SetV("kp", "99999"); s.SetV("nab", nab);
        s.SetV("abonent", "ООО «Тестовая»"); s.SetV("obekt", "«Тестовый объект»"); s.SetV("adres", adres);
        s.SetV("prichina", "Прошу исключить из расчётов следующие приборы учета");
        s.SetV("att", "");
        s.SetV("data_pu", date); s.SetV("data_podp", date);
    }
    static string DataFile(string here, string docx) { return Path.Combine(JurSpravkaForm.DataFolder(here), Path.GetFileNameWithoutExtension(docx) + ".txt"); }

    [STAThread] public static void Main(string[] a) {
        string here = a[0], png = a.Length > 1 ? a[1] : Path.Combine(here, "t");
        Istochnik.Save(true, "", Environment.GetEnvironmentVariable("T_FTU"), "");
        DocPreview.Open = delegate(string p) { };
        Application.EnableVisualStyles();
        StartMenu m = new StartMenu(here, "проверка");
        Memory mem = Memory.For(Path.Combine(here, "nastroiki.txt"));
        Timer t = new Timer(); t.Interval = 2000; int step = 0;
        t.Tick += delegate {
            step++;
            if (step == 1) { m.OpenJurSpravka(m, null, null); return; }
            JurSpravkaForm s = (JurSpravkaForm)F(m, "jspr");
            RowList pu = (RowList)F(s, "pu");
            if (step == 2) {
                Console.WriteLine("--- раздел: общих полей пломб нет, у строки счётчика - свои столбцы");
                Dictionary<string, Control> inp = (Dictionary<string, Control>)F(s, "inp");
                Eq("общие поля ВА/КК", inp.ContainsKey("plomba_vvod") || inp.ContainsKey("plomba_klemm") ? "есть" : "нет", "нет");
                Eq("панель «другие пломбы» на справку", F(s, "seals") == null ? "нет" : "есть", "нет");
                Eq("столбцов в строке ПУ", pu.Caps.Length.ToString(), "14");
                Eq("столбцы 10-13", string.Join(" | ", new string[] { pu.Caps[10], pu.Caps[11], pu.Caps[12], pu.Caps[13] }),
                    "Карт. | КК (пломба) | ВА (пломба) | Другие пломбы (ДСТП 123; ИК 456)");
                List<string> names = new List<string>();
                foreach (Card c in (List<Card>)F(s, "cards")) names.Add(c.Name);
                Eq("разделы", string.Join(", ", names.ToArray()), "Из юр базы, Абонент и объект, Причина и приложения, Приборы учёта, Дополнительно, Подписи и даты");

                Console.WriteLine("--- 4 счётчика, пломбы по счётчикам (третий без пломб, четвёртый без номера)");
                Common(s, "1", "01.12.2026", "д. Тестовка, ул. Тестовая, 1");
                pu.Value = "ЩУ офиса|СЕ 208 BY|01234567|230|5(60)|000000,00|1|2026|-|1||||\n" +
                    "электрозаправка д.Тестовка,ул.Новая,5|СЕ 318 BY|01234568|3х230/400|5(60)|000000,00|2|2026|-|1|2|1111104||ИК 1111105; ТТ 1111106\n" +
                    "ЩУ склада|СЕ 208 BY|01234569|230|5(60)|000000,00|3|2026|-|1||||\n" +
                    "ЩУ гаража|СЕ 208 BY||230|5(60)|000000,00|4|2026|-|1|||1111107|";
                // ввод руками в поля строки первого счётчика (как пользователь)
                FieldInfo dirty = s.GetType().GetField("dirty", BF);
                dirty.SetValue(s, false);
                CellCtl(pu, 0, 12).Text = "1111101";
                CellCtl(pu, 0, 11).Text = "1111102";
                CellCtl(pu, 0, 13).Text = "дстп 1111103";
                Eq("ввод в строку счётчика - справка изменена", ((bool)dirty.GetValue(s)) ? "да" : "нет", "да");
                Eq("пломбы первого счётчика", pu.Cell(0, 11) + " / " + pu.Cell(0, 12) + " / " + pu.Cell(0, 13), "1111102 / 1111101 / дстп 1111103");
                string want = "ПУ № 01234567: ВА № 1111101; КК № 1111102; ДСТП № 1111103\nПУ № 01234568: КК № 1111104; ИК № 1111105; ТТ № 1111106\nПУ 4: ВА № 1111107";
                Eq("текст пломб (несколько счётчиков)", s.SealsText(), want);
                string f = s.Save(false, false);
                string x = Text(f);
                Eq("в справке - по счётчикам с новой строки", x.Contains("Пломбы: " + want + ".") ? "есть" : "нет", "есть");
                Eq("счётчик без пломб пропущен", x.Contains("ПУ № 01234569") ? "есть" : "нет", "нет");
                Eq("в таблице счётчик без пломб есть", x.Contains("01234569") ? "есть" : "нет", "есть");
                Eq("карточка в справке не печатается (столбцов таблицы как раньше)", x.Contains("Карт") ? "есть" : "нет", "нет");
                string data = File.ReadAllText(DataFile(here, f), Encoding.UTF8);
                Eq("в файле данных общих пломб нет", data.Contains("plomba_vvod=") || data.Contains("plomba_klemm=") || data.Contains("plomba_drugoe=") ? "есть" : "нет", "нет");
                Eq("в файле данных - пломбы в строке счётчика", data.Contains("|01234568|") && data.Contains("|2|1111104||ИК 1111105; ТТ 1111106") ? "да" : "нет", "да");

                Console.WriteLine("--- «Мои отчёты пломб»: у каждой пломбы свой счётчик, карточка, адрес");
                List<SealRegistry.Use> us = SealRegistry.All(here, mem);
                string src = "справка юр " + Path.GetFileNameWithoutExtension(f);
                Eq("ВА 1-го", Use(us, "1111101", src), "ВА | дог. 99999/1 | 01234567 | д. Тестовка, ул. Тестовая, 1");
                Eq("КК 1-го", Use(us, "1111102", src), "КК | дог. 99999/1 | 01234567 | д. Тестовка, ул. Тестовая, 1");
                Eq("ДСТП 1-го", Use(us, "1111103", src), "ДСТП | дог. 99999/1 | 01234567 | д. Тестовка, ул. Тестовая, 1");
                Eq("КК 2-го (карточка 2, адрес из точки учёта)", Use(us, "1111104", src), "КК | дог. 99999/2 | 01234568 | электрозаправка д.Тестовка,ул.Новая,5");
                Eq("ИК 2-го", Use(us, "1111105", src), "ИК | дог. 99999/2 | 01234568 | электрозаправка д.Тестовка,ул.Новая,5");
                Eq("ТТ 2-го", Use(us, "1111106", src), "ТТ | дог. 99999/2 | 01234568 | электрозаправка д.Тестовка,ул.Новая,5");
                Eq("ВА 4-го (без номера)", Use(us, "1111107", src), "ВА | дог. 99999/1 |  | д. Тестовка, ул. Тестовая, 1");
                Eq("пломб из справки", CountFrom(us, src).ToString(), "7");
                return;
            }
            if (step == 3) {
                Console.WriteLine("--- один счётчик - строка пломб с номером ПУ");
                s.Clear();
                Common(s, "3", "03.12.2026", "д. Тестовка, ул. Тестовая, 3");
                pu.Value = "ЩУ|СЕ 208 BY|01234570|230|5(60)|000000,00|1|2026|-|1||2222202|2222201|ДСТП / 2222203";
                Eq("текст пломб (один счётчик)", s.SealsText(), "ПУ № 01234570: ВА № 2222201; КК № 2222202; ДСТП № 2222203");
                string x = Text(s.Save(false, false));
                Eq("в справке - с номером ПУ", x.Contains("Пломбы: ПУ № 01234570: ВА № 2222201; КК № 2222202; ДСТП № 2222203.") ? "есть" : "нет", "есть");
                Eq("«ПУ №» - один раз на строку пломб (две копии на листе)", (x.Split(new string[] { "ПУ №" }, StringSplitOptions.None).Length - 1).ToString(), (x.Split(new string[] { "Пломбы: " }, StringSplitOptions.None).Length - 1).ToString());
                Eq("без номера - как вписано (как раньше)", JurSpravkaForm.SealGroup("", "б/н", "4828778"), "КК б/н; № 4828778");
                // лишняя пустая строка («+») - счётчик всё равно один
                ((Button)F(pu, "add")).PerformClick();
                Eq("«+»: пломбы не копируются", pu.Cell(1, 10) + pu.Cell(1, 11) + pu.Cell(1, 12) + pu.Cell(1, 13), "");
                Eq("с пустой строкой - всё ещё один счётчик", s.SealsText(), "ПУ № 01234570: ВА № 2222201; КК № 2222202; ДСТП № 2222203");
                pu.Value = "ЩУ|СЕ 208 BY|01234570|230|5(60)|000000,00|1|2026|-|1||||";
                x = Text(s.Save(false, false));
                Eq("пломб нет - строки «Пломбы» нет", x.Contains("Пломбы") ? "есть" : "нет", "нет");
                return;
            }
            if (step == 4) {
                Console.WriteLine("--- старая справка (общие поля пломб) - к первому счётчику");
                string dir = JurSpravkaForm.DataFolder(here);
                Directory.CreateDirectory(dir);
                string name = "Дог 99999-5 исключение 02.12.2026", file = Path.Combine(dir, name + ".txt");
                string old = "# Данные справки юр для программы «Оформление договора»\r\nсохранён=02.12.2026 10:00\r\nkp=99999\r\nnab=5\r\nmeter=\r\n" +
                    "abonent=ООО «Тестовая»\r\nobekt=«Тестовый объект»\r\nadres=д. Тестовка, ул. Старая, 7\r\n" +
                    "prichina=Прошу исключить из расчётов следующие приборы учета\r\nplomba_vvod=3333301\r\nplomba_klemm=3333302\r\nsvoy=\r\n" +
                    "data_pu=02.12.2026\r\ndata_podp=02.12.2026\r\ndve=1\r\n" +
                    "pu=ЩУ офиса|СЕ 208 BY|01234571|230|5(60)|000000,00|1|2026|-|1\\nЩУ склада|СЕ 208 BY|01234572|230|5(60)|000000,00|1|2026|-|1\r\n" +
                    "att=\r\nplomba_drugoe=ДСТП 3333303; ИК | 3333304\r\n";
                File.WriteAllText(file, old, new UTF8Encoding(true));
                string src = "справка юр " + name;
                List<SealRegistry.Use> us = SealRegistry.All(here, mem);
                Eq("отчёт по старой справке: ВА", Use(us, "3333301", src), "ВА | дог. 99999/5 | 01234571 | д. Тестовка, ул. Старая, 7");
                Eq("отчёт по старой справке: ИК", Use(us, "3333304", src), "ИК | дог. 99999/5 | 01234571 | д. Тестовка, ул. Старая, 7");
                Eq("отчёт по старой справке: пломб", CountFrom(us, src).ToString(), "4");
                s.LoadSaved(file);
                Eq("открыта: 1-й счётчик - КК / ВА / другие", pu.Cell(0, 11) + " / " + pu.Cell(0, 12) + " / " + pu.Cell(0, 13), "3333302 / 3333301 / ДСТП 3333303; ИК 3333304");
                Eq("открыта: 2-й счётчик без пломб", pu.Cell(1, 11) + pu.Cell(1, 12) + pu.Cell(1, 13), "");
                Eq("открыта: текст пломб", s.SealsText(), "ПУ № 01234571: ВА № 3333301; КК № 3333302; ДСТП № 3333303; ИК № 3333304");
                string f = s.Save(false, false);
                Eq("пересохранена под тем же именем", Path.GetFileNameWithoutExtension(f), name);
                string data = File.ReadAllText(file, Encoding.UTF8);
                Eq("пересохранена: общих пломб нет", data.Contains("plomba_vvod=") || data.Contains("plomba_klemm=") || data.Contains("plomba_drugoe=") ? "есть" : "нет", "нет");
                Eq("пересохранена: пломбы в строке 1-го счётчика", data.Contains("|01234571|230|5(60)|000000,00|1|2026|-|1||3333302|3333301|ДСТП 3333303; ИК 3333304") ? "да" : "нет", "да");
                us = SealRegistry.All(here, mem);
                Eq("отчёт после пересохранения: ВА", Use(us, "3333301", src), "ВА | дог. 99999/5 | 01234571 | д. Тестовка, ул. Старая, 7");
                Eq("отчёт после пересохранения: ИК", Use(us, "3333304", src), "ИК | дог. 99999/5 | 01234571 | д. Тестовка, ул. Старая, 7");
                Eq("отчёт после пересохранения: пломб (без повторов)", CountFrom(us, src).ToString(), "4");
                return;
            }
            if (step == 5) {
                Console.WriteLine("--- повторный поиск по юр базе: пломбы остаются у своих счётчиков");
                s.Clear();
                s.SetV("kp", "11118"); s.SetV("nab", "26"); s.ByCard();
                Eq("счётчиков из юр базы", pu.Count.ToString(), "7");
                Eq("карточка в строке счётчика", pu.Cell(3, 10), "26");
                pu.SetCell(2, 11, "4444401"); pu.SetCell(2, 13, "ДСТП 4444402"); pu.SetCell(0, 12, "4444403");
                s.ByCard();
                int k = -1;
                for (int i = 0; i < pu.Count; i++) if (pu.Cell(i, 2) == "80504002") k = i;
                Eq("после повторного поиска: пломбы 80504002", k < 0 ? "нет строки" : pu.Cell(k, 11) + " / " + pu.Cell(k, 12) + " / " + pu.Cell(k, 13), "4444401 /  / ДСТП 4444402");
                Eq("после повторного поиска: пломбы 80504000", pu.Cell(0, 2) + ": " + pu.Cell(0, 12), "80504000: 4444403");
                Eq("пломбы не размножились", (pu.Cell(1, 11) + pu.Cell(1, 12) + pu.Cell(1, 13) + pu.Cell(3, 11) + pu.Cell(3, 12) + pu.Cell(3, 13)), "");
                s.SetV("meter", "80504002"); s.ByMeter();
                Eq("по № счётчика: строка с пломбами", pu.Count + " | " + pu.Cell(0, 2) + " | " + pu.Cell(0, 10) + " | " + pu.Cell(0, 11) + " | " + pu.Cell(0, 13), "1 | 80504002 | 26 | 4444401 | ДСТП 4444402");
                string fnd = ((Label)F(s, "found")).Text;
                Eq("сказано, что пломбы другого счётчика сняты", fnd.Contains("сняты (№ 80504000)") ? "да" : "нет: " + fnd, "да");
                ((Button)F(pu, "add")).PerformClick();
                Eq("«+»: новая строка без пломб и номера", pu.Count + " | " + pu.Cell(1, 2) + pu.Cell(1, 11) + pu.Cell(1, 12) + pu.Cell(1, 13), "2 | ");
                // для экрана: две строки с пломбами, раздел «Приборы учёта» наверху
                pu.SetCell(1, 0, "ЩУ склада"); pu.SetCell(1, 1, "СЕ 208 BY"); pu.SetCell(1, 2, "01234567"); pu.SetCell(1, 10, "27");
                pu.SetCell(1, 11, "1111102"); pu.SetCell(1, 12, "1111101"); pu.SetCell(1, 13, "ДСТП 1111103; ИК 1111105");
                Panel content = (Panel)F(s, "content");
                foreach (Card c in (List<Card>)F(s, "cards"))
                    if (c.Name == "Приборы учёта") content.AutoScrollPosition = new Point(0, Math.Max(0, c.Panel.Top - content.AutoScrollPosition.Y - 4));
                return;
            }
            if (step == 6) {
                Snap(png + "_pu.png");
                Console.WriteLine("   экран: " + png + "_pu.png (" + Screen.PrimaryScreen.Bounds.Width + "x" + Screen.PrimaryScreen.Bounds.Height + ")");
                s.Clear();
                Console.WriteLine(bad == 0 ? "ВСЁ ОК" : "ОШИБОК: " + bad);
                t.Stop(); Environment.Exit(0);
            }
        };
        t.Start(); Application.Run(m);
    }
}
