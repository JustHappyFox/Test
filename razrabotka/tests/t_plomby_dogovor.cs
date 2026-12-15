// Проверка 15.12: пломбы - в разделе каждого счётчика (договор: счётчик 1 и 2; справка быт: каждый прибор учёта), общей графы
// пломб нет. Документ: один счётчик - пломбы как раньше; несколько - по счётчикам «ПУ № <зав. номер>: ...». Справка из договора -
// пломбы тем же счётчикам. Данные прежних версий (общие plomba_*) - у счётчика 1. Журнал пломб (SealRegistry.All) - у каждой
// пломбы номер, лицевой и адрес своего счётчика; справка из договора повтором не считается. Данные вымышленные.
// Запуск: SCREEN=1024x560 runtest.sh dogovor t_plomby_dogovor.cs <папка> <png> 60 (скриншоты окон делает сам тест: png-префикс - a[1])
using System; using System.Windows.Forms; using System.Reflection; using System.IO; using System.Text; using System.Collections.Generic; using System.Diagnostics;
public static class T {
    static BindingFlags BF = BindingFlags.NonPublic | BindingFlags.Instance | BindingFlags.Public;
    static object F(object o, string n) { return o.GetType().GetField(n, BF).GetValue(o); }
    static int bad = 0;
    static void Eq(string what, string got, string want) {
        bool ok = got == want; if (!ok) bad++;
        Console.WriteLine((ok ? "ОК   " : "ОШИБКА ") + what + ": «" + (got ?? "null").Replace("\n", "⏎") + "»" + (ok ? "" : " (ждали «" + (want ?? "null").Replace("\n", "⏎") + "»)"));
    }
    static string Text(string docx) {
        foreach (ZipEntry e in Zip.Read(docx)) if (e.Name == "word/document.xml")
            return System.Text.RegularExpressions.Regex.Replace(System.Text.RegularExpressions.Regex.Replace(Encoding.UTF8.GetString(e.GetData()).Replace("</w:p>", "\n"), "<w:br\\s*/>", "\n"), "<[^>]+>", "");
        return "";
    }
    // пломба в журнале: «место | лицевой | № счётчика | адрес» по источнику (договор - имя файла, справка - «справка ...»)
    static string Use(List<SealRegistry.Use> us, string number, string sourceStart) {
        string r = "";
        int n = 0;
        foreach (SealRegistry.Use u in us) if (u.Number == number && u.Source.StartsWith(sourceStart)) { n++; r = u.Note + " | " + u.Ls + " | " + u.Meter + " | " + u.Address; }
        return n > 1 ? "в журнале " + n + " раза" : n == 0 ? "нет" : r;
    }
    static void Shot(string png) { Process.Start("import", "-window root " + png).WaitForExit(); Console.WriteLine("   скриншот " + png); }
    static void Write(string file, string[] lines) {
        Directory.CreateDirectory(Path.GetDirectoryName(file));
        File.WriteAllText(file, string.Join("\r\n", lines) + "\r\n", new UTF8Encoding(true));
    }
    [STAThread] public static void Main(string[] a) {
        string here = a[0], png = a.Length > 1 ? a[1] : Path.Combine(here, "shot");
        DocPreview.Open = delegate(string p) { };
        Application.EnableVisualStyles();
        StartMenu m = new StartMenu(here, "проверка");
        Memory mem = Memory.For(Path.Combine(here, "nastroiki.txt"));
        string dogData = Path.Combine(DogovorForm.Folder(here, mem), "данные"), sprData = SpravkaForm.DataFolder(here);
        string dogName = "";
        Timer t = new Timer(); t.Interval = 2500; int step = 0;
        t.Tick += delegate {
            step++;
            try {
            if (step == 1) { m.OpenDogovor(); return; }
            DogovorForm d = m.Dogovor;
            if (step == 2) {
                Console.WriteLine("--- договор: пломбы в разделе счётчика, общей графы нет");
                Dictionary<string, Control> inp = (Dictionary<string, Control>)F(d, "inp");
                Eq("общих полей пломб нет", (inp.ContainsKey("plomba_vvod") || inp.ContainsKey("plomba_klemm") || inp.ContainsKey("plomba_drugoe")) ? "есть" : "нет", "нет");
                Eq("поля пломб у счётчиков", (inp["pu1_plomba_vvod"] is TextBox) + " " + (inp["pu2_plomba_klemm"] is TextBox) + " " + (inp["pu1_plomba_drugoe"] is Seals) + " " + (inp["pu2_plomba_drugoe"] is Seals), "True True True True");
                Card meterCard = null; bool oldCard = false, eqCard = false;
                foreach (Card c in (List<Card>)F(d, "cards")) { if (c.Name == "Счётчики") meterCard = c; if (c.Name == "Пломбы и оборудование") oldCard = true; if (c.Name == "Оборудование") eqCard = true; }
                Eq("раздел «Пломбы и оборудование» -> «Оборудование»", oldCard + " " + eqCard, "False True");
                Eq("пломбы счётчика 2 - внутри рамки счётчика 2", inp["pu2_plomba_drugoe"].Parent == F(d, "meter2") ? "да" : "нет", "да");
                Dictionary<string, Card> cardOf = (Dictionary<string, Card>)F(d, "cardOf");
                Eq("пломбы - раздел «Счётчики»", cardOf["pu1_plomba_vvod"] == meterCard && cardOf["pu2_plomba_drugoe"] == meterCard ? "да" : "нет", "да");
                foreach (string[] x in new string[][] {
                    new string[] { "ls", "099000001" }, new string[] { "fio", "Тестов Тест Тестович" }, new string[] { "np", "Тестовка" }, new string[] { "ulica", "Лесная" },
                    new string[] { "dom", "1" }, new string[] { "moshn", "10" }, new string[] { "pu1_zav", "01234567" }, new string[] { "pu1_tip", "CE 208 BY S7.846.2.OR1" },
                    new string[] { "pu2_zav", "01234568" }, new string[] { "pu2_tip", "CE 208 BY S7.846.2.OR1" }, new string[] { "ls_pu2", "099000028" } })
                    d.SetV(x[0], x[1]);
                Console.WriteLine("--- один счётчик: в договоре как раньше");
                Dictionary<string, string> v = d.Compose();
                Eq("пусто - прочерки", v["ПЛОМБА_ВВОД"] + "|" + v["ПЛОМБА_КЛЕММ"] + "|" + v["ПЛОМБА_ДРУГОЕ"], "----------------|----------------|----------------");
                d.SetV("pu1_plomba_vvod", "45678801"); d.SetV("pu1_plomba_klemm", "45678802"); d.SetV("pu1_plomba_drugoe", "ДСТП 45678803");
                d.SetV("pu2_plomba_klemm", "45678804"); d.SetV("pu2_plomba_drugoe", "ИК 45678805");
                Eq("пломбы ДСТП в поле", d.V("pu1_plomba_drugoe") + " / " + d.V("pu2_plomba_drugoe"), "ДСТП 45678803 / ИК 45678805");
                v = d.Compose();
                Eq("ВА", v["ПЛОМБА_ВВОД"], "45678801");
                Eq("КК (пломба счётчика 2 при одном счётчике не идёт)", v["ПЛОМБА_КЛЕММ"], "45678802");
                Eq("другие", v["ПЛОМБА_ДРУГОЕ"], "ДСТП 45678803");
                Console.WriteLine("--- два счётчика: по счётчикам");
                d.SetV("schetchikov", "2 счётчика");
                v = d.Compose();
                Eq("ВА (только у счётчика 1)", v["ПЛОМБА_ВВОД"], "ПУ № 01234567: 45678801");
                Eq("КК", v["ПЛОМБА_КЛЕММ"], "ПУ № 01234567: 45678802\nПУ № 01234568: 45678804");
                Eq("другие", v["ПЛОМБА_ДРУГОЕ"], "ПУ № 01234567: ДСТП 45678803\nПУ № 01234568: ИК 45678805");
                d.SetV("pu1_plomba_vvod", "");
                Eq("ни у одного нет ВА - прочерк", d.Compose()["ПЛОМБА_ВВОД"], "----------------");
                d.SetV("pu2_zav", "");
                Eq("нет заводского номера - «ПУ 2:»", d.Compose()["ПЛОМБА_КЛЕММ"], "ПУ № 01234567: 45678802\nПУ 2: 45678804");
                d.SetV("pu2_zav", "01234568"); d.SetV("pu1_plomba_vvod", "45678801");
                string f = d.Create(false, false);
                Eq("договор сохранён", f != null ? "да" : "нет", "да");
                if (f == null) { t.Stop(); Environment.Exit(1); }
                dogName = Path.GetFileNameWithoutExtension(f);
                string x2 = Text(f);
                Eq("в договоре: КК по счётчикам", x2.Contains("ПУ № 01234567: 45678802\nПУ № 01234568: 45678804") ? "есть" : "нет", "есть");
                Eq("в договоре: другие по счётчикам", x2.Contains("ПУ № 01234567: ДСТП 45678803\nПУ № 01234568: ИК 45678805") ? "есть" : "нет", "есть");
                Dictionary<string, string> saved = DogovorForm.ReadData(Path.Combine(dogData, dogName + ".txt"));
                Eq("в данных договора общих пломб нет", saved.ContainsKey("plomba_vvod") || saved.ContainsKey("plomba_klemm") || saved.ContainsKey("plomba_drugoe") ? "есть" : "нет", "нет");
                Eq("в данных - по счётчикам", saved["pu1_plomba_vvod"] + " | " + saved["pu2_plomba_klemm"] + " | " + saved["pu2_plomba_drugoe"], "45678801 | 45678804 | ИК 45678805");
                d.Reveal("pu1_plomba_vvod");
                return;
            }
            if (step == 3) {
                Shot(png + "_dogovor.png");
                Console.WriteLine("--- журнал пломб: договор с двумя счётчиками");
                List<SealRegistry.Use> us = SealRegistry.All(here, mem);
                Eq("ВА счётчика 1", Use(us, "45678801", dogName), "ВА | 099000001 | 01234567 | д. Тестовка, ул. Лесная, д.1");
                Eq("ДСТП счётчика 1", Use(us, "45678803", dogName), "ДСТП | 099000001 | 01234567 | д. Тестовка, ул. Лесная, д.1");
                Eq("КК счётчика 2 - его номер и свой лицевой", Use(us, "45678804", dogName), "КК | 099000028 | 01234568 | д. Тестовка, ул. Лесная, д.1");
                Eq("ИК счётчика 2", Use(us, "45678805", dogName), "ИК | 099000028 | 01234568 | д. Тестовка, ул. Лесная, д.1");
                d.SetV("schetchikov", "1 счётчик");
                Console.WriteLine("--- один счётчик: пломбы счётчика 2 в журнал не идут");
                MethodInfo save = d.GetType().GetMethod("SaveData", BF);
                string tmpDir = Path.Combine(here, "проверка-один");
                Directory.CreateDirectory(tmpDir);
                save.Invoke(d, new object[] { Path.Combine(tmpDir, "один.txt") });
                List<SealRegistry.Use> one = SealRegistry.FromContracts(tmpDir);
                Eq("пломб в журнале при одном счётчике", one.Count.ToString(), "3");
                Directory.Delete(tmpDir, true);
                d.SetV("schetchikov", "2 счётчика");
                d.MakeSpravka();
                return;
            }
            SpravkaForm s = (SpravkaForm)F(m, "spr");
            if (step == 4) {
                Console.WriteLine("--- справка из договора: пломбы - тем же приборам учёта");
                Eq("ПУ 1: ВА / КК / другие", s.V("pu1_plomba_vvod") + " / " + s.V("pu1_plomba_klemm") + " / " + s.V("pu1_plomba_drugoe"), "45678801 / 45678802 / ДСТП 45678803");
                Eq("ПУ 2: ВА / КК / другие", s.V("pu2_plomba_vvod") + " / " + s.V("pu2_plomba_klemm") + " / " + s.V("pu2_plomba_drugoe"), " / 45678804 / ИК 45678805");
                Eq("лицевой ПУ 2 - свой", s.V("pu2_ls"), "099000028");
                Eq("строка пломб по ПУ", s.SealsText(), "\nПУ № 01234567: ВА № 45678801; КК № 45678802; ДСТП № 45678803\nПУ № 01234568: КК № 45678804; ИК № 45678805");
                string sf = s.Save(false, false);
                Eq("справка сохранена", sf != null ? "да" : "нет", "да");
                string x = Text(sf);
                Eq("в справке пломбы по ПУ", x.Contains("Пломбы: \nПУ № 01234567: ВА № 45678801; КК № 45678802; ДСТП № 45678803\nПУ № 01234568: КК № 45678804; ИК № 45678805.") ? "есть" : "нет: " + Around(x, "Пломбы"), "есть");
                string sprName = "справка " + Path.GetFileNameWithoutExtension(sf);
                List<SealRegistry.Use> us = SealRegistry.All(here, mem);
                Eq("справка: КК ПУ 2 - тот же лицевой и счётчик, что в договоре", Use(us, "45678804", sprName), "КК | 099000028 | 01234568 | д. Тестовка, ул. Лесная, д. 1");
                Eq("справка: ВА ПУ 1", Use(us, "45678801", sprName), "ВА | 099000001 | 01234567 | д. Тестовка, ул. Лесная, д. 1");
                SealBatch b = new SealBatch(); b.First = "45678801"; b.Count = 100;
                List<SealRow> rows = SealRegistry.Rows(b, us);
                string conf = "";
                foreach (SealRow r in rows) if (r.Conflict.Length > 0) conf += r.Number + " ";
                Eq("справка из договора - не повтор (оранжевых нет)", conf, "");
                Eq("строка партии 45678804: источник - договор, счётчик 2, его лицевой", rows[3].Source + " | " + rows[3].Auto[3] + " | " + rows[3].Auto[2], dogName + " | 01234568 | 099000028");
                Eq("строка партии 45678801: счётчик 1", rows[0].Auto[3] + " | " + rows[0].Auto[2], "01234567 | 099000001");

                Console.WriteLine("--- справка быт: пломбы у каждого прибора учёта");
                s.Clear();
                Eq("новая справка - пломбы пустые", s.V("pu1_plomba_vvod") + s.V("pu1_plomba_drugoe"), "");
                bool sprCard = false;
                foreach (Card c in (List<Card>)F(s, "cards")) if (c.Name == "Пломбы") sprCard = true;
                Eq("общего раздела «Пломбы» нет", sprCard ? "есть" : "нет", "нет");
                Eq("поля пломб ПУ 1", (s.Field("pu1_plomba_vvod") is TextBox) + " " + (s.Field("pu1_plomba_klemm") is TextBox) + " " + (s.Field("pu1_plomba_drugoe") is Seals), "True True True");
                foreach (string[] y in new string[][] {
                    new string[] { "pu1_ls", "099000011" }, new string[] { "pu1_fio", "Тестова Тест Тестовна" }, new string[] { "pu1_adres", "д. Тестовка, ул. Лесная, д. 11" },
                    new string[] { "pu1_tip", "CE 208 BY S7.846.2.OR1" }, new string[] { "pu1_zav", "01234569" }, new string[] { "pu1_pokaz", "00001234" }, new string[] { "pu1_pov", "2025-2" },
                    new string[] { "pu1_plomba_vvod", "45678811" }, new string[] { "pu1_plomba_drugoe", "ДСТП 45678812" }, new string[] { "on_plomby", "1" } })
                    s.SetV(y[0], y[1]);
                Eq("один ПУ - с номером ПУ", s.SealsText(), "ПУ № 01234569: ВА № 45678811; ДСТП № 45678812");
                Eq("один ПУ - поле «ПЛОМБЫ»", s.Compose()["ПЛОМБЫ"], "ПУ № 01234569: ВА № 45678811; ДСТП № 45678812");
                s.AddMeter();
                Eq("«+» - новый ПУ без пломб", s.V("pu2_plomba_vvod") + s.V("pu2_plomba_klemm") + s.V("pu2_plomba_drugoe"), "");
                s.SetV("pu2_plomba_klemm", "45678813");
                Eq("два ПУ, у второго нет номера", s.SealsText(), "\nПУ № 01234569: ВА № 45678811; ДСТП № 45678812\nПУ 2: КК № 45678813");
                foreach (string[] y in new string[][] {
                    new string[] { "pu2_ls", "099000012" }, new string[] { "pu2_fio", "Тестов Тест Тестович" }, new string[] { "pu2_adres", "д. Тестовка, ул. Лесная, д. 12" },
                    new string[] { "pu2_tip", "CE 208 BY S7.846.2.OR1" }, new string[] { "pu2_zav", "01234570" }, new string[] { "pu2_pokaz", "00004321" }, new string[] { "pu2_pov", "2025-3" } })
                    s.SetV(y[0], y[1]);
                s.AddMeter();
                s.CopyPrevious(3);
                Eq("«Взять общие предыдущего» - лицевой взят, пломбы нет", s.V("pu3_ls") + " | " + s.V("pu3_plomba_klemm") + s.V("pu3_plomba_vvod") + s.V("pu3_plomba_drugoe"), "099000012 | ");
                s.SetV("pu3_zav", "01234575");
                Eq("три ПУ, у третьего пломб нет - пропущен", s.SealsText(), "\nПУ № 01234569: ВА № 45678811; ДСТП № 45678812\nПУ № 01234570: КК № 45678813");
                s.SetV("on_plomby", "");
                Eq("галочка «Пломбы» снята - строки нет", s.Compose()["ПЛОМБЫ"] == DocxTemplate.Drop ? "нет" : "есть", "нет");
                s.SetV("on_plomby", "1");
                string sf2 = s.Save(false, false);
                string sprName2 = "справка " + Path.GetFileNameWithoutExtension(sf2);
                x = Text(sf2);
                Eq("в справке пломбы ПУ 1 и ПУ 2", x.Contains("Пломбы: \nПУ № 01234569: ВА № 45678811; ДСТП № 45678812\nПУ № 01234570: КК № 45678813.") ? "есть" : "нет: " + Around(x, "Пломбы"), "есть");
                Dictionary<string, string> sd = DogovorForm.ReadData(Path.Combine(sprData, Path.GetFileNameWithoutExtension(sf2) + ".txt"));
                Eq("в данных справки общих пломб нет", sd.ContainsKey("plomba_vvod") || sd.ContainsKey("plomba_klemm") || sd.ContainsKey("plomba_drugoe") ? "есть" : "нет", "нет");
                us = SealRegistry.All(here, mem);
                Eq("журнал: ВА ПУ 1 - его лицевой, номер, адрес", Use(us, "45678811", sprName2), "ВА | 099000011 | 01234569 | д. Тестовка, ул. Лесная, д. 11");
                Eq("журнал: ДСТП ПУ 1", Use(us, "45678812", sprName2), "ДСТП | 099000011 | 01234569 | д. Тестовка, ул. Лесная, д. 11");
                Eq("журнал: КК ПУ 2 - его лицевой, номер, адрес", Use(us, "45678813", sprName2), "КК | 099000012 | 01234570 | д. Тестовка, ул. Лесная, д. 12");
                s.LoadSaved(Path.Combine(sprData, Path.GetFileNameWithoutExtension(sf2) + ".txt"));
                Eq("открыта сохранённая: пломбы по ПУ", s.V("pu1_plomba_vvod") + " / " + s.V("pu1_plomba_drugoe") + " / " + s.V("pu2_plomba_klemm") + " / " + s.V("pu3_plomba_klemm"), "45678811 / ДСТП 45678812 / 45678813 / ");

                Console.WriteLine("--- данные прежних версий: общие пломбы - у счётчика 1");
                string oldDog = Path.Combine(dogData, "5002099000021 Старов С.С..txt");
                Write(oldDog, new string[] { "# Данные договора для программы «Оформление договора»", "сохранён=10.12.2026 10:00", "data=10.12.2026",
                    "ls=5002099000021", "ls_pre=5002", "fio=Старов Старый Старович", "np_tip=д.", "np=Тестовка", "ulica_tip=ул.", "ulica=Лесная", "dom=21",
                    "adres=д. Тестовка, ул. Лесная, д. 21 (Тестовский с/с)", "schetchikov=2 счётчика", "pu1_zav=01234571", "pu1_tip=CE 208 BY S7.846.2.OR1",
                    "pu2_zav=01234572", "pu2_tip=CE 208 BY S7.846.2.OR1", "ls_pu2=", "plomba_vvod=45678821", "plomba_klemm=45678822", "plomba_drugoe=ДСТП 45678823", "pu1_plomba_gp=Знак поверки" });
                string oldSpr = Path.Combine(sprData, "099000031 Старова С.С..txt");
                Write(oldSpr, new string[] { "# Данные справки для программы «Оформление договора» (открыть заново, пломбы - в отчёт пломб)", "сохранена=11.12.2026 10:00",
                    "номер=", "data=11.12.2026", "plomba_vvod=45678831", "plomba_klemm=", "plomba_drugoe=ИК 45678832", "on_plomby=1", "pu_n=2",
                    "pu1_fio=Старова Старая Старовна", "pu1_ls=099000031", "pu1_adres=д. Тестовка, ул. Лесная, д. 31", "pu1_zav=01234573", "pu1_tip=CE 208 BY S7.846.2.OR1",
                    "pu2_fio=Старова Старая Старовна", "pu2_ls=099000032", "pu2_adres=д. Тестовка, ул. Лесная, д. 32", "pu2_zav=01234574", "pu2_tip=CE 208 BY S7.846.2.OR1",
                    "ls=099000031", "fio=Старова Старая Старовна", "adres=д. Тестовка, ул. Лесная, д. 31" });
                us = SealRegistry.All(here, mem);
                string od = Path.GetFileNameWithoutExtension(oldDog), os = "справка " + Path.GetFileNameWithoutExtension(oldSpr);
                Eq("старый договор: ВА - счётчик 1", Use(us, "45678821", od), "ВА | 099000021 | 01234571 | д. Тестовка, ул. Лесная, д. 21");
                Eq("старый договор: КК - счётчик 1", Use(us, "45678822", od), "КК | 099000021 | 01234571 | д. Тестовка, ул. Лесная, д. 21");
                Eq("старый договор: ДСТП - счётчик 1", Use(us, "45678823", od), "ДСТП | 099000021 | 01234571 | д. Тестовка, ул. Лесная, д. 21");
                Eq("старая справка: ВА - ПУ 1", Use(us, "45678831", os), "ВА | 099000031 | 01234573 | д. Тестовка, ул. Лесная, д. 31");
                Eq("старая справка: ИК - ПУ 1", Use(us, "45678832", os), "ИК | 099000031 | 01234573 | д. Тестовка, ул. Лесная, д. 31");
                s.LoadSaved(oldSpr);
                Eq("старая справка открыта: пломбы у ПУ 1, у ПУ 2 нет", s.V("pu1_plomba_vvod") + " / " + s.V("pu1_plomba_drugoe") + " / " + s.V("pu2_plomba_vvod") + s.V("pu2_plomba_drugoe"), "45678831 / ИК 45678832 / ");
                Eq("старая справка - один ПУ с пломбами: строка по ПУ", s.SealsText(), "\nПУ № 01234573: ВА № 45678831; ИК № 45678832");
                // сохранить заново (тот же файл): только по приборам учёта, в журнале - без повтора
                MethodInfo ssave = s.GetType().GetMethod("SaveData", BF);
                ssave.Invoke(s, new object[] { Path.GetFileNameWithoutExtension(oldSpr), "" });
                sd = DogovorForm.ReadData(oldSpr);
                Eq("пересохранённая справка: общих пломб нет, у ПУ 1 есть", (sd.ContainsKey("plomba_vvod") ? "общие есть" : "общих нет") + " | " + sd["pu1_plomba_vvod"] + " | " + sd["pu1_plomba_drugoe"], "общих нет | 45678831 | ИК 45678832");
                us = SealRegistry.All(here, mem);
                Eq("пересохранённая справка в журнале - один раз", Use(us, "45678831", os), "ВА | 099000031 | 01234573 | д. Тестовка, ул. Лесная, д. 31");
                s.Clear();
                s.FromContract(DogovorForm.ReadData(oldDog));
                Eq("справка из старого договора: пломбы - ПУ 1", s.V("pu1_plomba_vvod") + " / " + s.V("pu1_plomba_klemm") + " / " + s.V("pu1_plomba_drugoe") + " / " + s.V("pu2_plomba_vvod") + s.V("pu2_plomba_klemm"), "45678821 / 45678822 / ДСТП 45678823 / ");
                d.LoadFile(oldDog);
                Eq("старый договор открыт: пломбы у счётчика 1", d.V("pu1_plomba_vvod") + " / " + d.V("pu1_plomba_klemm") + " / " + d.V("pu1_plomba_drugoe"), "45678821 / 45678822 / ДСТП 45678823");
                Eq("у счётчика 2 пломб нет", d.V("pu2_plomba_vvod") + d.V("pu2_plomba_klemm") + d.V("pu2_plomba_drugoe"), "");
                Eq("в документе - по счётчикам (два счётчика)", d.Compose()["ПЛОМБА_ВВОД"], "ПУ № 01234571: 45678821");
                MethodInfo save = d.GetType().GetMethod("SaveData", BF);
                save.Invoke(d, new object[] { oldDog });
                Dictionary<string, string> dd = DogovorForm.ReadData(oldDog);
                Eq("пересохранённый договор: общих пломб нет", dd.ContainsKey("plomba_vvod") || dd.ContainsKey("plomba_klemm") || dd.ContainsKey("plomba_drugoe") ? "есть" : "нет", "нет");
                Eq("пересохранённый договор: у счётчика 1", dd["pu1_plomba_vvod"] + " | " + dd["pu1_plomba_drugoe"], "45678821 | ДСТП 45678823");
                us = SealRegistry.All(here, mem);
                Eq("пересохранённый договор в журнале - один раз, счётчик 1", Use(us, "45678821", od), "ВА | 099000021 | 01234571 | д. Тестовка, ул. Лесная, д. 21");

                // для скриншота: справка с двумя ПУ, пломбы ПУ 1 и начало ПУ 2
                s.LoadSaved(Path.Combine(sprData, Path.GetFileNameWithoutExtension(sf2) + ".txt"));
                s.SetV("pu2_plomba_drugoe", "ДСТП 45678814; ИК 45678815");
                ((Panel)F(s, "content")).ScrollControlIntoView(s.Field("pu2_plomba_drugoe"));
                return;
            }
            if (step == 5) {
                Shot(png + "_spravka.png");
                Console.WriteLine(bad == 0 ? "ВСЁ ОК" : "ОШИБОК: " + bad);
                t.Stop(); Environment.Exit(0);
            }
            } catch (Exception ex) { Console.WriteLine("ИСКЛЮЧЕНИЕ: " + ex); bad++; Console.WriteLine("ОШИБОК: " + bad); t.Stop(); Environment.Exit(1); }
        };
        t.Start(); Application.Run(m);
    }
    static string Around(string x, string what) {
        int i = x.IndexOf(what);
        return i < 0 ? "(нет «" + what + "»)" : x.Substring(i, Math.Min(160, x.Length - i)).Replace("\n", "⏎");
    }
}
