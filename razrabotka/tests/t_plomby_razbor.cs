// Проверка 15.12 (после разбора переделки пломб по счётчикам): свободный ввод «Другие пломбы» («ДСТП 1, ИК 2», «ИК-1»),
// адрес пломбы справки юр (точка учёта - адресом, только если в ней адрес), та же пломба на том же счётчике - не повтор,
// лицевой ПУ справки - свой (пустой - пустой, не первого ПУ), перевод строки \r в строке ПУ после открытия файла.
// Данные вымышленные. Аргументы: папка программы, png-префикс.
using System; using System.Windows.Forms; using System.IO; using System.Text; using System.Collections.Generic;
public static class T {
    static int bad = 0;
    static void Eq(string what, string got, string want) {
        bool ok = got == want; if (!ok) bad++;
        Console.WriteLine((ok ? "ОК   " : "ОШИБКА ") + what + ": «" + got + "»" + (ok ? "" : " (ждали «" + want + "»)"));
    }
    static string P(string v) {
        List<string> r = new List<string>();
        foreach (string[] s in Seals.Parse(v)) r.Add(s[0] + "=" + s[1]);
        return string.Join(" / ", r.ToArray());
    }
    static SealRegistry.Use U(string n, string ls, string meter, string src, bool spr) {
        SealRegistry.Use u = new SealRegistry.Use();
        u.Number = n; u.Ls = ls; u.Meter = meter; u.Source = src; u.Spravka = spr; u.Note = "КК"; u.Date = "15.12.2026"; u.Address = "д. Тестовка";
        return u;
    }
    static string Find(List<SealRegistry.Use> us, string n) {
        string r = "нет";
        foreach (SealRegistry.Use u in us) if (u.Number == n) r = u.Note + " | " + u.Ls + " | " + u.Meter + " | " + u.Address;
        return r;
    }
    [STAThread] public static void Main(string[] a) {
        Console.WriteLine("--- свободный ввод «Другие пломбы»");
        Eq("через запятую", P("ДСТП 1111103, ИК 1111105"), "ДСТП=1111103 / ИК=1111105");
        Eq("через пробел", P("ДСТП 1111103 ИК 1111105"), "ДСТП=1111103 / ИК=1111105");
        Eq("место слитно с номером", P("ИК-1111105; ДСТП1111106; ТТ:1111107"), "ИК=1111105 / ДСТП=1111106 / ТТ=1111107");
        Eq("с маркировкой", P("ИК-МЭСБ 4948096"), "ИК=МЭСБ 4948096");
        Eq("номера одного места через запятую", P("ТТ 2222201, 2222202, 2222203"), "ТТ=2222201, 2222202, 2222203");
        Eq("по местам - как было", P("ДСТП 1234567; ИК 2345678"), "ДСТП=1234567 / ИК=2345678");
        Eq("без места", P("4828778"), "=4828778");
        Eq("с №", P("ДСТП № 1111103"), "ДСТП=№ 1111103");
        Eq("в справке юр", JurSpravkaForm.SealGroup("", "", "ДСТП 1111103, ИК 1111105"), "ДСТП № 1111103; ИК № 1111105");

        Console.WriteLine("--- та же пломба на том же счётчике - не повтор");
        SealBatch b = new SealBatch(); b.First = "4567880"; b.Count = 100;
        List<SealRegistry.Use> us = new List<SealRegistry.Use>();
        us.Add(U("4567884", "099000001", "01234568", "договор Тестов", false));
        us.Add(U("4567884", "099000028", "01234568", "справка Тестов", true));
        us.Add(U("4567885", "099000001", "01234568", "договор Тестов", false));
        us.Add(U("4567885", "099000077", "01234599", "справка Другой", true));
        List<SealRow> rows = SealRegistry.Rows(b, us);
        Eq("тот же счётчик, лицевой ПУ 2 поправлен - не повтор", rows[4].Conflict + " | " + rows[4].Source, " | договор Тестов");
        Eq("другой счётчик и лицевой - повтор", rows[5].Conflict, "справка Другой");

        string dir = Path.Combine(Path.GetTempPath(), "t_plomby_razbor");
        if (Directory.Exists(dir)) Directory.Delete(dir, true);
        Directory.CreateDirectory(dir);
        Console.WriteLine("--- справка юр: адрес пломбы");
        File.WriteAllText(Path.Combine(dir, "Дог 99999-1.txt"),
            "kp=99999\r\nnab=1\r\nadres=д. Тестовка, ул. Тестовая, 1\r\ndata_podp=15.12.2026\r\n" +
            "pu=кв.№8 - быт|СЕ 208 BY|01234567|230|5(60)|000000,00|1|2026|-|1||5550001||\\n" +
            "ВРУ-0,4 кВ|СЕ 318 BY|01234568|3х230/400|5(60)|000000,00|1|2026|-|1|||5550002|\\n" +
            "электрозаправка д.Тестовка,ул.Новая,5|СЕ 318 BY|01234569|3х230/400|5(60)|000000,00|1|2026|-|1|3|||ИК-5550003\r\n", new UTF8Encoding(false));
        List<SealRegistry.Use> j = SealRegistry.FromJurSpravki(dir);
        Eq("«кв.№8 - быт» - адрес справки", Find(j, "5550001"), "КК | дог. 99999/1 | 01234567 | д. Тестовка, ул. Тестовая, 1");
        Eq("«ВРУ-0,4 кВ» - адрес справки", Find(j, "5550002"), "ВА | дог. 99999/1 | 01234568 | д. Тестовка, ул. Тестовая, 1");
        Eq("точка учёта с адресом - она", Find(j, "5550003"), "ИК | дог. 99999/3 | 01234569 | электрозаправка д.Тестовка,ул.Новая,5");

        Console.WriteLine("--- справка: лицевой у каждого ПУ свой");
        string sd = SpravkaForm.DataFolder(dir);
        Directory.CreateDirectory(sd);
        File.WriteAllText(Path.Combine(sd, "Справка Тестова.txt"),
            "data=15.12.2026\r\nls=099000011\r\nadres=д. Тестовка, ул. Лесная, д. 11\r\npu_n=2\r\n" +
            "pu1_ls=099000011\r\npu1_zav=01234570\r\npu1_adres=д. Тестовка, ул. Лесная, д. 11\r\npu1_plomba_klemm=5560001\r\n" +
            "pu2_ls=\r\npu2_zav=01234571\r\npu2_adres=д. Тестовка, ул. Лесная, д. 11\r\npu2_plomba_klemm=5560002\r\n", new UTF8Encoding(false));
        List<SealRegistry.Use> s = SealRegistry.All(dir, Memory.For(Path.Combine(dir, "nastroiki.txt")));
        Eq("ПУ 1 - свой лицевой", Find(s, "5560001"), "КК | 099000011 | 01234570 | д. Тестовка, ул. Лесная, д. 11");
        Eq("ПУ 2 без лицевого - пусто (не ПУ 1)", Find(s, "5560002"), "КК |  | 01234571 | д. Тестовка, ул. Лесная, д. 11");

        Console.WriteLine("--- строка ПУ из файла с \\r\\n: в последней ячейке нет \\r");
        RowList l = new RowList(new string[] { "А", "Б" }, new int[] { 10, 10 }, new bool[] { false, false }, null);
        l.Value = "1|ДСТП 4444444\r\n2|ИК 3333333";
        Eq("ячейка первой строки", l.Cell(0, 1).Length + " " + (l.Value.IndexOf('\r') < 0 ? "без \\r" : "с \\r"), "12 без \\r");
        Console.WriteLine(bad == 0 ? "ВСЁ ОК" : "ОШИБОК: " + bad);
        Environment.Exit(0);
    }
}
