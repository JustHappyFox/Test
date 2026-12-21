// Проверка 21.12: договор (физ лицо), «2 счётчика» - у счётчика 2 свой лицевой: тип, заводской номер и поверка подтягиваются из базы
// (как у счётчика 1), поправленное руками не затирается, лицевого нет в базе - подсказка. Вымышленная выгрузка быта gen_byt.py
// (строка i: лицевой '0' + '1000' + i (3 цифры) + i%10, заводской 50000000+i, год поверки 2010+i%15). Аргументы: папка программы.
using System; using System.Windows.Forms; using System.Reflection;
public static class T {
    static BindingFlags BF = BindingFlags.NonPublic | BindingFlags.Instance | BindingFlags.Public;
    static object F(object o, string n) { return o.GetType().GetField(n, BF).GetValue(o); }
    static object Call(object o, string n, params object[] a) {
        foreach (MethodInfo m in o.GetType().GetMethods(BF)) if (m.Name == n && m.GetParameters().Length == a.Length) return m.Invoke(o, a);
        throw new Exception("нет " + n);
    }
    static int bad = 0;
    static void Eq(string what, string got, string want) {
        bool ok = got == want; if (!ok) bad++;
        Console.WriteLine((ok ? "ОК   " : "ОШИБКА ") + what + ": «" + got + "»" + (ok ? "" : " (ждали «" + want + "»)"));
    }
    static void Yes(string what, bool ok, string got) { if (!ok) bad++; Console.WriteLine((ok ? "ОК   " : "ОШИБКА ") + what + ": «" + got + "»"); }
    [STAThread] public static void Main(string[] a) {
        string byt = Environment.GetEnvironmentVariable("T_BYT");
        Istochnik.Save(true, byt, Environment.GetEnvironmentVariable("T_FTU"), "");
        VygruzkaByt.Build(VygKind.Byt, byt, null);
        Application.EnableVisualStyles();
        StartMenu m = new StartMenu(a[0], "проверка");
        Timer t = new Timer(); t.Interval = 2000; int step = 0;
        t.Tick += delegate {
            step++;
            DogovorForm d = step > 1 ? (DogovorForm)F(m, "dog") : null;
            if (step == 1) m.OpenDogovor();
            else if (step == 3) {
                Call(d, "SetV", "ls_reuse", "1");                 // счётчик 1 - как раньше, по лицевому договора (строка 1)
                Call(d, "SetV", "ls", "010000011");
                Call(d, "SetV", "schetchikov", "2 счётчика");
                Call(d, "SetV", "ls_pu2", "010000055");          // строка 5
            } else if (step == 5) {
                Console.WriteLine("   подсказка: " + ((Label)F(d, "headSub")).Text);
                Eq("счётчик 2: заводской номер из базы", (string)Call(d, "V", "pu2_zav"), "50000005");
                string tip = (string)Call(d, "V", "pu2_tip"), pov = (string)Call(d, "V", "pu2_poverka");
                Yes("счётчик 2: тип из базы", tip.Length > 0, tip);
                Yes("счётчик 2: поверка из базы (2015)", pov.Contains("2015"), pov);
                Eq("счётчик 1: заводской номер из базы (по лицевому договора)", (string)Call(d, "V", "pu1_zav"), "50000001");
                string pov1 = (string)Call(d, "V", "pu1_poverka");
                Yes("счётчик 1: поверка из базы (2011)", pov1.Contains("2011"), pov1);
                Yes("Ф.И.О. из базы", ((string)Call(d, "V", "fio")).Length > 0, (string)Call(d, "V", "fio"));
                Call(d, "SetV", "pu2_zav", "777");                 // поправили руками
                Call(d, "SetV", "ls_pu2", "5002010000066");       // другой лицевой (13 цифр с припиской), строка 6
            } else if (step == 7) {
                Eq("поправленный руками номер не затёрт", (string)Call(d, "V", "pu2_zav"), "777");
                string pov = (string)Call(d, "V", "pu2_poverka");
                Yes("поверка - от нового лицевого (2016)", pov.Contains("2016"), pov);
                Call(d, "SetV", "ls_pu2", "099999999");            // нет в базе
            } else if (step == 9) {
                string h = ((Label)F(d, "headSub")).Text;
                Yes("лицевого нет в базе - подсказка", h.Contains("в базе нет"), h);
                Call(d, "SetV", "schetchikov", "1 счётчик");
                Call(d, "SetV", "pu2_zav", "");
                Call(d, "SetV", "ls_pu2", "010000077");            // один счётчик - не ищем
            } else if (step == 11) {
                Eq("один счётчик - счётчик 2 не подставляется", (string)Call(d, "V", "pu2_zav"), "");
                Console.WriteLine(bad == 0 ? "ВСЁ ОК" : "ОШИБОК: " + bad);
                t.Stop(); Environment.Exit(0);
            }
        };
        t.Start();
        Application.Run(m);
    }
}
