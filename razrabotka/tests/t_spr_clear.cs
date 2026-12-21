// Справка: лицевой из базы подставляется; «Новая справка» (Clear) - тот же лицевой снова - подставляется ли?
using System; using System.Windows.Forms; using System.Reflection;
public static class T {
    static BindingFlags BF = BindingFlags.NonPublic | BindingFlags.Instance | BindingFlags.Public;
    static object F(object o, string n) { return o.GetType().GetField(n, BF).GetValue(o); }
    static int bad = 0;
    static void Eq(string what, bool ok, string got) { if (!ok) bad++; Console.WriteLine((ok ? "ОК   " : "ОШИБКА ") + what + ": «" + got + "»"); }
    [STAThread] public static void Main(string[] a) {
        string byt = Environment.GetEnvironmentVariable("T_BYT");
        Istochnik.Save(true, byt, Environment.GetEnvironmentVariable("T_FTU"), "");
        VygruzkaByt.Build(VygKind.Byt, byt, null);
        Application.EnableVisualStyles();
        StartMenu m = new StartMenu(a[0], "проверка");
        Timer t = new Timer(); t.Interval = 2500; int step = 0;
        t.Tick += delegate {
            step++;
            if (step == 1) m.OpenSpravka(m, null);
            else if (step == 2) { SpravkaForm s = (SpravkaForm)F(m, "spr"); s.SetV("pu1_ls", "000990000"); }
            else if (step == 4) {
                SpravkaForm s = (SpravkaForm)F(m, "spr");
                Console.WriteLine("   1: fio=" + s.V("pu1_fio") + " zav=" + s.V("pu1_zav") + " | " + ((Label)F(s, "headSub")).Text);
                Eq("первый раз Ф.И.О. из базы", s.V("pu1_fio").Length > 0, s.V("pu1_fio"));
                s.Clear();
                Console.WriteLine("   после Clear: fio=" + s.V("pu1_fio"));
                s.SetV("pu1_ls", "000990000");
            } else if (step == 6) {
                SpravkaForm s = (SpravkaForm)F(m, "spr");
                Console.WriteLine("   2: fio=" + s.V("pu1_fio") + " zav=" + s.V("pu1_zav") + " | " + ((Label)F(s, "headSub")).Text);
                Eq("после «Новая справка» тот же лицевой - Ф.И.О. из базы", s.V("pu1_fio").Length > 0, s.V("pu1_fio"));
                Console.WriteLine(bad == 0 ? "ВСЁ ОК" : "ОШИБОК: " + bad);
                t.Stop(); Environment.Exit(0);
            }
        };
        t.Start(); Application.Run(m);
    }
}
