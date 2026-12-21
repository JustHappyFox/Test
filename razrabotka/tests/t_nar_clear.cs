// Проверка 21.12 (агент проверки): наряд (быт) - после «Очистить» тот же лицевой снова подтягивается из базы (выгрузка gen_byt.py)
// Проверка: быт наряд - лицевой из базы, «Новый наряд» (Clear), тот же лицевой снова
using System; using System.Windows.Forms; using System.Reflection; using System.IO;
public static class T {
    static BindingFlags BF = BindingFlags.NonPublic | BindingFlags.Instance | BindingFlags.Public;
    static object F(object o, string n) { return o.GetType().GetField(n, BF).GetValue(o); }
    [STAThread] public static void Main(string[] a) {
        Istochnik.Save(true, Environment.GetEnvironmentVariable("T_BYT"), Environment.GetEnvironmentVariable("T_FTU"), Environment.GetEnvironmentVariable("T_NAR"));
        VygruzkaByt.Build(VygKind.Byt, Environment.GetEnvironmentVariable("T_BYT"), null);   // индексы выгрузки - в своём профиле
        Application.EnableVisualStyles();
        StartMenu m = new StartMenu(a[0], "проверка");
        Timer t = new Timer(); t.Interval = 2000; int step = 0;
        t.Tick += delegate {
            step++;
            if (step == 1) { m.OpenNaryad(m, null, null); return; }
            NaryadForm b = (NaryadForm)F(m, "nar");
            if (step == 2) { b.SetV("ls", "5002010019999"); return; }
            if (step == 4) { Console.WriteLine("1) fio=«" + b.V("fio") + "» adres=«" + b.V("adres") + "» head=" + ((Control)F(b, "headSub")).Text); b.Clear(); Console.WriteLine("после Clear fio=«" + b.V("fio") + "»"); return; }
            if (step == 5) { b.SetV("ls", "5002010019999"); return; }
            if (step == 7) {
                Console.WriteLine("2) fio=«" + b.V("fio") + "» adres=«" + b.V("adres") + "» head=" + ((Control)F(b, "headSub")).Text);
                Console.WriteLine(b.V("fio").Length > 0 ? "ВСЁ ОК" : "ОШИБКА: после «Новый наряд» тот же лицевой не подтянулся");
                t.Stop(); Environment.Exit(0);
            }
        };
        t.Start(); Application.Run(m);
    }
}
