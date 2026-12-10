// Проверка 10.12: справка из договора - кадастровый номер / № земельного участка договора («600/D-...») попадает в
// «Свидетельство (ЕГРНИ) №» справки и в текст «Согласно данным ЕГРНИ (свидетельство № ...)». Данные вымышленные.
using System; using System.Windows.Forms; using System.Reflection;
public static class T {
    static BindingFlags BF = BindingFlags.NonPublic | BindingFlags.Instance | BindingFlags.Public;
    static object F(object o, string n) { return o.GetType().GetField(n, BF).GetValue(o); }
    [STAThread] public static void Main(string[] a) {
        DocPreview.Open = delegate(string p) { };
        Application.EnableVisualStyles();
        StartMenu m = new StartMenu(a[0], "проверка");
        Timer t = new Timer(); t.Interval = 2500; int step = 0; int bad = 0;
        t.Tick += delegate {
            step++;
            if (step == 1) { m.OpenDogovor(); return; }
            if (step == 2) {
                DogovorForm d = m.Dogovor;
                d.SetV("ls", "099000001"); d.SetV("fio", "Тестов Тест Тестович"); d.SetV("kadastr", "600/D-000001");
                d.MakeSpravka();
                return;
            }
            SpravkaForm s = (SpravkaForm)F(m, "spr");
            string svid = (string)s.GetType().GetMethod("V", BF).Invoke(s, new object[] { "svid" });
            bool ok = svid == "600/D-000001"; if (!ok) bad++;
            Console.WriteLine((ok ? "ОК   " : "ОШИБКА ") + "справка: свидетельство (ЕГРНИ) № - из договора: «" + svid + "»");
            Console.WriteLine(bad == 0 ? "ВСЁ ОК" : "ОШИБОК: " + bad);
            t.Stop(); Environment.Exit(0);
        };
        t.Start(); Application.Run(m);
    }
}
