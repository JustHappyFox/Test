// Проверка 30.11: перевод из юр в физ, квартира с двумя счётчиками - у второго свой лицевой («счётчика два, лицевых два»): поле
// «лицевой ПУ 2» в окне перевода появляется при двух счётчиках; справка - ПУ 2 со своим лицевым; справка в РГ - второй потребитель
// с этим лицевым. Вымышленные базы: T_BYT, T_FTU.
using System; using System.Windows.Forms; using System.Reflection;
public static class T {
    static BindingFlags BF = BindingFlags.NonPublic | BindingFlags.Instance | BindingFlags.Public;
    static object F(object o, string n) { return o.GetType().GetField(n, BF).GetValue(o); }
    static int bad = 0;
    static void Eq(string what, string got, string want) {
        bool ok = got == want; if (!ok) bad++;
        Console.WriteLine((ok ? "ОК   " : "ОШИБКА ") + what + ": «" + got + "»" + (ok ? "" : " (ждали «" + want + "»)"));
    }
    [STAThread] public static void Main(string[] a) {
        string byt = Environment.GetEnvironmentVariable("T_BYT");
        Istochnik.Save(true, byt, Environment.GetEnvironmentVariable("T_FTU"), "");
        VygruzkaByt.Build(VygKind.Byt, byt, null);
        DocPreview.Open = delegate(string p) { };
        Application.EnableVisualStyles();
        StartMenu m = new StartMenu(a[0], "проверка");
        Timer t = new Timer(); t.Interval = 2500; int step = 0;
        t.Tick += delegate {
            step++;
            JurPick p = (JurPick)F(m, "jurPick");
            if (step == 1) m.OpenJur();
            else if (step == 3) { p.NoQuestions = true; p.SetAddress("п.", "Макетино", "ул.", "Полевая", "34"); p.SetQuery("", "12"); p.Search(); }
            else if (step == 5) {
                TextBox l2 = (TextBox)F(p, "ls2Box"), l1 = (TextBox)F(p, "lsBox");
                Eq("поле «лицевой ПУ 2» видно (два счётчика)", l2.Visible.ToString(), "True");
                Eq("ПУ 2 после поиска - книга как у первого (5 цифр)", l2.Text, l1.Text.Length >= 5 ? l1.Text.Substring(0, 5) : "?");
                p.SetLs("099000001");
                p.SetLs2("099000028");
                Console.WriteLine("   " + ((Label)F(p, "what")).Text.Replace("\n", " / "));
                p.CreateSpravka();
            } else if (step == 6) {
                SpravkaForm s = (SpravkaForm)F(m, "spr");
                MethodInfo v = s.GetType().GetMethod("V", BF);
                Eq("справка: лицевые ПУ 1 / ПУ 2", v.Invoke(s, new object[] { "pu1_ls" }) + " / " + v.Invoke(s, new object[] { "pu2_ls" }), "099000001 / 099000028");
                s.GoBack();
            } else if (step == 7) p.CreateUdalenie();
            else if (step == 8) {
                UdalenieForm u = (UdalenieForm)F(m, "udal");
                RowList potr = (RowList)F(u, "potr");
                Eq("справка в РГ: лицевые потребителей", potr.Cell(0, 0) + " / " + potr.Cell(1, 0), "099000001 / 099000028");
                Console.WriteLine("   надпись: " + ((Label)F(u, "headSub")).Text);
                u.GoBack();
            } else if (step == 9) {
                Console.WriteLine("--- новый поиск: второй лицевой не остаётся от прошлого");
                p.SetLs2("099000099");
                p.SetQuery("", "8"); p.Search();
            } else if (step == 11) {
                TextBox l2 = (TextBox)F(p, "ls2Box"), l1 = (TextBox)F(p, "lsBox");
                Eq("ПУ 2 после нового поиска", l2.Text, l1.Text.Length >= 5 ? l1.Text.Substring(0, 5) : "");
                Console.WriteLine("   лицевой ПУ 1: " + l1.Text + ", ПУ 2: " + l2.Text);
                p.SetLs("099000008"); p.SetLs2("099000035");
                p.Create();
            } else if (step == 13) {
                Console.WriteLine("--- через договор: перевод -> договор -> справка");
                DogovorForm dg = m.Dogovor;
                Eq("договор: свой лицевой счётчика 2", dg.V("ls_pu2"), "099000035");
                dg.MakeSpravka();
            } else if (step == 14) {
                SpravkaForm s = (SpravkaForm)F(m, "spr");
                MethodInfo v = s.GetType().GetMethod("V", BF);
                Eq("справка из договора: лицевые ПУ 1 / ПУ 2", v.Invoke(s, new object[] { "pu1_ls" }) + " / " + v.Invoke(s, new object[] { "pu2_ls" }), "099000008 / 099000035");
                Console.WriteLine(bad == 0 ? "ВСЁ ОК" : "ОШИБОК: " + bad);
                t.Stop(); Environment.Exit(0);
            }
        };
        t.Start(); Application.Run(m);
    }
}
