using System; using System.Windows.Forms; using System.Reflection;
public static class T {
    static BindingFlags BF = BindingFlags.NonPublic | BindingFlags.Instance | BindingFlags.Public;
    static object F(object o, string n) { return o.GetType().GetField(n, BF).GetValue(o); }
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
                p.SetLs("099000001");
                Console.WriteLine("ls2Box=[" + l2.Text + "] visible=" + l2.Visible);
                Console.WriteLine("   " + ((Label)F(p, "what")).Text.Replace("\n", " / "));
                p.CreateSpravka();
                Console.WriteLine("status после CreateSpravka: " + ((Control)F(p, "status")).Text);
            } else if (step == 6) {
                SpravkaForm s = (SpravkaForm)F(m, "spr");
                if (s == null) { Console.WriteLine("справка не создана"); }
                else {
                MethodInfo v = s.GetType().GetMethod("V", BF);
                Console.WriteLine("RESULT справка: pu1_ls=[" + v.Invoke(s, new object[] { "pu1_ls" }) + "] pu2_ls=[" + v.Invoke(s, new object[] { "pu2_ls" }) + "]");
                s.GoBack();
                }
            } else if (step == 7) {
                p.Create();
            } else if (step == 9) {
                DogovorForm dg = m.Dogovor;
                Console.WriteLine("RESULT договор: ls=[" + dg.V("ls") + "] ls_pu2=[" + dg.V("ls_pu2") + "]");
                t.Stop(); Environment.Exit(0);
            }
        };
        t.Start(); Application.Run(m);
    }
}
