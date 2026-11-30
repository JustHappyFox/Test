// Проверка 30.11: трансформатора нет в книге ТКП - «По паспорту…»: ввод Uн, Sн, ΔPхх, ΔPкз, uк, Iхх -> Rт, Xт, ΔQхх, запись в
// справочник [БС: трансформаторы по паспорту], выбор из списка. Цифры - вымышленные (как пример).
using System; using System.Windows.Forms; using System.Reflection; using System.IO; using System.Collections.Generic;
public static class T {
    static BindingFlags BF = BindingFlags.NonPublic | BindingFlags.Instance | BindingFlags.Public;
    static object F(object o, string n) { return o.GetType().GetField(n, BF).GetValue(o); }
    static int bad = 0;
    static void Eq(string what, string got, string want) {
        bool ok = got == want; if (!ok) bad++;
        Console.WriteLine((ok ? "ОК   " : "ОШИБКА ") + what + ": «" + got + "»" + (ok ? "" : " (ждали «" + want + "»)"));
    }
    static void Has(string what, string got, string part) {
        bool ok = got.IndexOf(part) >= 0; if (!ok) bad++;
        Console.WriteLine((ok ? "ОК   " : "ОШИБКА ") + what + ": «" + got + "»" + (ok ? "" : " (нет «" + part + "»)"));
    }
    [STAThread] public static void Main(string[] a) {
        string here = a[0];
        Application.EnableVisualStyles();
        StartMenu m = new StartMenu(here, "проверка");
        Timer t = new Timer(); t.Interval = 2000; int step = 0;
        t.Tick += delegate {
            step++;
            BsForm b = (BsForm)F(m, "bs");
            if (step == 1) { m.OpenBs(m); return; }
            Label note = (Label)F(b, "trNote");
            if (step == 2) {
                b.WindowState = FormWindowState.Maximized;
                b.SetV("pot_u", "0,4 кВ"); b.SetV("pot_uchet", "через ТТ");
                Console.WriteLine("--- в книге есть: ТМ-630/10");
                b.SetV("tr_tip", "ТМ-630/10");
                Eq("Rт / ΔPхх", b.V("tr_r") + " / " + b.V("tr_dp"), "2,2 / 1,55");
                Has("подсказка", note.Text, "ТКП табл. Б.2");
                Console.WriteLine("--- новый ТМГ12 без паспорта - как ТМ (вместо)");
                b.SetV("tr_tip", "ТМГ12-630/10");
                Eq("Rт", b.V("tr_r"), "2,2");
                Has("подсказка", note.Text, "вместо ТМГ12-630/10");
                Panel content = (Panel)F(b, "content");
                Control tr = (Control)b.Controls.Find("trPass", true)[0];
                content.ScrollControlIntoView(tr);
                return;
            }
            if (step == 3) { b.BeginInvoke((MethodInvoker)delegate { b.GetType().GetMethod("TrPassport", BF).Invoke(b, null); }); return; }
            if (step == 4) {
                Form f = b.passDialog;
                List<TextBox> box = new List<TextBox>();
                foreach (Control c in f.Controls) if (c is TextBox) box.Add((TextBox)c);
                Eq("окно: тип, Sн и Uн из типа", box[0].Text + " | " + box[2].Text + " | " + box[1].Text, "ТМГ12-630/10 | 630 | 10");
                box[3].Text = "0,8"; box[4].Text = "6,75"; box[5].Text = "5,5"; box[6].Text = "0,6";
                return;
            }
            if (step == 5) { return; }          // скриншот окна
            if (step == 6) {
                Form f = b.passDialog;
                foreach (Control c in f.Controls) if (c is Button && c.Text == "Сохранить") ((Button)c).PerformClick();
                return;
            }
            if (step == 7) {
                Eq("после сохранения: Rт, Xт, ΔPхх, ΔQхх", b.V("tr_r") + " " + b.V("tr_x") + " " + b.V("tr_dp") + " " + b.V("tr_dq"), "1,701 8,73 0,8 3,78");
                Has("подсказка", note.Text, "По паспорту: Sн 630 кВА");
                string sp = File.ReadAllText(Path.Combine(here, "spravochniki.txt"));
                Has("справочник", sp.Contains("[БС: трансформаторы по паспорту]") ? "есть раздел" : "нет", "есть"); // "[БС: трансформаторы по паспорту]");
                Has("строка", sp.Contains("ТМГ12-630/10; 10; 630; 0,8; 6,75; 5,5; 0,6") ? "есть строка" : "нет", "есть");
                Eq("в списке - первым", Trafo.Types()[0], "ТМГ12-630/10");
                b.SetV("tr_tip", "нет"); b.SetV("tr_tip", "тмг12 630/10");
                Eq("снова выбран (другим написанием): Rт", b.V("tr_r"), "1,701");
                b.SetV("pot_test", "60000");
                Has("потери считаются с ним", ((Label)F(b, "potNote")).Text, "ТМГ12-630/10");
                Console.WriteLine("   " + ((Label)F(b, "potNote")).Text.Replace("\n", " | "));
                Console.WriteLine(bad == 0 ? "ВСЁ ОК" : "ОШИБОК: " + bad);
                Panel content = (Panel)F(b, "content");
                Control p = (Control)F(((System.Collections.IList)F(b, "cards"))[3], "Panel");
                content.AutoScrollPosition = new System.Drawing.Point(0, p.Top - content.AutoScrollPosition.Y - 4);
                return;
            }
            if (step == 8) return;
            t.Stop(); Environment.Exit(0);
        };
        t.Start();
        Application.Run(m);
    }
}
