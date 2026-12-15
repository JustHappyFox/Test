// Проверка 15.12: тип счётчика по частям (модель -> корпус -> модификация, как в договоре) в таблицах ПУ справки юр,
// пакета юр лица и справки в РГ: в списке типа первая строка «Выбрать по частям…» открывает окно, тип встаёт в поле;
// «Отмена» - в поле прежнее значение. Аргументы: папка программы, png-префикс.
using System; using System.Windows.Forms; using System.Reflection; using System.Collections;
public static class T {
    static BindingFlags BF = BindingFlags.NonPublic | BindingFlags.Instance | BindingFlags.Public;
    static object F(object o, string n) { return o.GetType().GetField(n, BF).GetValue(o); }
    static int bad = 0;
    static void Eq(string what, string got, string want) {
        bool ok = got == want; if (!ok) bad++;
        Console.WriteLine((ok ? "ОК   " : "ОШИБКА ") + what + ": «" + got + "»" + (ok ? "" : " (ждали «" + want + "»)"));
    }
    static Control Cell(RowList l, int row, int col) {
        IList rows = (IList)F(l, "rows");
        return ((Control[])F(rows[row], "Cells"))[col];
    }
    static Form Dlg() { foreach (Form f in Application.OpenForms) if (f.Text == "Тип счётчика по частям") return f; return null; }
    static Combo[] Parts(Form f) {
        System.Collections.Generic.List<Combo> r = new System.Collections.Generic.List<Combo>();
        foreach (Control c in f.Controls) if (c is Combo) r.Add((Combo)c);
        return r.ToArray();
    }
    static TextBox Tip(Form f) { foreach (Control c in f.Controls) if (c is TextBox) return (TextBox)c; return null; }
    [STAThread] public static void Main(string[] a) {
        Application.EnableVisualStyles();
        StartMenu m = new StartMenu(a[0], "проверка");
        Timer t = new Timer(); t.Interval = 1500; int step = 0;
        string[] forms = { "справка юр", "пакет юр лица", "справка в РГ" };
        int fi = 0;
        RowList pu = null; int col = 0;
        t.Tick += delegate {
            step++;
            int s = (step - 1) % 6;
            if (s == 0) {
                if (fi >= forms.Length) {
                    t.Stop();
                    Console.WriteLine(bad == 0 ? "ВСЁ ОК" : "ОШИБОК: " + bad);
                    Application.Exit();
                    return;
                }
                Console.WriteLine("--- " + forms[fi]);
                Form w;
                if (fi == 0) { m.OpenJurSpravka(m, null, null); w = (Form)F(m, "jspr"); col = 1; }
                else if (fi == 1) { m.OpenBs(m); w = (Form)F(m, "bs"); col = 1; }
                else { m.OpenUdalenie(m, null, null); w = (Form)F(m, "udal"); col = 0; }
                pu = (RowList)F(w, "pu");
                Combo c0 = (Combo)Cell(pu, 0, col);
                Eq("первая строка списка", c0.Items.Count > 0 ? c0.Items[0].ToString() : "", RowList.PickText);
                c0.Text = "СТАРЫЙ ТИП";
                return;
            }
            Combo c = (Combo)Cell(pu, 0, col);
            if (s == 1) { c.Text = RowList.PickText; return; }
            if (s == 2) {
                Form d = Dlg();
                Eq("окно выбора открылось", d != null ? "да" : "нет", "да");
                if (d == null) return;
                Eq("в поле пока прежний тип", c.Text, "СТАРЫЙ ТИП");
                Combo[] p = Parts(d);
                p[0].Text = "CE208BY"; p[1].Text = "S7"; p[2].Text = "145.1 JPR.UKVFLZ";
                return;
            }
            if (s == 3) {
                Form d = Dlg();
                if (d == null) return;
                Eq("полный тип собран", Tip(d).Text, "CE208BY S7 145.1 JPR.UKVFLZ");
                ((Button)d.AcceptButton).PerformClick();
                return;
            }
            if (s == 4) {
                Eq("тип встал в таблицу", c.Text, "CE208BY S7 145.1 JPR.UKVFLZ");
                c.Text = RowList.PickText;
                return;
            }
            if (s == 5) {
                Form d = Dlg();
                Eq("окно открылось с текущим типом (модель)", d != null ? Parts(d)[0].Text : "-", "CE208BY");
                if (d != null) ((Button)d.CancelButton).PerformClick();
                Application.DoEvents();
                Eq("«Отмена» - тип прежний", c.Text, "CE208BY S7 145.1 JPR.UKVFLZ");
                Form w = pu.FindForm();
                fi++;
                if (w != null) { w.Tag = "test"; }
            }
        };
        t.Start();
        Application.Run(m);
    }
}
