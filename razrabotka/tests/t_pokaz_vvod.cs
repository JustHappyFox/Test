using System; using System.Windows.Forms; using System.Reflection; using System.IO; using System.Text; using System.Collections;
public static class T {
    static BindingFlags BF = BindingFlags.NonPublic | BindingFlags.Instance | BindingFlags.Public;
    static object F(object o, string n) { return o.GetType().GetField(n, BF).GetValue(o); }
    [STAThread] public static void Main(string[] a) {
        Application.EnableVisualStyles();
        StartMenu m = new StartMenu(a[0], "проверка");
        Timer t = new Timer(); t.Interval = 2000; int step = 0;
        t.Tick += delegate {
            step++;
            if (step == 1) { m.OpenBs(m); return; }
            BsForm b = (BsForm)F(m, "bs");
            RowList pu = (RowList)F(b, "pu");
            object row = ((IList)F(pu, "rows"))[0];
            Control[] cells = (Control[])F(row, "Cells");
            TextBox tb = (TextBox)cells[5];
            Console.WriteLine("было: «" + tb.Text + "»");
            tb.Text = "Т1 076743,06; Т2 042973,30";
            Console.WriteLine("зоны введены целиком -> «" + tb.Text + "» cell=«" + pu.Cell(0, 5) + "»");
            // набор по буквам: выделено всё, ввод «Т», «1»
            tb.SelectAll(); tb.SelectedText = "Т";
            Console.WriteLine("после «Т» -> «" + tb.Text + "» caret=" + tb.SelectionStart);
            // набор «012,5»: выделено всё, первая клавиша 0
            tb.SelectAll(); tb.SelectedText = "0";
            Console.WriteLine("после «0» -> «" + tb.Text + "» caret=" + tb.SelectionStart);
            tb.SelectedText = "1"; tb.SelectedText = "2";
            Console.WriteLine("после «012» -> «" + tb.Text + "»");
            t.Stop(); Environment.Exit(0);
        };
        t.Start(); Application.Run(m);
    }
}
