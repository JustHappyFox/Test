using System; using System.Windows.Forms; using System.Reflection; using System.IO;
public static class T {
    static BindingFlags BF = BindingFlags.NonPublic | BindingFlags.Instance | BindingFlags.Public;
    static object F(object o, string n) { return o.GetType().GetField(n, BF).GetValue(o); }
    [STAThread] public static void Main(string[] a) {
        string here = a[0];
        Application.EnableVisualStyles();
        StartMenu m = new StartMenu(here, "проверка");
        Timer t = new Timer(); t.Interval = 2000; int step = 0;
        t.Tick += delegate {
            step++;
            try {
            if (step == 1) m.OpenPlomby();
            else if (step == 2) {
                PlombyForm p = (PlombyForm)F(m, "pl");
                p.AddBatch("пластиковые", "7777701", 100, "18.11.2026", "Тестов Т.Т.", "Инженер по РПЭ", "");
                SealBatch b = (SealBatch)F(p, "cur");
                string[] h = new string[SealRow.Cols]; h[0] = "01.12.2026"; h[2] = "пломба не по договору"; h[4] = "замена";
                b.Hand["7777705"] = h; b.Save();
                Console.WriteLine("файл: " + Path.GetFileName(b.File) + ", вписано до: " + SealBatch.Load(b.File).Hand.Count);
                // повторно та же партия (например, выдали снова или ввели второй раз)
                ((System.Collections.IList)F(p, "batches")).Clear();
                p.AddBatch("пластиковые", "7777701", 100, "18.11.2026", "Тестов Т.Т.", "Инженер по РПЭ", "");
                Console.WriteLine("вписано после повторного создания: " + SealBatch.Load(b.File).Hand.Count);
                File.Delete(b.File);
            } else if (step == 3) { t.Stop(); Environment.Exit(0); }
            } catch (Exception ex) { Console.WriteLine("EXC " + ex); t.Stop(); Environment.Exit(1); }
        };
        t.Start();
        Application.Run(m);
    }
}
