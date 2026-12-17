// Проверка 30.11: «Потери» по схеме с несколькими трансформаторами и ПУ (как образец 10 кВ пользователя, цифры вымышленные):
// 9 ПУ (ПУ 9 - через ТТ), Т-1 и Т-2, КЛ 10 кВ L1 (<- Т-1), L2 (<- Т-2), КЛ 0,4 кВ L3 (<- ПУ 7), L4 (<- 1, 3), L5 (<- 4, 2), L6 (<- 9);
// Т-1 <- L3, L4, L6; Т-2 <- L5, ПУ 8. Независимый пересчёт итога в тесте; пакет - в папку программы (Потери -> PDF смотреть глазами).
using System; using System.Windows.Forms; using System.Reflection; using System.IO; using System.Collections.Generic;
public static class T {
    static BindingFlags BF = BindingFlags.NonPublic | BindingFlags.Instance | BindingFlags.Public;
    static object F(object o, string n) { return o.GetType().GetField(n, BF).GetValue(o); }
    static void M(object o, string n, params object[] a) {
        foreach (MethodInfo mi in o.GetType().GetMethods(BF)) if (mi.Name == n && mi.GetParameters().Length == a.Length) { mi.Invoke(o, a); return; }
    }
    static int bad = 0;
    static void Eq(string what, string got, string want) {
        bool ok = got == want; if (!ok) bad++;
        Console.WriteLine((ok ? "ОК   " : "ОШИБКА ") + what + ": «" + got + "»" + (ok ? "" : " (ждали «" + want + "»)"));
    }
    static double Sq(double x) { return x * x; }
    [STAThread] public static void Main(string[] a) {
        string here = a[0];
        Application.EnableVisualStyles();
        StartMenu m = new StartMenu(here, "проверка");
        Timer t = new Timer(); t.Interval = 2000; int step = 0;
        t.Tick += delegate {
            step++;
            BsForm b = (BsForm)F(m, "bs");
            if (step == 1) { m.OpenBs(m); return; }
            if (step == 2) {
                b.WindowState = FormWindowState.Maximized;
                foreach (string[] x in new string[][] {
                    new string[] { "dog_nom", "12345" }, new string[] { "abonent", "ООО «Тестовый комплекс»" }, new string[] { "obekt", "Тестовый комплекс" },
                    new string[] { "np", "Тестовка" }, new string[] { "ulica", "Лесная" }, new string[] { "dom", "5" }, new string[] { "pitanie", "ТП-0001" },
                    new string[] { "pot_u", "0,4 кВ" }, new string[] { "balans", "абонента" }, new string[] { "rezhim", "в одну смену" },
                    new string[] { "tr_tip", "ТМ-630/10" }, new string[] { "tr_ot", "L3, L4, L6" } })
                    b.SetV(x[0], x[1]);
                string pu = "";
                for (int i = 1; i <= 9; i++) pu += (i > 1 ? "\n" : "") + "ЩУ|Тестовый-3Ф|" + (10000000 + i) + "|3х230/400|" + (i == 9 ? "5(10)" : "5(60)") + "|000000,00||2026|" + (i == 9 ? "ТОП-0,66 300/5" : "-") + "|-|" + (i == 9 ? "60" : "1") + "|6+2";
                b.SetV("pu", pu);
                b.SetV("trafo2", "ТМ-630/10||||||L5, ПУ 8");
                M(b, "Tr2For", 0);
                b.SetV("linii", "10|АПвПу2г 3х240|0,366|0,125||||Т-1\n10|АПвПу2г 3х240|0,361|0,125||||Т-2\n0,4|АВБбШв 4х16|0,02|1,94||||7\n" +
                    "0,4|АВБбШв 4х120|0,135|0,258||||1, 3\n0,4|АВБбШв 4х120|0,135|0,258||||ПУ 4, 2\n0,4|АВБбШв 4х50|0,095|0,62||||9");
                RowList l = (RowList)F(b, "linii");
                for (int i = 0; i < l.Count; i++) { M(b, "RFor", i); l.SetCell(i, 6, i < 2 ? "21,5" : ""); }
                M(b, "KabelNote");
                b.SetV("pot_test", "90000");
                M(b, "PotNote");
                PotScheme s = b.Scheme();
                Eq("дерево", s.Tree + " Т:" + s.Trs.Count + " ПУ:" + s.Meters.Count, "True Т:2 ПУ:9");
                List<string> notes = new List<string>();
                List<PotScheme.Node> nodes = s.Nodes(notes);
                string order = "";
                foreach (PotScheme.Node n in nodes) order += n.Name + "(" + PotScheme.OtText(n) + ") ";
                Eq("порядок расчёта", order.Trim(), "L3(ПУ 7) L4(ПУ 1, ПУ 3) L5(ПУ 4, ПУ 2) L6(ПУ 9) Т-1(L3, L4, L6) Т-2(L5, ПУ 8) L1(Т-1) L2(Т-2)");
                Eq("замечаний (ПУ 5, 6 никуда не входят)", notes.Count.ToString(), "1");
                Console.WriteLine("   " + ((Label)F(b, "potNote")).Text.Replace("\n", " | "));
                // независимый пересчёт: Wа ПУ = 10000, tgφ 0,33, T 744, d 2,7, цепочка (потери - к следующему), ТТ ПУ 9 = 4,2
                double T = 744, d = s.D, tg = s.Tg, w = 10000, p = w * tg, sum = 4.2;
                Dictionary<string, double> R = new Dictionary<string, double>();
                foreach (PotLine x in s.Lines) R[x.Name] = x.R;
                double l3a = w, l4a = 2 * w, l5a = 2 * w, l6a = w + 4.2;
                double dl3 = (Sq(l3a) + Sq(p)) / (T * 0.4 * 0.4) * R["L3"] * d * 1e-3, dl4 = (Sq(l4a) + Sq(2 * p)) / (T * 0.16) * R["L4"] * d * 1e-3;
                double dl5 = (Sq(l5a) + Sq(2 * p)) / (T * 0.16) * R["L5"] * d * 1e-3, dl6 = (Sq(l6a) + Sq(p)) / (T * 0.16) * R["L6"] * d * 1e-3;
                double t1a = l3a + dl3 + l4a + dl4 + l6a + dl6, t1p = 4 * p, t2a = l5a + dl5 + w, t2p = 3 * p;
                double dt1 = T * 1.55 + (Sq(t1a) + Sq(t1p)) / (T * 100) * 2.2 * d * 1e-3, dt2 = T * 1.55 + (Sq(t2a) + Sq(t2p)) / (T * 100) * 2.2 * d * 1e-3;
                double tgd = 0.025;
                double dl1 = 21.5 * 0.366 * tgd * T + (Sq(t1a + dt1) + Sq(t1p)) / (T * 100) * R["L1"] * d * 1e-3;
                double dl2 = 21.5 * 0.361 * tgd * T + (Sq(t2a + dt2) + Sq(t2p)) / (T * 100) * R["L2"] * d * 1e-3;
                sum += dl3 + dl4 + dl5 + dl6 + dt1 + dt2 + dl1 + dl2;
                List<string> log = new List<string>();
                double got = s.Calc(90000, 0, 744, log);
                Eq("итог за месяц (90000 на 9 ПУ)", Math.Round(got, 2).ToString(), Math.Round(sum, 2).ToString());
                Console.WriteLine("   " + string.Join(", ", log.ToArray()));
                int k = 0;
                foreach (PotStep st in s.Steps()) { k++; Console.WriteLine("   4." + k + " " + st.Text); foreach (string mm in st.Math) Console.WriteLine("        " + mm); }
                // 17.12: в порядке расчёта только формулы - чисел нет (кроме значений потерь ТТ/ТН из таблиц), q30/tgδ - в таблице линий
                string nums = "";
                foreach (PotStep st in s.Steps()) {
                    // tgφ реактивной энергии (Wр = Wа·tgφ) - оставлен: пользователь сам вписал «0,33» 10.12
                    if (!st.Text.StartsWith("Потребление реактивной") && System.Text.RegularExpressions.Regex.IsMatch(st.Text, "=\\s?[0-9]")) nums += " [" + st.Text + "]";
                    foreach (string mm in st.Math) {
                        if (mm.StartsWith("ΔW_{а ТТ") || mm.StartsWith("ΔW_{а ТН")) continue;
                        string bare = System.Text.RegularExpressions.Regex.Replace(mm.Replace("10^{-3}", ""), "_\\{[^}]*\\}|\\^\\{[^}]*\\}", "");
                        if (System.Text.RegularExpressions.Regex.IsMatch(bare, "[0-9]")) nums += " [" + mm + "]";
                    }
                }
                Eq("17.12: порядок расчёта - только формулы", nums.Length == 0 ? "да" : nums, "да");
                Console.WriteLine("--- замечания при ошибках");
                b.SetV("tr_ot", "L3, L4, L9, кот");
                notes.Clear(); b.Scheme().Nodes(notes);
                Console.WriteLine("   " + string.Join(" | ", notes.ToArray()));
                Eq("замечаний", notes.Count.ToString(), "3");
                b.SetV("tr_ot", "L3, L4, L6");
                string dir = b.Save(false, false);
                Console.WriteLine("   пакет: " + dir);
                // 17.12: таблица высоковольтных линий печаталась дважды (вторая - под шапкой низковольтных)
                string pot = "";
                foreach (ZipEntry e in Zip.Read(Path.Combine(dir, "Потери (Приложение 8).docx")))
                    if (e.Name == "word/document.xml") pot = System.Text.RegularExpressions.Regex.Replace(System.Text.Encoding.UTF8.GetString(e.GetData()), "<[^>]+>", "");
                Eq("17.12: потери: строк КЛ 10 кВ (L1, L2) в таблицах", System.Text.RegularExpressions.Regex.Matches(pot, "АПвПу2г 3х240").Count.ToString(), "2");
                Eq("17.12: потери: таблица низковольтных линий", pot.Contains("Низковольтные линии электропередачи:№") && pot.Contains("АВБбШв 4х16") ? "есть" : "нет", "есть");
                Eq("17.12: потери: реактивная есть (трансформаторы)", pot.Contains("Wр = Wа·tgφ") ? "есть" : "нет", "есть");
                Eq("17.12: потери: tgδ кабелей 10 кВ - в таблице", pot.Contains("q30, квар/кмtgδ") ? "есть" : "нет", "есть");
                Panel content = (Panel)F(b, "content");
                Control pc = (Control)F(((System.Collections.IList)F(b, "cards"))[3], "Panel");
                content.AutoScrollPosition = new System.Drawing.Point(0, pc.Top - content.AutoScrollPosition.Y + 150);
                Console.WriteLine(bad == 0 ? "ВСЁ ОК" : "ОШИБОК: " + bad);
                return;
            }
            if (step == 3) {
                string was = b.Scheme().Summary();
                string file = Path.Combine(BsForm.DataFolder(here), "Дог 12345 Тестовка Тестовый комплекс.txt");
                b.LoadSaved(file);
                Eq("сохранённый открыт - схема та же", b.Scheme().Summary() == was ? "та же" : b.Scheme().Summary(), "та же");
                Console.WriteLine(bad == 0 ? "ВСЁ ОК (2)" : "ОШИБОК: " + bad);
                return;
            }
            t.Stop(); Environment.Exit(0);
        };
        t.Start();
        Application.Run(m);
    }
}
