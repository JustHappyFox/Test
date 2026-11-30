// Проверка 30.11: справка в РГ - потребителей несколько (у каждого ПУ свой лицевой и адрес). Из перевода (2 счётчика, 1 лицевой) -
// две строки потребителя, второй лицевой - вписать; «+» в ПУ добавляет потребителя; из справки - лицевой и адрес каждого ПУ;
// бланк: «с собственниками заключены договоры ... №1, №2», «следующие ПУ», адреса. Старая сохранённая (ls через запятую) открывается.
// Данные вымышленные. Аргумент: папка программы.
using System; using System.Windows.Forms; using System.Reflection; using System.IO; using System.Collections.Generic;
public static class T {
    static BindingFlags BF = BindingFlags.NonPublic | BindingFlags.Instance | BindingFlags.Public;
    static object F(object o, string n) { return o.GetType().GetField(n, BF).GetValue(o); }
    static int bad = 0;
    static void Eq(string what, string got, string want) {
        bool ok = got == want; if (!ok) bad++;
        Console.WriteLine((ok ? "ОК   " : "ОШИБКА ") + what + ": «" + got + "»" + (ok ? "" : " (ждали «" + want + "»)"));
    }
    [STAThread] public static void Main(string[] a) {
        string here = a[0];
        Application.EnableVisualStyles();
        StartMenu m = new StartMenu(here, "проверка");
        Timer t = new Timer(); t.Interval = 2000; int step = 0;
        Dictionary<string, string> jur = new Dictionary<string, string>();
        t.Tick += delegate {
            step++;
            if (step == 1) {
                jur["kp"] = "11118"; jur["nab"] = "26"; jur["dog_name"] = "ООО «Тестстрой»"; jur["obekt"] = "Нераспроданные квартиры д. Макетино";
                jur["adres"] = "д. Макетино, ул. Полевая, д. 10, кв. 53"; jur["ls"] = "052950737";
                jur["pu"] = "CE318BY S31 146|80500001|2026-2|000000.00\nCE318BY S31 149|80500002|2026-2|000002.99";
                m.OpenUdalenie(m, jur, null);
                return;
            }
            UdalenieForm u = (UdalenieForm)F(m, "udal");
            RowList potr = (RowList)F(u, "potr"), pu = (RowList)F(u, "pu");
            if (step == 2) {
                Console.WriteLine("--- из перевода: 2 счётчика, 1 лицевой");
                Eq("строк потребителя", potr.Count.ToString(), "2");
                Eq("потребитель 2: лицевой пуст, адрес как у первого", potr.Cell(1, 0) + "|" + potr.Cell(1, 1), "|д. Макетино, ул. Полевая, д. 10, кв. 53");
                Console.WriteLine("   " + ((Label)F(u, "headSub")).Text);
                Console.WriteLine("   " + u.StatusText);
                potr.SetCell(1, 0, "052950745"); potr.SetCell(1, 1, "д. Макетино, ул. Полевая, д. 10, кв. 54");
                Dictionary<string, string> v = u.Compose();
                Eq("договоры", v["ДОГОВОРЫЛС"], "с собственниками заключены договоры на оказание услуги электроснабжения №052950737, №052950745");
                Eq("адреса", v["АДРЕСА"], "Расположенные по адресам: д. Макетино, ул. Полевая, д. 10, кв. 53 (л/с 052950737); д. Макетино, ул. Полевая, д. 10, кв. 54 (л/с 052950745)");
                Eq("ПУ", v["СЛЕДПУ"], "следующие ПУ");
                Eq("ПУ 2 с лицевым", v["ПУ"].Split('\n')[1], "CE318BY S31 149, № 80500002, г.п. 2026-2; показание; 000002.99 кВт*ч (л/с 052950745)");
                Console.WriteLine("--- один адрес у обоих");
                potr.SetCell(1, 1, "д. Макетино, ул. Полевая, д. 10, кв. 53");
                Eq("адрес", u.Compose()["АДРЕСА"], "Расположенный по адресу: д. Макетино, ул. Полевая, д. 10, кв. 53");
                Console.WriteLine("--- «+» в ПУ - строка потребителя");
                ((Button)F(pu, "add")).PerformClick();
                Eq("строк потребителя", potr.Count.ToString(), "3");
                string file = u.Save(false, false);
                Console.WriteLine("   сохранена: " + (file != null ? Path.GetFileName(file) : "НЕТ"));
                Console.WriteLine("--- из справки: лицевой и адрес каждого ПУ");
                Dictionary<string, string> s = new Dictionary<string, string>();
                s["pu_n"] = "2"; s["pu1_ls"] = "052950737"; s["pu1_adres"] = "д. Макетино, ул. Полевая, д. 10, кв. 53"; s["pu1_tip"] = "CE318BY"; s["pu1_zav"] = "80500001";
                s["pu2_ls"] = "052950745"; s["pu2_adres"] = "д. Макетино, ул. Полевая, д. 10, кв. 54"; s["pu2_tip"] = "CE318BY"; s["pu2_zav"] = "80500002";
                u.FromData(jur, s);
                Eq("потребители", potr.Value.Replace("\n", " / "), "052950737|д. Макетино, ул. Полевая, д. 10, кв. 53 / 052950745|д. Макетино, ул. Полевая, д. 10, кв. 54");
                Eq("лицевые (как раньше)", u.V("ls"), "052950737, 052950745");
                Console.WriteLine("--- старая сохранённая (до 30.11)");
                string dd = UdalenieForm.DataFolder(here);
                Directory.CreateDirectory(dd);
                string old = Path.Combine(dd, "старая.txt");
                File.WriteAllText(old, "kp=11118\r\nls=052950737, 052950745\r\nadres=д. Макетино, ул. Полевая, д. 10, кв. 53\r\npu=CE318BY|1|2026-2|0\r\n", new System.Text.UTF8Encoding(true));
                u.LoadSaved(old);
                Eq("строки из старой", potr.Value.Replace("\n", " / "), "052950737|д. Макетино, ул. Полевая, д. 10, кв. 53 / 052950745|д. Макетино, ул. Полевая, д. 10, кв. 53");
                File.Delete(old);
                Console.WriteLine(bad == 0 ? "ВСЁ ОК" : "ОШИБОК: " + bad);
                return;
            }
            t.Stop(); Environment.Exit(0);
        };
        t.Start(); Application.Run(m);
    }
}
