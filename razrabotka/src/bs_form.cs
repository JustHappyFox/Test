// ==== БЛОК ФОРМЫ БС (исходник - razrabotka/src/bs_form.cs; здесь не править - вставляется скриптом inject.py) ====
// Пакет документов юр лица (объект вроде базовой станции): справка для производства расчетов, акт приемки приборов учёта,
// доп. соглашение (Приложение 3), наряд на включение, «потери» (Приложение 8 - технологический расход по линии 0,4 кВ).
// Одна форма: данные вводятся один раз и расходятся по всем документам (шаблоны bs_*.docx рядом с программой).
// Пакет - в папку «БС\<название пакета>» (все 5 файлов или выбранные), данные - «БС\данные\<название>.txt» (открыть заново,
// пломбы - в отчёты пломб).

// Таблица строк с «+»: у каждой строки свои поля (текст или список с вариантами); значение - строки через \n, поля через |
public class RowList : Panel {
    public readonly string[] Caps;
    readonly int[] widths;            // ширина поля в знаках; 0 - делят остаток
    readonly bool[] combo;
    readonly List<string>[] items;
    readonly string[] defaults;
    class Row { public Control[] Cells; public Label[] Heads; public Button Remove; }
    readonly List<Row> rows = new List<Row>();
    readonly Label[] heads;
    readonly Button add = new Button();
    bool quiet, ready;                // ready - конструктор закончен (раскладка раньше - не нужна)
    public event EventHandler Changed;
    public event EventHandler Resized;
    public delegate void CellEdit(int row, int col);
    public event CellEdit Edited;      // поле строки поменяли руками (для подстановок вроде r0 по марке кабеля)
    // 15.12: тип счётчика по частям, как в договоре: в списке поля первая строка «Выбрать по частям…» - окно модель -> корпус ->
    // модификация (справочник [Счётчики]); выбранный полный тип встаёт в поле
    public delegate string Picker(string current);
    public const string PickText = "Выбрать по частям (модель, корпус, модификация)…";
    readonly Picker[] pickers;

    public RowList(string[] caps, int[] widths, bool[] combo, string[] defaults) {
        Caps = caps;
        this.widths = widths;
        this.combo = combo;
        this.defaults = defaults;
        items = new List<string>[caps.Length];
        for (int i = 0; i < caps.Length; i++) items[i] = new List<string>();
        pickers = new Picker[caps.Length];
        BackColor = Color.Transparent;
        heads = new Label[caps.Length];
        for (int i = 0; i < caps.Length; i++) {
            Label l = Ui.Caption(caps[i]);
            l.AutoEllipsis = true;
            heads[i] = l;
            Controls.Add(l);
        }
        add.Text = "+";
        add.Font = St.Bold;
        add.FlatStyle = FlatStyle.Flat;
        add.FlatAppearance.BorderColor = St.Accent;
        add.ForeColor = St.Link;
        add.BackColor = St.Surface;
        add.UseVisualStyleBackColor = false;
        add.Cursor = Cursors.Hand;
        add.Click += delegate { AddRow(true); Relayout(); Fire(); rows[rows.Count - 1].Cells[0].Focus(); };
        Controls.Add(add);
        AddRow(true);
        ready = true;
        PerformLayout();
    }

    int RowH { get { return Ui.InputHeightCached; } }
    int CapH { get { return St.Small.Height + 3; } }
    public int NeededHeight { get { return HeightFor(Width); } }

    // узко (нетбук): строка таблицы - в две линии, у каждой линии свои подписи (иначе поля ужимаются до нечитаемых)
    int split;                        // с какого поля вторая линия; 0 - одна линия
    int Block { get { return 2 * (CapH + RowH) + 6 + 12; } }
    public int HeightFor(int width) {
        int s = SplitFor(width);
        return s > 0 ? rows.Count * Block - 12 : CapH + rows.Count * (RowH + 6) - 6;
    }

    int Natural(int i) { return widths[i] > 0 ? (int)(widths[i] * Grid.CharW + 10) : 150; }

    // 0 - всё влезает в одну линию (с небольшим ужатием); иначе - номер поля, с которого вторая линия (линии примерно поровну)
    int SplitFor(int width) {
        if (Caps.Length < 6 || width <= 0) return 0;
        int gap = 6, bw = RowH, total = 0;
        for (int i = 0; i < Caps.Length; i++) total += Natural(i);
        int avail = width - gap * Caps.Length - bw * 2 - gap;
        if (total * 0.85 <= avail) return 0;
        int best = Caps.Length / 2, bestMax = int.MaxValue, run = 0;
        for (int s = 1; s < Caps.Length; s++) {
            run += Natural(s - 1);
            int m = Math.Max(run, total - run);
            if (m < bestMax) { bestMax = m; best = s; }
        }
        return best;
    }

    // поля [from, to) в линию шириной avail: свои ширины, широкие делят остаток, не влезает - ужать
    int[] Line(int from, int to, int avail) {
        int n = to - from, fixedW = 0, fills = 0;
        int[] px = new int[n];
        for (int i = 0; i < n; i++) { if (widths[from + i] > 0) { px[i] = Natural(from + i); fixedW += px[i]; } else fills++; }
        int minFill = 150 * fills;
        if (fixedW > 0 && fixedW > avail - minFill) {
            double k = Math.Max(0.4, (avail - minFill) / (double)fixedW);
            fixedW = 0;
            for (int i = 0; i < n; i++) if (widths[from + i] > 0) { px[i] = Math.Max(28, (int)(px[i] * k)); fixedW += px[i]; }
        }
        int rest = avail - fixedW;
        for (int i = 0; i < n; i++) if (widths[from + i] <= 0) px[i] = Math.Max(60, fills > 0 ? rest / fills : 60);
        return px;
    }
    public int Count { get { return rows.Count; } }

    public void SetPicker(int col, Picker p) { pickers[col] = p; SetItems(col, items[col]); }

    List<string> ItemsFor(int col) {
        if (pickers[col] == null) return items[col];
        List<string> r = new List<string>();
        r.Add(PickText);
        foreach (string x in items[col]) if (x != PickText) r.Add(x);
        return r;
    }

    public void SetItems(int col, List<string> list) {
        items[col] = new List<string>(list);
        items[col].Remove(PickText);
        quiet = true;
        try {
            foreach (Row r in rows) {
                Combo c = r.Cells[col] as Combo;
                if (c == null) continue;
                string t = c.Text;
                c.SetItems(ItemsFor(col));
                if (c.Text != t) c.Text = t;
            }
        } finally { quiet = false; }
    }

    Row AddRow(bool withDefaults) {
        Row r = new Row();
        r.Cells = new Control[Caps.Length];
        for (int i = 0; i < Caps.Length; i++) {
            Control c;
            if (combo[i]) { Combo cb = new Combo(true, false); cb.SetItems(ItemsFor(i)); c = cb; }
            else c = Ui.Text(1);
            if (withDefaults && defaults != null && i < defaults.Length && defaults[i] != null) c.Text = defaults[i];
            Control cc = c;
            int col = i;
            Row row = r;
            string last = c.Text;
            bool picking = false;
            EventHandler h = delegate {
                // «Выбрать по частям…»: в поле - прежнее значение, окно выбора - после события (менять текст списка в его событии нельзя)
                if (pickers[col] != null && cc.Text == PickText) {
                    if (picking) return;
                    picking = true;
                    string prev = last;
                    MethodInvoker open = delegate {
                        try {
                            quiet = true;
                            // выбор строки сбросить: иначе повторный выбор «по частям» (та же строка списка) не даёт события
                            try { ComboBox cbx = cc as ComboBox; if (cbx != null) cbx.SelectedIndex = -1; cc.Text = prev; } finally { quiet = false; }
                            string got = pickers[col](prev);
                            if (got != null && got.Trim().Length > 0) cc.Text = got.Trim();
                        } finally { picking = false; }
                    };
                    if (IsHandleCreated) BeginInvoke(open); else open();
                    return;
                }
                last = cc.Text;
                if (quiet) return;
                if (Edited != null) Edited(rows.IndexOf(row), col);
                Fire();
            };
            c.TextChanged += h;
            if (c is ComboBox) ((ComboBox)c).SelectedIndexChanged += h;
            cc.Enter += delegate { cc.BackColor = St.Focus; };
            cc.Leave += delegate { cc.BackColor = St.Input; };
            r.Cells[i] = c;
            Controls.Add(c);
        }
        r.Heads = new Label[Caps.Length];
        for (int i = 0; i < Caps.Length; i++) {
            Label l = Ui.Caption(Caps[i]);
            l.AutoEllipsis = true;
            l.Visible = false;
            r.Heads[i] = l;
            Controls.Add(l);
        }
        r.Remove = new Button();
        r.Remove.Text = "×";
        r.Remove.Font = St.Bold;
        r.Remove.FlatStyle = FlatStyle.Flat;
        r.Remove.FlatAppearance.BorderColor = St.InputBorder;
        r.Remove.ForeColor = St.Hint;
        r.Remove.BackColor = St.Surface;
        r.Remove.UseVisualStyleBackColor = false;
        r.Remove.Cursor = Cursors.Hand;
        r.Remove.TabStop = false;
        Row me = r;
        r.Remove.Click += delegate { RemoveRow(me); };
        Controls.Add(r.Remove);
        rows.Add(r);
        return r;
    }

    void RemoveRow(Row r) {
        if (rows.Count == 1) {
            quiet = true;
            try { for (int i = 0; i < r.Cells.Length; i++) r.Cells[i].Text = defaults != null && i < defaults.Length && defaults[i] != null ? defaults[i] : ""; }
            finally { quiet = false; }
        } else {
            rows.Remove(r);
            foreach (Control c in r.Cells) { Controls.Remove(c); c.Dispose(); }
            foreach (Control c in r.Heads) { Controls.Remove(c); c.Dispose(); }
            Controls.Remove(r.Remove);
            r.Remove.Dispose();
            Relayout();
        }
        Fire();
    }

    void Relayout() {
        PerformLayout();
        if (Resized != null) Resized(this, EventArgs.Empty);
    }

    void Fire() { if (!quiet && Changed != null) Changed(this, EventArgs.Empty); }

    protected override void OnLayout(LayoutEventArgs e) {
        base.OnLayout(e);
        if (!ready) return;
        int h = RowH, gap = 6, w = ClientSize.Width, bw = h;
        int was = split;
        split = SplitFor(w);
        if (split > 0) {
            // две линии: [0, split) - с кнопками «×», «+»; [split, n) - под ней, у каждой линии свои подписи
            foreach (Label l in heads) l.Visible = false;
            int[] a = Line(0, split, w - gap * split - bw * 2 - gap), b = Line(split, Caps.Length, w - gap * (Caps.Length - split));
            for (int r = 0; r < rows.Count; r++) {
                int y = r * Block, cx = 0;
                for (int i = 0; i < split; i++) {
                    rows[r].Heads[i].Visible = true;
                    rows[r].Heads[i].SetBounds(cx, y, a[i], CapH);
                    rows[r].Cells[i].SetBounds(cx, y + CapH, a[i], h);
                    cx += a[i] + gap;
                }
                rows[r].Remove.SetBounds(cx, y + CapH, bw, h);
                if (r == rows.Count - 1) add.SetBounds(cx + bw + gap, y + CapH, bw, h);
                int y2 = y + CapH + h + 6;
                cx = 0;
                for (int i = split; i < Caps.Length; i++) {
                    rows[r].Heads[i].Visible = true;
                    rows[r].Heads[i].SetBounds(cx, y2, b[i - split], CapH);
                    rows[r].Cells[i].SetBounds(cx, y2 + CapH, b[i - split], h);
                    cx += b[i - split] + gap;
                }
            }
            if (was != split && Resized != null && IsHandleCreated) BeginInvoke((MethodInvoker)delegate { if (Resized != null) Resized(this, EventArgs.Empty); });
            return;
        }
        foreach (Label l in heads) l.Visible = true;
        foreach (Row rr in rows) foreach (Label l in rr.Heads) l.Visible = false;
        if (was != split && Resized != null && IsHandleCreated) BeginInvoke((MethodInvoker)delegate { if (Resized != null) Resized(this, EventArgs.Empty); });
        int fixedW = 0, fills = 0;
        int[] px = new int[Caps.Length];
        for (int i = 0; i < Caps.Length; i++) {
            if (widths[i] > 0) { px[i] = (int)(widths[i] * Grid.CharW + 10); fixedW += px[i]; } else fills++;
        }
        // не влезает - узкие поля ужимаются поровну, широкому (тип счётчика, марка кабеля) остаётся не меньше 150 точек
        int avail = w - gap * Caps.Length - bw * 2 - gap, minFill = 150 * fills;
        if (fixedW > 0 && fixedW > avail - minFill) {
            double k = Math.Max(0.4, (avail - minFill) / (double)fixedW);
            fixedW = 0;
            for (int i = 0; i < Caps.Length; i++) if (widths[i] > 0) { px[i] = Math.Max(28, (int)(px[i] * k)); fixedW += px[i]; }
        }
        int rest = avail - fixedW;
        for (int i = 0; i < Caps.Length; i++) if (widths[i] <= 0) px[i] = Math.Max(60, fills > 0 ? rest / fills : 60);
        int x = 0;
        for (int i = 0; i < Caps.Length; i++) { heads[i].SetBounds(x, 0, px[i], CapH); x += px[i] + gap; }
        for (int r = 0; r < rows.Count; r++) {
            int y = CapH + r * (h + gap);
            x = 0;
            for (int i = 0; i < Caps.Length; i++) { rows[r].Cells[i].SetBounds(x, y, px[i], h); x += px[i] + gap; }
            rows[r].Remove.SetBounds(x, y, bw, h);
            if (r == rows.Count - 1) add.SetBounds(x + bw + gap, y, bw, h);
        }
    }

    public string Cell(int row, int col) { return row < rows.Count ? rows[row].Cells[col].Text.Trim() : ""; }

    public void SetCell(int row, int col, string v) {
        if (row >= rows.Count) return;
        Control c = rows[row].Cells[col];
        if (c.Text == v) return;
        quiet = true;
        try { c.Text = v; } finally { quiet = false; }
    }

    // строка пустая - все поля пусты или как по умолчанию
    public bool Empty(int row) {
        for (int i = 0; i < Caps.Length; i++) {
            string d = defaults != null && i < defaults.Length && defaults[i] != null ? defaults[i] : "";
            if (Cell(row, i).Length > 0 && Cell(row, i) != d) return false;
        }
        return true;
    }

    public string Value {
        get {
            List<string> lines = new List<string>();
            for (int r = 0; r < rows.Count; r++) {
                string[] c = new string[Caps.Length];
                for (int i = 0; i < Caps.Length; i++) c[i] = Cell(r, i).Replace("|", "/").Replace("\r", "").Replace("\n", " ");
                lines.Add(string.Join("|", c));
            }
            return string.Join("\n", lines.ToArray());
        }
        set {
            quiet = true;
            try {
                while (rows.Count > 1) {
                    Row r = rows[rows.Count - 1];
                    rows.Remove(r);
                    foreach (Control c in r.Cells) { Controls.Remove(c); c.Dispose(); }
                    foreach (Control c in r.Heads) { Controls.Remove(c); c.Dispose(); }
                    Controls.Remove(r.Remove);
                    r.Remove.Dispose();
                }
                // \r - из сохранённого файла (перевод строки CRLF): в последней ячейке строки он остался бы хвостом
                string[] lines = (value ?? "").Replace("\r", "").Split('\n');
                for (int k = 0; k < lines.Length; k++) {
                    if (k > 0) AddRow(false);
                    string[] c = lines[k].Split('|');
                    for (int i = 0; i < Caps.Length; i++)
                        rows[k].Cells[i].Text = i < c.Length ? c[i] : (k == 0 && lines[k].Length == 0 && defaults != null && i < defaults.Length && defaults[i] != null ? defaults[i] : "");
                }
            } finally { quiet = false; }
            Relayout();
        }
    }
}

// 15.12: тип счётчика по частям в таблицах ПУ (пакет юр лица, справка юр, справка в РГ) - как в договоре и справке:
// модель -> корпус -> модификация из справочника [Счётчики], в конце каждого списка «свое»; полный тип собирается сам, его можно поправить
public static class MeterPickDialog {
    public static string Ask(IWin32Window owner, Lists lists, string current) {
        using (Form f = new Form()) {
            f.Text = "Тип счётчика по частям";
            f.Font = St.Base;
            f.BackColor = St.Surface;
            f.FormBorderStyle = FormBorderStyle.FixedDialog;
            f.StartPosition = FormStartPosition.CenterParent;
            f.MaximizeBox = f.MinimizeBox = false;
            f.ShowInTaskbar = false;
            f.ClientSize = new Size(560, 330);
            Label help = Ui.Caption("Как в договоре: выберите модель, корпус и модификацию (справочник [Счётчики]); «свое» - вписать своё. " +
                "Полный тип собирается сам - его можно поправить.");
            help.SetBounds(16, 10, 528, 44);
            help.TextAlign = ContentAlignment.TopLeft;
            f.Controls.Add(help);
            Combo model = new Combo(true, false), korpus = new Combo(true, false), modif = new Combo(true, false);
            TextBox tip = Ui.Text(1);
            string[] caps = { "Модель", "Тип корпуса", "Модификация", "Полный тип (в документ)" };
            Control[] ctl = { model, korpus, modif, tip };
            for (int i = 0; i < ctl.Length; i++) {
                Label l = Ui.Caption(caps[i]);
                l.SetBounds(16, 62 + i * 50, 528, 20);
                ctl[i].SetBounds(16, 82 + i * 50, 528, Ui.InputHeightCached);
                f.Controls.Add(l); f.Controls.Add(ctl[i]);
            }
            MeterPick pick = new MeterPick(lists, model, korpus, modif, tip);
            string cur = (current ?? "").Trim();
            if (cur == RowList.PickText) cur = "";
            MeterType known = pick.Known(cur);
            if (known != null) { model.Text = known.Model; korpus.Text = known.Case; modif.Text = known.Mod; }
            tip.Text = cur;
            pick.Loaded();
            Combo[] parts = { model, korpus, modif };
            for (int i = 0; i < parts.Length; i++) {
                int lv = i;
                EventHandler h = delegate { pick.Changed(lv); };
                parts[i].TextChanged += h;
                parts[i].SelectedIndexChanged += h;
            }
            Button ok = Ui.Button("Поставить", true), no = Ui.Button("Отмена", false);
            ok.SetBounds(f.ClientSize.Width - 16 - 130 - 8 - 110, f.ClientSize.Height - 16 - 34, 130, 34);
            no.SetBounds(f.ClientSize.Width - 16 - 110, f.ClientSize.Height - 16 - 34, 110, 34);
            ok.DialogResult = DialogResult.OK;
            no.DialogResult = DialogResult.Cancel;
            f.AcceptButton = ok;
            f.CancelButton = no;
            f.Controls.Add(ok); f.Controls.Add(no);
            f.Shown += delegate { model.Focus(); };
            if (f.ShowDialog(owner) != DialogResult.OK) return null;
            string r = tip.Text.Trim();
            return r.Length > 0 ? r : null;
        }
    }
}

public class BsForm : Form {
    readonly string here;
    readonly Lists lists;
    readonly Memory memory;
    readonly Dictionary<string, Control> inp = new Dictionary<string, Control>();
    readonly List<Card> cards = new List<Card>();
    readonly Panel content = new Panel();
    readonly Label head = new Label(), headSub = new Label(), status = new Label(), shemaNote = new Label(), kabelNote = new Label(), potNote = new Label(), obNote = new Label(), trNote = new Label();
    readonly ToolTip tip = new ToolTip();
    public StartMenu Home;
    public Form Back;
    bool loading, dirty;
    string aktWas = "", autoVid = "";
    int obLen, puCount = 1;
    string savedName;
    RowList pu, moshn, linii, trafo2;     // trafo2 - 30.11: ещё трансформаторы (Т-2, Т-3 ...)
    // 15.12: пломбы - в строке своего счётчика: столбцы pu в конце (0-11 - данные счётчика, их номера заняты)
    const int PlKK = 12, PlVA = 13, PlDr = 14;
    readonly Label plNote = new Label();
    readonly Dictionary<string, string> autos = new Dictionary<string, string>();
    static readonly string[] Composed = { "adres", "adres_kr", "obekt_full", "obekt_adres", "potr", "plomby", "minus", "paket", "inzh_fio", "liniya", "mesto", "akt_dop" };
    static readonly string[] AddrKeys = { "obl", "rayon", "selsovet", "np_tip", "np", "ulica_tip", "ulica", "dom" };
    // документы пакета: ключ галочки, шаблон, имя файла в папке пакета
    public static readonly string[][] Docs = {
        new string[] { "doc_spr", "bs_spravka.docx", "Справка для производства расчетов" },
        new string[] { "doc_akt", "bs_akt.docx", "Акт приемки приборов учета" },
        new string[] { "doc_dop", "bs_dopsogl.docx", "Доп. соглашение" },
        new string[] { "doc_nar", "bs_naryad.docx", "Наряд" },
        new string[] { "doc_pot", "bs_poteri.docx", "Потери (Приложение 8)" } };
    static readonly string[] Months = { "января", "февраля", "марта", "апреля", "мая", "июня", "июля", "августа", "сентября", "октября", "ноября", "декабря" };
    // обязательные поля: ключ, подпись, раздел
    readonly List<string[]> fieldList = new List<string[]>();
    Dictionary<string, bool> requiredSet;
    static readonly string[] DefaultRequired = { "dog_nom", "abonent", "obekt", "np", "dom", "pitanie", "liniya", "mesto", "inzh", "nach", "pu", "moshn", "linii", "shema" };

    public bool Unsaved { get { return dirty; } }
    public static string Folder(string here) { return Path.Combine(here, "БС"); }
    public static string DataFolder(string here) { return Path.Combine(Folder(here), "данные"); }

    public BsForm(string here) {
        Load += delegate { St.Dress(this); };
        this.here = here;
        lists = new Lists(Path.Combine(here, "spravochniki.txt"));
        memory = Memory.For(Path.Combine(here, "nastroiki.txt"));
        Text = "Пакет документов юр лица";
        Font = St.Base;
        BackColor = St.Back;
        StartPosition = FormStartPosition.CenterScreen;
        Rectangle wa = Screen.PrimaryScreen.WorkingArea;
        Size = new Size(Math.Min(1240, wa.Width), Math.Min(880, wa.Height));
        MinimumSize = new Size(900, 560);
        Load += delegate { St.Fit(this); };
        KeyPreview = true;
        try { Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath); } catch { }
        BuildCards();
        content.Dock = DockStyle.Fill;
        content.AutoScroll = true;
        content.BackColor = St.Back;
        foreach (Card c in cards) content.Controls.Add(c.Panel);
        content.Resize += delegate { LayoutCards(); };
        Controls.Add(content);
        Controls.Add(BuildHeader());
        Controls.Add(BuildBottom());
        Controls.Add(BuildNav());
        FillLists();
        LoadRequired();
        Clear();
        Shown += delegate { LayoutCards(); FillLists(); };
        Activated += delegate {
            if (!lists.Changed()) return;
            try { lists.Load(); FillLists(); } catch { }
        };
        KeyDown += delegate(object s, KeyEventArgs e) {
            if (e.Control && e.KeyCode == Keys.S) { e.SuppressKeyPress = true; Save(true, true); }
            else if (e.Control && e.KeyCode == Keys.P) { e.SuppressKeyPress = true; Preview(); }
            else if (e.KeyCode == Keys.Escape) { e.SuppressKeyPress = true; GoBack(); }
            else if (e.KeyCode == Keys.Enter && !e.Control && !e.Alt) {
                Control a = ActiveControl;
                if (a == null || (a is TextBox && ((TextBox)a).Multiline) || a is Button) return;
                if (a is ComboBox && ((ComboBox)a).DroppedDown) return;
                e.SuppressKeyPress = true;
                SelectNextControl(a, true, true, true, true);
            }
        };
        FormClosing += delegate(object s, FormClosingEventArgs e) {
            if (Home != null && e.CloseReason == CloseReason.UserClosing) { e.Cancel = true; GoBack(); }
        };
    }

    // ---------- поля ----------

    TextBox T(string key, string cue) {
        TextBox t = Ui.Text(1);
        Reg(key, t);
        if (cue != null) t.HandleCreated += delegate { Ui.Cue(t, cue); };
        return t;
    }

    Combo C(string key, string cue) {
        Combo c = new Combo(true, false);
        Reg(key, c);
        if (cue != null) c.HandleCreated += delegate { Ui.Cue(c, cue); };
        return c;
    }

    CheckBox X(string key, string text) {
        CheckBox c = new CheckBox();
        c.Text = text;
        c.Font = St.Base;
        c.ForeColor = St.Text;
        c.BackColor = Color.Transparent;
        c.Cursor = Cursors.Hand;
        Reg(key, c);
        return c;
    }

    DateBox D(string key) {
        DateBox d = new DateBox();
        Reg(key, d);
        return d;
    }

    void Reg(string key, Control c) {
        inp[key] = c;
        c.Name = key;
        EventHandler h = delegate {
            if (loading) return;
            Crash.Mark("БС, поле " + key);
            dirty = true;
            OnChanged(key);
            RefreshState();
        };
        if (c is Seg) ((Seg)c).Changed += h;
        else if (c is ComboBox) { ((ComboBox)c).TextChanged += h; ((ComboBox)c).SelectedIndexChanged += h; }
        else if (c is DateBox) ((DateBox)c).ValueChanged += h;
        else if (c is CheckBox) ((CheckBox)c).CheckedChanged += delegate { Enable(); h(c, EventArgs.Empty); };
        else c.TextChanged += h;
        if (c is TextBox || c is ComboBox) {
            c.Enter += delegate { c.BackColor = St.Focus; };
            c.Leave += delegate { c.BackColor = c.Enabled ? St.Input : St.Disabled; };
        }
        if (c is ComboBox) {
            // длинное значение: после ухода из поля и при смене ширины видно начало строки
            c.Leave += delegate { StartOf((ComboBox)c); };
            c.SizeChanged += delegate { if (IsHandleCreated) BeginInvoke(new MethodInvoker(delegate { StartOf((ComboBox)c); })); };
        }
        if (key == "obekt") c.Leave += delegate { if (!loading) ObjectLine(); };
        if (key == "np" || key == "ulica") c.Leave += delegate { string v = c.Text.Trim(); if (v.Length > 0 && Up(v) != v) c.Text = Up(v); };
    }

    void Field(string key, string caption, string card) { fieldList.Add(new string[] { key, caption, card }); }

    public string V(string key) {
        if (key == "pu") return pu.Value;
        if (key == "moshn") return moshn.Value;
        if (key == "linii") return linii.Value;
        if (key == "trafo2") return trafo2.Value;
        int pc = PlCol(key);
        if (pc >= 0) return pu.Cell(0, pc);
        Control c;
        if (!inp.TryGetValue(key, out c)) return "";
        if (c is Seg) return ((Seg)c).Value;
        if (c is DateBox) return ((DateBox)c).Text2;
        if (c is CheckBox) return ((CheckBox)c).Checked ? "1" : "";
        return c.Text.Trim();
    }

    public void SetV(string key, string v) {
        v = v ?? "";
        if (key == "pu") { pu.Value = v; PlNote(); if (!loading) { Compose("plomby"); RefreshState(); } return; }
        if (key == "moshn") { moshn.Value = v; if (!loading) RefreshState(); return; }
        if (key == "linii") { linii.Value = v; KabelNote(); PotNote(); if (!loading) { Compose("liniya"); RefreshState(); } return; }
        if (key == "trafo2") { trafo2.Value = v; TrNote(); PotNote(); return; }
        int pc = PlCol(key);
        if (pc >= 0) {
            pu.SetCell(0, pc, v);
            PlNote();
            if (!loading) { dirty = true; Compose("plomby"); RefreshState(); }
            return;
        }
        Control c;
        if (!inp.TryGetValue(key, out c)) return;
        if (c is Seg) ((Seg)c).Value = v;
        else if (c is CheckBox) ((CheckBox)c).Checked = v == "1";
        else if (c is DateBox) {
            DateTime d;
            if (DateTime.TryParseExact(v, "dd.MM.yyyy", CultureInfo.InvariantCulture, DateTimeStyles.None, out d)) ((DateBox)c).Value = d;
        } else if (c is Combo) ((Combo)c).Value = v;
        else c.Text = v;
    }

    // 15.12: общих полей пломб больше нет; старые ключи (пакеты прежних версий, сценарии заполнения) - пломбы первого счётчика
    static int PlCol(string key) {
        if (key == "plomba_klemm") return PlKK;
        if (key == "plomba_vvod") return PlVA;
        if (key == "plomba_drugoe") return PlDr;
        return -1;
    }

    Cell F(string caption, Control c, int chars) {
        Cell x = Cell.F(caption, c, chars == 0 ? 4 : 1);
        x.W = chars;
        return x;
    }

    // ---------- разделы ----------

    void BuildCards() {
        Card c = new Card("Договор и абонент", "юр лицо: договор, наименование, телефон", 4);
        cards.Add(c);
        c.Grid.Row(F("Договор №", T("dog_nom", "11098"), 10), F("от (дата договора)", D("dog_data"), 14), F("Карточка № (если есть)", T("kart", null), 8),
            F("Абонент (наименование юр лица)", C("abonent", "ООО «...»"), 0), F("Телефон абонента", T("tel", "+375 29 ..."), 18));
        // 10.12: доп. соглашение - «в лице ..., действующего на основании ...» со стороны абонента (из бумаг, слово в слово); пусто - линии
        c.Grid.Row(F("Доп. соглашение: абонент «в лице» (кого - как в бумагах)", T("ds_lico", null), 0),
            F("«действующего на основании»", T("ds_osnov", null), 0));
        Field("dog_nom", "Договор №", c.Name); Field("dog_data", "Дата договора", c.Name); Field("abonent", "Абонент", c.Name); Field("tel", "Телефон", c.Name);

        c = new Card("Объект", "строка объекта из бумаг - вставьте целиком: наименование, адрес и код разойдутся по полям сами", 4);
        cards.Add(c);
        // 25.11: кода объектов у пользователя нет - строку объекта переносят из бумаг как есть (код в ней то есть, то нет).
        // Вставили строку «... по адресу: ... (код)» - наименование, адрес по частям и код в скобках разбираются сами;
        // по наименованию определяется вид объекта (БС, ЭЗС), а он подставляет характер деятельности, тариф, точку учёта, режим
        c.Grid.Row(F("Объект - строка из бумаг как есть (можно вместе с адресом и кодом)", C("obekt", "вставьте строку объекта из письма или акта"), 0));
        obNote.Font = St.Small;
        obNote.ForeColor = St.Hint;
        c.Grid.Row(F(null, obNote, 0));
        c.Grid.Row(F("Вид объекта (определится сам по наименованию)", C("vid_obekta", null), 30),
            F("Код / вид сооружения (если есть в бумагах)", C("kod", "в бумагах нет - пусто"), 0));
        c.Grid.Row(F("Область", C("obl", null), 16), F("Район", C("rayon", null), 14), F("Сельсовет", C("selsovet", null), 16),
            F("Тип н.п.", C("np_tip", null), 7), F("Населённый пункт", C("np", null), 0));
        c.Grid.Row(F("Тип улицы", C("ulica_tip", null), 7), F("Улица", C("ulica", null), 22),
            F("Дом (или «в районе дома №43»)", T("dom", null), 0));
        c.Grid.Row(F("Адрес полностью (справка, акт, доп. соглашение, потери; можно вставить из бумаг - разберётся по частям)", T("adres", null), 0));
        inp["adres"].Leave += delegate { AdresByHand(); };
        c.Grid.Row(F("Адрес коротко (наряд)", T("adres_kr", null), 0));
        c.Grid.Row(F("Объект в справке, акте, потерях: «наименование по адресу: ...(код)»", T("obekt_full", null), 0));
        c.Grid.Row(F("Объект в доп. соглашении (ячейка таблицы)", T("obekt_adres", null), 0));
        // 24.11: не только БС - характер деятельности в акте приемки (п. 4) на выбор: базовая станция, зарядка электромобилей...
        c.Grid.Row(F("Характер деятельности (акт приемки, п. 4)", C("deyat", "электрическая энергия используется для ..."), 0));
        // 26.11 (правка пользователя в акте): у зарядных станций в п. 3 акта - тип зарядок, сколько колонок и коннекторов
        c.Grid.Row(F("ЭЗС: тип зарядок", C("ezs_tip", "Mode 3"), 12), F("Колонок", T("ezs_kol", null), 8), F("Коннекторов", T("ezs_kon", null), 10),
            F("Дополнение в конце п. 3 акта (для ЭЗС собирается само; можно своё)", T("akt_dop", null), 0));
        Field("obekt", "Объект", c.Name); Field("kod", "Код объекта", c.Name); Field("np", "Населённый пункт", c.Name); Field("dom", "Дом", c.Name);

        c = new Card("Электроснабжение", "по акту разграничения: откуда питание, дата акта, схема питания; место включения - для наряда", 4);
        cards.Add(c);
        c.Grid.Row(F("Питание от (подстанция)", C("pitanie", "КТПБ-4726"), 18), F("Акт разграничения от", D("data_razgr"), 14),
            F("Место включения (наряд; начало - из «Питание от», допишите секцию, рубильник)", C("mesto", "КТПБ-..., РУ-0,4 кВ, 2 секция, руб. 14"), 0));
        c.Grid.Row(F("Линия в акте, п. 3 (собирается сама из линий раздела «Схема учёта и потери»: вид, марка, длина, на чьём балансе)", T("liniya", null), 0));
        Button pick = Ui.Button("Выбрать схему…", false);
        pick.Name = "shemaPick";
        pick.Click += delegate { PickShema(); };
        tip.SetToolTip(pick, "Фото или скан схемы из акта разграничения (JPG, PNG) - встанет в «Потери» на место схемы");
        c.Grid.Row(F("Схема питания из акта разграничения (картинка)", T("shema", "файл JPG/PNG"), 0), F(" ", pick, 16));
        shemaNote.Font = St.Small;
        shemaNote.ForeColor = St.Hint;
        c.Grid.Row(F(null, shemaNote, 0));
        Field("shema", "Схема питания", c.Name);
        Field("pitanie", "Питание от", c.Name); Field("data_razgr", "Акт разграничения", c.Name); Field("liniya", "Линия в акте (п. 3)", c.Name); Field("mesto", "Место включения", c.Name);

        c = new Card("Схема учёта и потери", "учёт, трансформатор, линии от границы балансовой принадлежности до учёта - по ним «Потери (Приложение 8)» по ТКП 460-2017 и строка линии в акте", 4);
        cards.Add(c);
        Seg potU = new Seg("0,4 кВ", "6 кВ", "10 кВ");
        Reg("pot_u", potU);
        Seg potUchet = new Seg("прямой", "через ТТ", "через ТТ и ТН");
        Reg("pot_uchet", potUchet);
        Seg potAron = new Seg("полнофазная", "Арона");
        Reg("pot_aron", potAron);
        c.Grid.Row(F("Учёт на напряжении", potU, 22), F("Схема учёта", potUchet, 34), F("Счётчик к ТТ (табл. 6.2)", potAron, 24));
        Seg bal = new Seg("абонента", "РУП «МИНСКЭНЕРГО»");
        Reg("balans", bal);
        c.Grid.Row(F("Участок от границы до учёта на балансе (абонента - потери прибавляются, РУП - вычитаются)", bal, 40));
        c.Grid.Row(F("Трансформатор Т-1 (книга ТКП, табл. Б.1-Б.3, или по паспорту)", C("tr_tip", "нет"), 22), F("Uнт, кВ", T("tr_u", null), 6),
            F("Rт, Ом", T("tr_r", null), 7), F("Xт, Ом", T("tr_x", null), 7), F("ΔPхх, кВт", T("tr_dp", null), 8), F("ΔQхх, квар", T("tr_dq", null), 8));
        // 30.11: нового трансформатора нет в книге - данные из паспорта (с сайта завода) в свой справочник
        Button pass = Ui.Button("По паспорту…", false);
        pass.Name = "trPass";
        pass.Click += delegate { TrPassport(); };
        tip.SetToolTip(pass, "Трансформатора нет в книге ТКП (новые ТМГ, ТМГ12 и т.п.) - ввести данные из паспорта: программа посчитает Rт, Xт, ΔQхх и запомнит");
        trNote.Font = St.Small;
        trNote.ForeColor = St.Hint;
        c.Grid.Row(F(null, trNote, 0), F("Энергия Т-1 от (ПУ, линии)", T("tr_ot", "L3, L4, ПУ 9"), 18), F(" ", pass, 16));
        // 30.11: несколько трансформаторов (схемы 10 кВ «почти всегда»): Т-2, Т-3 ... - строками, данные по типу как у Т-1
        trafo2 = new RowList(new string[] { "Ещё трансформатор Т-2, Т-3… (тип)", "Uнт, кВ", "Rт, Ом", "Xт, Ом", "ΔPхх, кВт", "ΔQхх, квар", "Энергия от (ПУ, линии)" },
            new int[] { 0, 6, 7, 7, 8, 8, 18 },
            new bool[] { true, false, false, false, false, false, false },
            new string[] { null, null, null, null, null, null, null });
        trafo2.Name = "trafo2";
        Rows(trafo2);
        trafo2.Edited += delegate(int row, int col) { if (col == 0) Tr2For(row); TrNote(); PotNote(); };
        c.Grid.Row(F(null, trafo2, 0));
        linii = new RowList(new string[] { "Uн, кВ", "Марка, сечение", "L, км (или «44 м»)", "r0, Ом/км", "Rл, Ом", "x0, Ом/км", "q30, квар/км", "Энергия от (ПУ, Т-1, L..)" },
            new int[] { 6, 0, 8, 8, 9, 8, 9, 16 },
            new bool[] { true, true, false, false, false, false, false, false },
            new string[] { "0,4", null, null, null, null, null, null, null });
        linii.Name = "linii";
        Rows(linii);
        linii.Edited += delegate(int row, int col) { if (col == 2) Meters(row); if (col == 0 || col == 1) R0For(row); if (col <= 3) RFor(row); KabelNote(); Compose("liniya"); PotNote(); };
        c.Grid.Row(F(null, linii, 0));
        kabelNote.Font = St.Small;
        kabelNote.ForeColor = St.Hint;
        c.Grid.Row(F(null, kabelNote, 0));
        c.Grid.Row(F("Режим работы (d - табл. 6.5)", C("rezhim", null), 26), F("d", T("pot_d", null), 6),
            F("Потребители (tgφ - табл. 6.4)", C("tg_vid", null), 0), F("tgφ", T("pot_tg", null), 6));
        c.Grid.Row(F(null, X("pot_wp", "Реактивная - по показаниям счётчика"), 32), F(null, X("pot_chain", "Потери элемента - к энергии следующего (п. 4.12)"), 46),
            F(null, X("pot_react", "Считать реактивную составляющую"), 0));
        Label poprInfo = new Label();
        poprInfo.Text = "!";
        poprInfo.Font = St.Bold;
        poprInfo.ForeColor = St.Warn;
        poprInfo.Cursor = Cursors.Help;
        poprInfo.TextAlign = ContentAlignment.MiddleCenter;
        tip.SetToolTip(poprInfo, "Корректирующая поправка (ТКП 460-2017, п. 4.8, раздел 7): показания счётчика изменяются на величину потерь -\n" +
            "прибавляются, если участок от границы до учёта на балансе абонента, вычитаются - если на балансе РУП.\n" +
            "Применяется при расчётах всегда, для любой схемы. В документ строка «δWа = ΔWаΣ; W'а = Wа ± δWа»\n" +
            "добавляется только с этой галочкой (в образцах «Порядка расчета» её обычно не пишут).");
        tip.AutoPopDelay = 30000;
        c.Grid.Row(F(null, X("pot_popr", "Строка с корректирующей поправкой"), 36), F(null, poprInfo, 2),
            F(null, X("pot_num", "Формулы ещё и с подставленными числами"), 0));
        potNote.Font = St.Small;
        potNote.ForeColor = St.Caption;
        c.Grid.Row(F("Проверка за месяц: Wа, кВт·ч", T("pot_test", "35000"), 14), F(null, potNote, 0));
        Field("linii", "Линии (марка, L)", c.Name);

        c = new Card("Приборы учёта", "строка на каждый прибор учёта, «+» - ещё один; в справку, акт и доп. соглашение", 4);
        cards.Add(c);
        // показания - всегда цифрами: новый счётчик - нули по разрядности (Разр.: «6+2» - 6 целых и 2 после запятой -> 000000,00);
        // К расч - сам по ТТ и ТН («150/5» -> 30); разрядность запоминается по типу счётчика
        // 15.12: пломбы - в строке своего счётчика (столбцы в конце: КК, ВА, другие), в акт и в отчёт пломб - с этим счётчиком;
        // КК и ВА - по 10 знаков, «другие» - остаток линии (узкий экран: строка счётчика в две линии, пломбы - во второй)
        pu = new RowList(new string[] { "Точка учёта", "Тип счётчика", "№ счётчика", "U, В", "I, А", "Показания", "Пов. кв.", "Пов. год", "ТТ тока", "ТН", "К расч", "Разр.",
                "КК (пломбы)", "ВА (пломбы)", "Другие пломбы (ИК 333; ДСТП 444)" },
            new int[] { 8, 0, 11, 9, 7, 9, 5, 5, 10, 6, 4, 5, 10, 10, 0 },        // ТТ тока шире: «ТОП-0,66 150/5» (учёт с трансформаторами)
            new bool[] { true, true, false, true, true, false, true, false, false, false, false, true, false, false, false },
            new string[] { "ЩУЭ", null, null, "3х230/400", "5(100)", "000000,00", null, null, "-", "-", "1", "6+2", null, null, null });
        pu.Name = "pu";
        pu.SetPicker(1, delegate(string cur) { return MeterPickDialog.Ask(this, lists, cur); });
        // 05.12: объект без счётчика (светофор и т.п.) - расчёт по установленной мощности (раздел «Мощность»); в справке и доп. соглашении
        // вместо счётчика - «прибор учёта отсутствует». 10.12: пакет всегда целиком (все 5 документов) - галочки документов не трогает
        c.Grid.Row(F(null, X("bez_pu", "Без прибора учёта - расчёт по установленной мощности (нагрузка, Ки, время - в разделе «Мощность»)"), 0));
        // 10.12: в доп. соглашении «Место установки» бывает не как «точка учёта» акта (светофор: точка - «Контроллер», место - «РУ-0,4 кВ»)
        c.Grid.Row(F("Место установки в доп. соглашении (пусто - как точка учёта)", T("ds_mesto", null), 0));
        Rows(pu);
        pu.Edited += delegate(int row, int col) {
            if (col == 0 && row < moshn.Count && (moshn.Cell(row, 0).Length == 0 || lists.Get("БС: точка учёта").Contains(moshn.Cell(row, 0)))) moshn.SetCell(row, 0, pu.Cell(row, 0));
            if (col == 1) { TypeFill(row); RazrFor(row); }
            // 21.12: показания (col 5) - не на каждую клавишу: «0» сбрасывался в «000000,00» с курсором в начало, зоны «Т1 ...; Т2 ...»
            // стирались; пустые и без цифр - нулями по разрядности в документе (Compose)
            if (col == 1 || col == 11) ZerosFor(row);
            if (col == 8 || col == 9) KFor(row);
            if (col == 3 || col == 4 || col == 8) UchetFromPu(row);
        };
        pu.Changed += delegate { if (!loading) PuAdded(); PlNote(); };
        c.Grid.Row(F(null, pu, 0));
        c.Grid.Row(F(null, X("minus_on", "Строка в акте: «Данные прибора учёта № ... минусуются от данных прибора учёта № ...»"), 0));
        c.Grid.Row(F("минусуется ПУ №", T("minus_x", null), 14), F("от данных ПУ №", T("minus_y", null), 14), F("Строка в акте (собирается сама)", T("minus", null), 0));
        Field("pu", "Приборы учёта (тип и номер)", c.Name);

        c = new Card("Мощность", "расчёт по установленной мощности (справка, акт, доп. соглашение); строка на точку учёта", 4);
        cards.Add(c);
        moshn = new RowList(new string[] { "Нагрузка (точка учёта)", "Мощность", "Ки", "Время работы", "Выходные" },
            new int[] { 16, 10, 6, 14, 0 },
            new bool[] { true, true, true, true, true },
            new string[] { "ЩУЭ", null, "-", "24 ч/сут.", "Без выходных" });
        moshn.Name = "moshn";
        Rows(moshn);
        c.Grid.Row(F(null, moshn, 0));
        // 10.12: без счётчика - в доп. соглашении «всегда указывается разрешённая» мощность (по ТУ / акту разграничения)
        c.Grid.Row(F("Разрешённая мощность, кВт (без счётчика - в доп. соглашение)", T("razr_moshn", "1,5"), 24));
        Field("moshn", "Мощность", c.Name);

        // 15.12: номера пломб - в строке своего счётчика («Приборы учёта»: КК, ВА, другие); здесь - общее (маркировка, ток ВА) и строка в акт
        c = new Card("Пломбы", "в акт («Клемная крышка ... опломбирована пломбой ...») и в отчёт пломб - по счётчикам", 4);
        cards.Add(c);
        plNote.Font = St.Small;
        plNote.ForeColor = St.Hint;
        c.Grid.Row(F("Маркировка", C("plomba_marka", "МЭСБ"), 8), F("Ток ВА, А", C("va_tok", "63"), 6), F(null, plNote, 0));
        TextBox pl = Ui.Text(3);
        Reg("plomby", pl);
        c.Grid.Row(F("Пломбы в акте (собирается само по счётчикам: «тип № номер: пломбы»; можно поправить)", pl, 0));

        c = new Card("Доп. соглашение", "пункт 1, тарифная группа, ТРЭТ, примечание - варианты пополняются в справочнике", 4);
        cards.Add(c);
        c.Grid.Row(F("Пункт 1 соглашения", C("punkt1", null), 0));
        c.Grid.Row(F("Тарифная группа", C("tarif", null), 0), F("ТРЭТ", T("tret", null), 8), F("Примечание", T("prim", null), 16));

        c = new Card("Наряд", "наряд на включение (отключение): вид, причина, потребитель", 4);
        cards.Add(c);
        Seg vid = new Seg("включение", "отключение");
        Reg("vid", vid);
        c.Grid.Row(F("Наряд на", vid, 24), F("Причина", C("prichina", "Допуск"), 26), F("Потребитель в наряде (собирается сам)", T("potr", null), 0));
        c.Grid.Row(F("Объект в наряде (коротко)", T("obekt_kr", null), 0));

        c = new Card("Подписи и даты", "инженер и начальник - из справочника; даты документов", 4);
        cards.Add(c);
        c.Grid.Row(F("Инженер (Фамилия И.О.)", C("inzh", null), 18), F("Инженер полностью (акт)", T("inzh_fio", null), 0),
            F("Должность начальника", C("nach_dolzh", null), 16), F("Начальник (Фамилия И.О.)", C("nach", null), 16));
        c.Grid.Row(F("Данные ПУ на (справка)", D("data_pu"), 14), F("Дата подписей (справка)", D("data_podp"), 14), F("Дата акта", D("data_akt"), 14));
        Field("inzh", "Инженер", c.Name); Field("inzh_fio", "Инженер полностью", c.Name); Field("nach", "Начальник", c.Name);

        c = new Card("Документы", "что сформировать в папку пакета", 4);
        cards.Add(c);
        c.Grid.Row(F(null, X(Docs[0][0], Docs[0][2]), 26), F(null, X(Docs[1][0], Docs[1][2]), 26), F(null, X(Docs[2][0], Docs[2][2]), 0));
        c.Grid.Row(F(null, X(Docs[3][0], Docs[3][2]), 26), F(null, X(Docs[4][0], Docs[4][2]), 26));
        c.Grid.Row(F("Название пакета (папка в «БС»; собирается само)", T("paket", null), 0));
    }

    void Rows(RowList r) {
        r.Changed += delegate { if (loading) return; dirty = true; Compose("plomby"); RefreshState(); };
        r.Resized += delegate { LayoutCards(); };
    }

    void FillLists() {
        bool was = loading;
        loading = true;
        try {
            Items("abonent", memory.Hist("бс абонент"));
            Items("obekt", With(lists.Get("БС: объект"), memory.Hist("бс объект")));
            Items("kod", With(lists.Get("БС: вид сооружения и код"), memory.Hist("бс код")));
            Items("deyat", With(lists.Get("БС: характер деятельности"), memory.Hist("бс деятельность")));
            Items("obl", lists.Get("БС: область"));
            Items("rayon", lists.Get("БС: район"));
            Items("selsovet", With(lists.Get("Сельсовет"), memory.Hist("сельсовет")));
            Items("np_tip", lists.Get("Тип населённого пункта"));
            Items("ulica_tip", lists.Get("Тип улицы"));
            Items("np", memory.Hist("нп"));
            Items("ulica", memory.Hist("улица"));
            Items("pitanie", memory.Hist("бс питание"));
            Items("mesto", memory.Hist("бс место"));
            Items("plomba_marka", lists.Get("БС: маркировка пломб"));
            Items("va_tok", lists.Get("БС: ток ВА"));
            Items("punkt1", lists.Get("БС: доп. соглашение, пункт 1"));
            Items("tarif", lists.Get("БС: тарифная группа"));
            Items("ezs_tip", new List<string>(new string[] { "Mode 3", "Mode 4", "Mode 3 и Mode 4" }));
            Items("prichina", With(lists.Get("Наряд: причина"), memory.Hist("наряд причина")));
            Items("inzh", Engineers());
            Items("nach", Names());
            Items("nach_dolzh", lists.Get("Должность начальника"));
            pu.SetItems(0, lists.Get("БС: точка учёта"));
            pu.SetItems(1, With(lists.Get("БС: тип счётчика"), memory.Hist("бс счётчик")));
            pu.SetItems(3, lists.Get("БС: напряжение"));
            pu.SetItems(4, lists.Get("БС: ток счётчика"));
            pu.SetItems(6, new List<string>(new string[] { "1", "2", "3", "4" }));
            moshn.SetItems(0, lists.Get("БС: точка учёта"));
            moshn.SetItems(1, lists.Get("БС: мощность"));
            moshn.SetItems(2, new List<string>(new string[] { "-" }));
            moshn.SetItems(3, lists.Get("БС: время работы"));
            moshn.SetItems(4, lists.Get("БС: выходные"));
            linii.SetItems(0, new List<string>(new string[] { "0,4", "0,22", "6", "10", "35", "110" }));
            linii.SetItems(1, Cables());
            if (trafo2 != null) trafo2.SetItems(0, Trafo.Types());
            List<string> tr = new List<string>();
            tr.Add("нет");
            Trafo.Own = lists.Get("БС: трансформаторы по паспорту");
            tr.AddRange(Trafo.Types());
            Items("tr_tip", tr);
            List<string> rz = new List<string>();
            foreach (string[] x in Rezhimy) rz.Add(x[0]);
            Items("rezhim", rz);
            List<string> tv = new List<string>();
            foreach (string[] x in TgVidy) tv.Add(x[0]);
            Items("tg_vid", tv);
            List<string> vo = new List<string>();
            foreach (string[] x in Presets) vo.Add(x[0]);
            Items("vid_obekta", vo);
        } finally { loading = was; }
    }

    void Items(string key, List<string> items) { Combo c = inp[key] as Combo; if (c != null) c.SetItems(items); }

    static List<string> With(List<string> a, List<string> b) {
        List<string> r = new List<string>(a);
        foreach (string s in b) {
            bool found = false;
            foreach (string x in r) if (string.Compare(x, s, StringComparison.OrdinalIgnoreCase) == 0) found = true;
            if (!found) r.Add(s);
        }
        return r;
    }

    // инженеры: «Фамилия И.О. = Фамилия Имя Отчество» (полностью - для акта)
    List<string> Engineers() {
        List<string> r = new List<string>();
        foreach (string s in lists.Get("БС: инженер")) { int e = s.IndexOf('='); r.Add((e > 0 ? s.Substring(0, e) : s).Trim()); }
        foreach (string s in lists.Get("Оформил")) if (!r.Contains(s)) r.Add(s);
        return r;
    }

    string EngineerFull(string shortName) {
        foreach (string s in lists.Get("БС: инженер")) {
            int e = s.IndexOf('=');
            if (e > 0 && string.Compare(s.Substring(0, e).Trim(), shortName.Trim(), StringComparison.OrdinalIgnoreCase) == 0) return s.Substring(e + 1).Trim();
        }
        return "";
    }

    List<string> Names() {
        List<string> r = new List<string>();
        foreach (string[] s in lists.Signers()) r.Add(s[0]);
        if (r.Count == 0) r.Add("Зенченко Д.И.");
        return r;
    }

    // кабели: свои из справочника («АВБбШв-5х16 = 1,98»: марка, сечение = r0, Ом/км), потом - по таблицам ТКП (Kabel.Marks)
    List<string> Cables() {
        List<string> r = new List<string>();
        foreach (string s in lists.Get("БС: кабель и r0")) { int e = s.IndexOf('='); r.Add((e > 0 ? s.Substring(0, e) : s).Trim()); }
        foreach (string s in Kabel.Marks()) if (!r.Contains(s)) r.Add(s);
        return r;
    }

    string R0Of(string cable) {
        foreach (string s in lists.Get("БС: кабель и r0")) {
            int e = s.IndexOf('=');
            if (e > 0 && string.Compare(s.Substring(0, e).Trim(), cable.Trim(), StringComparison.OrdinalIgnoreCase) == 0) return s.Substring(e + 1).Trim();
        }
        return "";
    }

    // марка выбрана: r0 - из своего справочника, иначе из таблиц ТКП (Б.5-Б.13); x0 и q30 - из таблиц (для 6-110 кВ)
    void R0For(int row) {
        string mark = linii.Cell(row, 1);
        KabelInfo k = Kabel.Find(mark, linii.Cell(row, 0));
        string r0 = R0Of(mark);
        if (r0.Length == 0 && k != null) r0 = Kabel.Num(k.R0);
        if (r0.Length > 0) linii.SetCell(row, 3, r0);
        if (k != null) { linii.SetCell(row, 5, Kabel.Num(k.X0)); linii.SetCell(row, 6, Kabel.Num(k.Q30)); }
        else if (mark.Length > 0) { linii.SetCell(row, 5, ""); linii.SetCell(row, 6, ""); }
    }

    // Rл = r0 · L; однофазная 0,22 кВ - фаза и ноль (Rф + R0 = 2·r0·L при одинаковом сечении, формула (13))
    void RFor(int row) {
        double r0, l;
        bool one = Kabel.Volt(linii.Cell(row, 0)) < 0.3;
        if (Num(linii.Cell(row, 3), out r0) && Num(linii.Cell(row, 2), out l)) linii.SetCell(row, 4, Fmt(r0 * l * (one ? 2 : 1)));
        else linii.SetCell(row, 4, "");
    }

    // ---------- потери: схема учёта ----------

    static readonly string[][] Rezhimy = { new string[] { "в одну смену", "2,70" }, new string[] { "в две смены", "1,70" }, new string[] { "в три смены", "1,35" },
        new string[] { "в три смены без выходных", "1,02" }, new string[] { "непрерывная работа", "1,01" } };
    static readonly string[][] TgVidy = { new string[] { "остальные потребители", "0,33" }, new string[] { "асинхронные двигатели, без КРМ", "0,88" },
        new string[] { "асинхронные двигатели, неавтоматизированная КРМ", "0,62" }, new string[] { "асинхронные двигатели, автоматизированная КРМ", "0,20" } };

    // вид объекта: наименование (начало), (код - 25.11 не подставляется: кода у пользователя нет), характер деятельности (акт, п. 4),
    // тарифная группа, точка учёта
    static readonly string[][] Presets = {
        new string[] { "Базовая станция связи", "Возведение мобильной базовой станции", "",
            "электрическая энергия используется для электроснабжения базовой станции", "Промышленные и приравненные к ним потребители с присоединенной мощностью до 750 кВА", "ЩУЭ" },
        new string[] { "Зарядная станция электромобилей", "Установка зарядных станций для электромобилей", "",
            "электрическая энергия используется для зарядки электромобилей", "Электрическая энергия, используемая зарядными станциями", "ЭЗС" },
        new string[] { "Другое", "", "", "", "", "" } };

    // выбран вид объекта: подставить, что относится к виду (поле, вписанное руками для другого вида, тоже меняется; своё - остаётся)
    void ApplyPreset() {
        string[] p = null;
        foreach (string[] x in Presets) if (x[0] == V("vid_obekta")) p = x;
        if (p == null || p[0] == "Другое") return;
        // наименование - только если пусто или там заготовка другого вида (строку из бумаг не трогать)
        string ob = V("obekt");
        bool other = ob.Length == 0;
        foreach (string[] x in Presets) if (x[1].Length > 0 && ob == x[1]) other = true;
        if (other) SetV("obekt", p[1]);
        SetV("deyat", p[3]);
        if (p[5] == "ЭЗС" && V("ezs_tip").Length == 0) SetV("ezs_tip", "Mode 3");
        foreach (string t in lists.Get("БС: тарифная группа")) if (p[4].Length > 0 && t.StartsWith(p[4])) { SetV("tarif", t); break; }
        SetV("rezhim", "непрерывная работа");
        List<string> points = new List<string>();
        foreach (string[] x in Presets) if (x[5].Length > 0) points.Add(x[5]);
        points.AddRange(lists.Get("БС: точка учёта"));
        for (int i = 0; i < pu.Count; i++) if (pu.Cell(i, 0).Length == 0 || points.Contains(pu.Cell(i, 0))) pu.SetCell(i, 0, p[5]);
        for (int i = 0; i < moshn.Count; i++) if (moshn.Cell(i, 0).Length == 0 || points.Contains(moshn.Cell(i, 0))) moshn.SetCell(i, 0, p[5]);
        ShowStarts();
    }

    // ---------- строка объекта из бумаг ----------

    // «Возведение ... БС-6966 по адресу: Минская обл., ..., д. 43 (сооружение ..., код 3 07 00)» -> наименование, адрес, код
    void ObjectLine() {
        string s = V("obekt");
        if (s.Length == 0) return;
        string t = s.Trim().TrimEnd('.', ';', ' ');
        if (t.StartsWith("«") && t.EndsWith("»") && t.IndexOf('«', 1) < 0) t = t.Substring(1, t.Length - 2).Trim();
        else if (t.StartsWith("\"") && t.EndsWith("\"")) t = t.Substring(1, t.Length - 2).Trim();
        string kod = "";
        Match k = Regex.Match(t, @"\(([^()]*)\)\s*\.?$");
        if (k.Success && Regex.IsMatch(k.Groups[1].Value, "код|сооружени|здани|помещени", RegexOptions.IgnoreCase)) {
            kod = k.Groups[1].Value.Trim();
            t = t.Substring(0, k.Index).Trim().TrimEnd(',', '.');
        }
        string addr = "";
        Match a = Regex.Match(t, @"[\s,]*(?:расположенн\w*\s+)?по\s+адресу\s*:?\s*", RegexOptions.IgnoreCase);
        if (a.Success && a.Index > 0) {
            addr = t.Substring(a.Index + a.Length).Trim().TrimEnd('.', ',');
            t = t.Substring(0, a.Index).Trim().TrimEnd(',');
        }
        if (kod.Length == 0 && addr.Length == 0 && t == s) return;
        bool was = loading;
        loading = true;
        try {
            SetV("obekt", t);
            if (kod.Length > 0) SetV("kod", kod);
            if (addr.Length > 0) ParseAddress(addr);
        } finally { loading = was; }
        obLen = V("obekt").Length;
        dirty = true;
        RecomposeObject();
        DetectVid();
        ObNote();
        if (addr.Length > 0 || kod.Length > 0) {
            obNote.Text = "Разобрано: наименование" + (addr.Length > 0 ? ", адрес по частям" : "") + (kod.Length > 0 ? ", код" : "") +
                " - проверьте поля ниже" + (V("vid_obekta").Length > 0 ? "; вид объекта: " + V("vid_obekta") : "");
            obNote.ForeColor = St.Good;
        }
        ShowStarts();
        RefreshState();
    }

    void ObNote() {
        obNote.Text = "Вставьте строку объекта из бумаг целиком, например «... по адресу: Минская обл., ..., д. 5 (код ...)» - наименование, " +
            "адрес по частям и код (если есть) разойдутся по полям, вид объекта (БС, ЭЗС) определится сам";
        obNote.ForeColor = St.Hint;
    }

    // адрес вписали или вставили руками - разобрать по частям (для короткого адреса наряда и названия пакета)
    void AdresByHand() {
        string had;
        if (loading || V("adres").Length == 0 || (autos.TryGetValue("adres", out had) && had == V("adres"))) return;
        bool was = loading;
        loading = true;
        try { ParseAddress(V("adres").TrimEnd('.')); } finally { loading = was; }
        RecomposeObject();
        RefreshState();
    }

    // строки объекта и адреса - заново из частей (то, что вставили, заменяется собранным в одном виде)
    void RecomposeObject() {
        foreach (string k in new string[] { "adres", "adres_kr", "obekt_full", "obekt_adres", "paket" }) { autos[k] = V(k); Compose(k); }
        autos["obekt_kr"] = V("obekt_kr");
        SetAuto("obekt_kr", V("obekt"));
    }

    static readonly string[] NpTypes0 = { "г.п.", "гп.", "р.п.", "аг.", "пос.", "д.", "г.", "п.", "х.", "с.", "к.", "кп." };
    static readonly string[] StTypes0 = { "ул.", "пер.", "пр-т", "просп.", "пр-д", "пр.", "б-р", "бул.", "пл.", "ш.", "туп.", "проезд", "мкр-н", "мкр.", "тракт", "наб.", "кв-л" };

    List<string> Types(string[] builtIn, string list) {
        List<string> r = new List<string>(builtIn);
        foreach (string x in lists.Get(list)) if (x.Trim().Length > 0 && !r.Contains(x.Trim())) r.Add(x.Trim());
        r.Sort(delegate(string x, string y) { return y.Length.CompareTo(x.Length); });
        return r;
    }

    // «д. Тестовка» + типы -> «д.»; тип - в начале и за ним пробел или буква
    static string TypeAt(string t, List<string> types) {
        foreach (string x in types)
            if (t.StartsWith(x, StringComparison.OrdinalIgnoreCase) && t.Length > x.Length && (x.EndsWith(".") || t[x.Length] == ' ')) return x;
        return null;
    }

    // «Минская обл., Минский р-н, Пробный с/с, д. Тестовка, ул. Лесная, д. 5» -> области, району, сельсовету, н.п., улице, дому
    public void ParseAddress(string a) {
        List<string> np = Types(NpTypes0, "Тип населённого пункта"), st = Types(StTypes0, "Тип улицы");
        string obl = "", rayon = "", ss = "", npTip = "", npName = "", ulTip = "", ul = "", dom = "";
        foreach (string raw in a.Split(',', ';')) {
            string t = raw.Trim();
            if (t.Length == 0) continue;
            string l = t.ToLowerInvariant();
            if (l.Contains("республик") || l == "беларусь" || Regex.IsMatch(t, @"^\d{6}$")) continue;
            if (l.Contains("обл")) { obl = t; continue; }
            if (Regex.IsMatch(l, @"(^|\s)(р-н|район)(\s|\.|$)")) { rayon = t; continue; }
            if (l.Contains("с/с") || l.Contains("сельсовет")) { ss = t; continue; }
            string tp = TypeAt(t, st);
            if (tp != null && ul.Length == 0) {
                string rest = t.Substring(tp.Length).Trim();
                int v = rest.IndexOf(" в район", StringComparison.OrdinalIgnoreCase);
                if (v < 0) v = rest.IndexOf(" вблизи", StringComparison.OrdinalIgnoreCase);
                if (v > 0) { dom = rest.Substring(v + 1).Trim(); rest = rest.Substring(0, v).Trim(); }
                else {
                    Match d = Regex.Match(rest, @"^(.*?\S)\s+(?:д\.\s*|дом\s+)?(\d+\S*)$");
                    if (d.Success) { rest = d.Groups[1].Value; dom = d.Groups[2].Value; }
                }
                ulTip = tp; ul = rest;
                continue;
            }
            tp = TypeAt(t, np);
            if (tp != null && npName.Length == 0) {
                string rest = t.Substring(tp.Length).Trim();
                if (rest.Length > 0 && char.IsLetter(rest[0])) { npTip = tp; npName = rest; continue; }
            }
            Match dm = Regex.Match(t, @"^(?:д\.|дом)\s*(\d.*)$", RegexOptions.IgnoreCase);
            if (dm.Success) { dom = (dom + " " + dm.Groups[1].Value).Trim(); continue; }
            if (char.IsDigit(t[0]) || l.StartsWith("в район") || l.StartsWith("в р-не") || l.StartsWith("вблизи") || l.StartsWith("около") || l.StartsWith("уч")) {
                dom = (dom.Length > 0 ? dom + ", " : "") + t;
                continue;
            }
            if (npName.Length == 0 && ul.Length == 0 && char.IsUpper(t[0])) { npName = t; continue; }
            dom = (dom.Length > 0 ? dom + ", " : "") + t;
        }
        if (obl.Length > 0) SetV("obl", obl);
        if (rayon.Length > 0) SetV("rayon", rayon);
        SetV("selsovet", ss);
        SetV("np_tip", npTip);
        SetV("np", npName);
        SetV("ulica_tip", ul.Length > 0 ? ulTip : "ул.");
        SetV("ulica", ul);
        SetV("dom", dom);
    }

    // вид объекта - по наименованию (пока вид не выбирали руками)
    static string VidOf(string o) {
        string l = o.ToLowerInvariant();
        if (l.Contains("заряд") || l.Contains("эзс") || l.Contains("электромобил")) return Presets[1][0];
        if (l.Contains("базов") && l.Contains("станци") || Regex.IsMatch(o, @"(^|[^А-Яа-яA-Za-z])БС\s*-?\s*\d")) return Presets[0][0];
        return "";
    }

    void DetectVid() {
        string d = VidOf(V("obekt"));
        if (d.Length == 0 || d == V("vid_obekta")) return;
        if (V("vid_obekta").Length > 0 && V("vid_obekta") != autoVid) return;
        autoVid = d;
        SetV("vid_obekta", d);
    }

    // абонент, с которым уже работали: договор, дата договора, телефон - как в прошлый раз (пустые поля)
    void AbonentFill() {
        string s = memory.Get("БСАбонент:" + V("abonent"), "");
        if (s.Length == 0) return;
        string[] p = s.Split('|');
        if (V("dog_nom").Length == 0 && p[0].Length > 0) SetV("dog_nom", p[0]);
        if (p.Length > 1 && p[1].Length > 0 && V("dog_data") == DateTime.Today.ToString("dd.MM.yyyy")) SetV("dog_data", p[1]);
        if (p.Length > 2 && p[2].Length > 0 && V("tel").Length == 0) SetV("tel", p[2]);
    }

    // длинные значения списков (пункт 1, тарифная группа, код) - видно начало, а не конец
    void ShowStarts() {
        foreach (Control c in inp.Values) if (c is ComboBox) StartOf((ComboBox)c);
        if (IsHandleCreated) BeginInvoke(new MethodInvoker(delegate { foreach (Control c in inp.Values) if (c is ComboBox) StartOf((ComboBox)c); }));
    }

    static void StartOf(ComboBox cb) {
        if (cb.Focused || cb.DropDownStyle == ComboBoxStyle.DropDownList) return;
        try { cb.SelectionLength = 0; cb.SelectionStart = 0; } catch { }
    }

    // переключатели «Схемы учёта»: что не относится к выбору - недоступно
    void PotEnable() {
        bool tt = V("pot_uchet") != "прямой";
        Control a = inp["pot_aron"];
        a.Enabled = tt;
        if (V("pot_u") == "0,4 кВ" && V("pot_uchet") == "через ТТ и ТН") SetV("pot_uchet", "через ТТ");
        bool tr = V("tr_tip").Length > 0 && V("tr_tip") != "нет";
        foreach (string k in new string[] { "tr_u", "tr_r", "tr_x", "tr_dp", "tr_dq" }) { Control c = inp[k]; c.Enabled = tr; c.BackColor = tr ? St.Input : St.Disabled; }
    }

    static string DOf(string rezhim) { foreach (string[] x in Rezhimy) if (x[0] == rezhim) return x[1]; return ""; }

    void TrFor() {
        TrafoInfo t = Trafo.Find(V("tr_tip"));
        if (t == null) { if (V("tr_tip") == "нет" || V("tr_tip").Length == 0) foreach (string k in new string[] { "tr_u", "tr_r", "tr_x", "tr_dp", "tr_dq" }) SetV(k, ""); return; }
        // написание - как в справочнике («тм 250/10» -> «ТМ-250/10»); ТМГ без паспорта остаётся как набрали
        if (t.From.IndexOf("вместо") < 0 && V("tr_tip") != t.Type) { SetV("tr_tip", t.Type); return; }
        SetV("tr_u", PotScheme.N(t.Unt)); SetV("tr_r", PotScheme.N(t.R)); SetV("tr_x", PotScheme.N(t.X)); SetV("tr_dp", PotScheme.N(t.DP)); SetV("tr_dq", PotScheme.N(t.DQ));
    }

    // 30.11: строка «ещё трансформатор» - тип выбран: данные из своего справочника или книги
    void Tr2For(int row) {
        TrafoInfo t = Trafo.Find(trafo2.Cell(row, 0));
        if (t == null) return;
        if (t.From.IndexOf("вместо") < 0 && trafo2.Cell(row, 0) != t.Type) trafo2.SetCell(row, 0, t.Type);
        trafo2.SetCell(row, 1, PotScheme.N(t.Unt)); trafo2.SetCell(row, 2, PotScheme.N(t.R)); trafo2.SetCell(row, 3, PotScheme.N(t.X));
        trafo2.SetCell(row, 4, PotScheme.N(t.DP)); trafo2.SetCell(row, 5, PotScheme.N(t.DQ));
    }

    // откуда данные трансформатора: книга, паспорт или «вместо» (ТМГ без паспорта - как ТМ)
    void TrNote() {
        string tip = V("tr_tip");
        string t = "";
        if (tip.Length > 0 && tip != "нет") {
            TrafoInfo i = Trafo.Find(tip);
            if (i == null) t = "«" + tip + "» нет в книге ТКП и в своём справочнике - нажмите «По паспорту…» и введите данные из паспорта (или впишите Rт, Xт, ΔPхх, ΔQхх сами).";
            else if (i.Passport) t = "По паспорту: Sн " + PotScheme.N(i.S) + " кВА, ΔPкз " + (i.Pk >= 0 ? PotScheme.N(i.Pk) : "?") + " кВт, uк " + (i.Uk >= 0 ? PotScheme.N(i.Uk) : "?") +
                " %, Iхх " + (i.Ixx >= 0 ? PotScheme.N(i.Ixx) : "?") + " %  ->  Rт = ΔPкз·Uн²/Sн²·10³, Xт = uк·Uн²/(100·Sн)·10³, ΔQхх = Iхх·Sн/100.";
            else if (i.From.IndexOf("вместо") >= 0) t = i.From + ": у новых ТМГ потери меньше, чем у старых ТМ, - лучше взять паспорт (кнопка «По паспорту…»).";
            else t = "Данные - " + i.From + ".";
        }
        if (trafo2 != null)
            for (int i = 0; i < trafo2.Count; i++) {
                string t2 = trafo2.Cell(i, 0);
                if (t2.Length == 0 || t2 == "нет") continue;
                TrafoInfo i2 = Trafo.Find(t2);
                string w = i2 == null ? "«" + t2 + "» нет в книге и своём справочнике - «По паспорту…» или Rт, Xт, ΔPхх, ΔQхх вписать" :
                    i2.From.IndexOf("вместо") >= 0 ? i2.From + " - лучше паспорт" : "";
                if (w.Length > 0) t += (t.Length > 0 ? "\n" : "") + "Т-" + (i + 2) + ": " + w + ".";
            }
        trNote.Text = t;
        if (IsHandleCreated) LayoutCards();
    }

    static bool PassNum(TextBox t, out double d) { return Trafo.Num(t.Text, out d); }

    // окно «Трансформатор по паспорту»: тип, Uн, Sн, ΔPхх, ΔPкз, uк, Iхх -> Rт, Xт, ΔQхх; сохраняется в справочник
    void TrPassport() {
        string cur = V("tr_tip") == "нет" ? "" : V("tr_tip");
        TrafoInfo was = Trafo.OwnFind(cur);
        using (Form f = new Form()) {
            f.Text = "Трансформатор по паспорту";
            f.Font = St.Base;
            f.BackColor = St.Surface;
            f.FormBorderStyle = FormBorderStyle.FixedDialog;
            f.StartPosition = FormStartPosition.CenterParent;
            f.MaximizeBox = f.MinimizeBox = false;
            f.ShowInTaskbar = false;
            f.ClientSize = new Size(560, 440);
            Label help = Ui.Caption("Трансформатора нет в книге ТКП - данные с таблички, из паспорта, протокола испытаний или с сайта завода-изготовителя. " +
                "Сохраняется в справочник [БС: трансформаторы по паспорту] - дальше выбирается из списка.");
            help.SetBounds(16, 10, 528, 58);
            help.TextAlign = ContentAlignment.TopLeft;
            f.Controls.Add(help);
            string[][] rows = {
                new string[] { "Тип (как на табличке)", "ТМГ12-630/10" },
                new string[] { "Uн обмотки ВН, кВ", "10" },
                new string[] { "Sн, кВА (мощность)", "630" },
                new string[] { "ΔPхх, кВт - потери холостого хода", "0,8" },
                new string[] { "ΔPкз, кВт - потери короткого замыкания", "6,75" },
                new string[] { "uк, % - напряжение короткого замыкания", "5,5" },
                new string[] { "Iхх, % - ток холостого хода", "" } };
            TextBox[] box = new TextBox[rows.Length];
            for (int i = 0; i < rows.Length; i++) {
                Label l = Ui.Caption(rows[i][0]);
                l.SetBounds(16, 76 + i * 34, 330, 26);
                l.TextAlign = ContentAlignment.MiddleLeft;
                box[i] = Ui.Text(1);
                box[i].SetBounds(350, 76 + i * 34, 194, 26);
                if (rows[i][1].Length > 0) Ui.Cue(box[i], "например: " + rows[i][1]);
                f.Controls.Add(l); f.Controls.Add(box[i]);
            }
            box[0].Text = cur;
            if (was != null) {
                box[1].Text = PotScheme.N(was.Unt); box[2].Text = PotScheme.N(was.S); box[3].Text = PotScheme.N(was.DP);
                if (was.Pk >= 0) box[4].Text = PotScheme.N(was.Pk);
                if (was.Uk >= 0) box[5].Text = PotScheme.N(was.Uk);
                if (was.Ixx >= 0) box[6].Text = PotScheme.N(was.Ixx);
            } else {
                // мощность и напряжение - из типа: «ТМГ12-630/10» -> 630 кВА, 10 кВ
                System.Text.RegularExpressions.Match m = System.Text.RegularExpressions.Regex.Match(cur, "(\\d+)\\s*/\\s*(\\d+([,.]\\d+)?)");
                if (m.Success) { box[2].Text = m.Groups[1].Value; box[1].Text = m.Groups[2].Value; }
                TrafoInfo book = Trafo.Find(cur);
                if (book != null && !book.Passport && book.From.IndexOf("вместо") < 0) box[3].Text = PotScheme.N(book.DP);
            }
            Label res = Ui.Caption("");
            res.SetBounds(16, 76 + rows.Length * 34 + 4, 528, 70);
            res.TextAlign = ContentAlignment.TopLeft;
            f.Controls.Add(res);
            TrafoInfo made = null;
            EventHandler calc = delegate {
                made = null;
                double u, sn, dp, pk = -1, uk = -1, ixx = -1;
                if (box[0].Text.Trim().Length == 0 || !PassNum(box[1], out u) || !PassNum(box[2], out sn) || !PassNum(box[3], out dp) || u <= 0 || sn <= 0) {
                    res.ForeColor = St.Hint;
                    res.Text = "Нужны тип, Uн, Sн и ΔPхх; для нагрузочных потерь - ΔPкз (Rт), для реактивной составляющей - uк (Xт) и Iхх (ΔQхх).";
                    return;
                }
                if (!PassNum(box[4], out pk)) pk = -1;
                if (!PassNum(box[5], out uk)) uk = -1;
                if (!PassNum(box[6], out ixx)) ixx = -1;
                made = TrafoInfo.FromPassport(box[0].Text.Trim(), u, sn, dp, pk, uk, ixx);
                res.ForeColor = pk >= 0 ? St.Good : St.Warn;
                res.Text = "Rт = " + (pk >= 0 ? PotScheme.N(made.R) + " Ом" : "? (нужно ΔPкз)") + ",   Xт = " + (uk >= 0 ? PotScheme.N(made.X) + " Ом" : "? (нужно uк)") +
                    ",   ΔQхх = " + (ixx >= 0 ? PotScheme.N(made.DQ) + " квар" : "? (нужен Iхх)") +
                    "\nRт = ΔPкз·Uн²/Sн²·10³;  Xт = uк·Uн²/(100·Sн)·10³;  ΔQхх = Iхх·Sн/100";
            };
            foreach (TextBox b in box) b.TextChanged += calc;
            calc(null, EventArgs.Empty);
            Button ok = Ui.Button("Сохранить", true);
            ok.SetBounds(330, 390, 110, 36);
            Button cancel = Ui.Button("Отмена", false);
            cancel.SetBounds(450, 390, 94, 36);
            cancel.DialogResult = DialogResult.Cancel;
            ok.Click += delegate {
                if (made == null) { MessageBox.Show(f, "Заполните тип, Uн, Sн и ΔPхх.", f.Text); return; }
                if (made.Pk < 0 && MessageBox.Show(f, "Нет ΔPкз - Rт будет 0 и нагрузочные потери в трансформаторе не посчитаются. Сохранить так?", f.Text, MessageBoxButtons.YesNo) != DialogResult.Yes) return;
                f.DialogResult = DialogResult.OK;
            };
            f.Controls.Add(ok); f.Controls.Add(cancel);
            f.AcceptButton = ok;
            f.CancelButton = cancel;
            St.Dress(f);
            passDialog = f;
            DialogResult r = f.ShowDialog(this);
            passDialog = null;
            if (r != DialogResult.OK || made == null) return;
            lists.SaveRow("БС: трансформаторы по паспорту", made.Line());
            FillLists();
            string k1 = Trafo.Key(V("tr_tip")), km = Trafo.Key(made.Type);
            bool rowHas = false;
            for (int i = 0; i < trafo2.Count; i++) if (Trafo.Key(trafo2.Cell(i, 0)) == km) { Tr2For(i); rowHas = true; }
            if (k1.Length == 0 || V("tr_tip") == "нет" || k1 == km || (Trafo.Find(V("tr_tip")) == null && !rowHas)) SetV("tr_tip", made.Type);
            TrFor();
            TrNote();
            PotNote();
        }
    }
    public Form passDialog;      // для проверки: открытое окно «По паспорту»

    // схема учёта -> приборы учёта: прямое включение - ТТ «-», К = 1; через ТТ - К по коэффициентам ТТ (и ТН)
    void UchetFor() {
        if (uchetQuiet) return;
        string u = V("pot_uchet");
        for (int i = 0; i < pu.Count; i++) {
            if (u == "прямой") { pu.SetCell(i, 8, "-"); pu.SetCell(i, 9, "-"); pu.SetCell(i, 10, "1"); }
            else { if (u == "через ТТ") pu.SetCell(i, 9, "-"); KFor(i); }
            // ток и напряжение счётчика - по схеме, если там заготовка (своё не трогать)
            string I = pu.Cell(i, 4), U = pu.Cell(i, 3);
            if (u == "прямой" && (I.Length == 0 || I == CurTT)) pu.SetCell(i, 4, CurDirect);
            if (u != "прямой" && (I.Length == 0 || I == CurDirect)) pu.SetCell(i, 4, CurTT);
            if (u == "через ТТ и ТН" && (U.Length == 0 || U == VoltLow)) pu.SetCell(i, 3, VoltTN);
            if (u != "через ТТ и ТН" && (U.Length == 0 || U == VoltTN)) pu.SetCell(i, 3, VoltLow);
        }
    }

    const string CurDirect = "5(100)", CurTT = "5(10)", VoltLow = "3х230/400", VoltTN = "3х57,7/100";

    // по счётчику - схема учёта: «3х57,7/100» - через ТТ и ТН; ток «5(10)», «1(2)» или ТТ с коэффициентом - через ТТ; «5(60)», «10(100)» - прямой
    void UchetFromPu(int row) {
        string u = pu.Cell(row, 3), cur = pu.Cell(row, 4), want = "";
        Match m = Regex.Match(cur, @"^\s*(\d+(?:[.,]\d+)?)\s*\(\s*(\d+(?:[.,]\d+)?)\s*\)");
        double max = 0;
        bool hasMax = m.Success && Num(m.Groups[2].Value, out max);
        if (u.Contains("/100")) want = "через ТТ и ТН";
        else if (hasMax && max >= 30) want = "прямой";
        else if (Ratio(pu.Cell(row, 8)) > 1 || (hasMax && max <= 10)) want = "через ТТ";
        // 30.11: приборов несколько (прямые и с ТТ вместе) - схема учёта по «старшему» (ТТ и ТН > ТТ > прямой), чужие строки не трогать
        int filled = 0;
        for (int i = 0; i < pu.Count; i++) if (!pu.Empty(i)) filled++;
        if (filled > 1) {
            bool tt = false, tn = false;
            for (int i = 0; i < pu.Count; i++) {
                if (pu.Empty(i)) continue;
                string a = pu.Cell(i, 8);
                if (pu.Cell(i, 3).Contains("/100") || (pu.Cell(i, 9).Length > 0 && pu.Cell(i, 9) != "-")) tn = true;
                if (Ratio(a) > 1 || (a.Length > 0 && a != "-")) tt = true;
            }
            if (want == "через ТТ и ТН") tn = true;
            if (want == "через ТТ") tt = true;
            string all = tn ? "через ТТ и ТН" : tt ? "через ТТ" : "прямой";
            if (all == V("pot_uchet")) return;
            if (all == "через ТТ и ТН" && V("pot_u") == "0,4 кВ") SetV("pot_u", "10 кВ");
            uchetQuiet = true;
            try { SetV("pot_uchet", all); } finally { uchetQuiet = false; }
            return;
        }
        if (want.Length == 0 || want == V("pot_uchet")) return;
        if (want == "через ТТ и ТН" && V("pot_u") == "0,4 кВ") SetV("pot_u", "10 кВ");
        SetV("pot_uchet", want);
    }
    bool uchetQuiet;     // схема учёта поставлена по нескольким приборам - строки приборов не переделывать

    // тип счётчика выбран: напряжение и ток - как у этого типа в прошлый раз (если в строке заготовка)
    void TypeFill(int row) {
        string s = memory.Get("БССчётчик:" + pu.Cell(row, 1), "");
        if (s.Length == 0) return;
        string[] p = s.Split('|');
        if (p.Length > 0 && p[0].Length > 0 && (pu.Cell(row, 3).Length == 0 || pu.Cell(row, 3) == VoltLow)) pu.SetCell(row, 3, p[0]);
        if (p.Length > 1 && p[1].Length > 0 && (pu.Cell(row, 4).Length == 0 || pu.Cell(row, 4) == CurDirect || pu.Cell(row, 4) == CurTT)) pu.SetCell(row, 4, p[1]);
        UchetFromPu(row);
    }

    // «+» в приборах учёта: новая строка - как предыдущая (точка, тип, U, I, ТТ, ТН, К, разрядность), № и показания - свои;
    // в «Мощности» - строка на этот прибор
    void PuAdded() {
        if (pu.Count > puCount) {
            for (int i = Math.Max(1, puCount); i < pu.Count; i++) {
                if (pu.Cell(i, 2).Length > 0) continue;
                foreach (int k in new int[] { 0, 1, 3, 4, 8, 9, 10, 11 }) if (pu.Cell(i - 1, k).Length > 0) pu.SetCell(i, k, pu.Cell(i - 1, k));
                pu.SetCell(i, 5, Zeros(pu.Cell(i, 11)));
            }
            if (moshn.Count < pu.Count) {
                List<string> lines = new List<string>(moshn.Value.Split('\n'));
                string[] last = lines[lines.Count - 1].Split('|');
                while (lines.Count < pu.Count) {
                    string point = pu.Cell(lines.Count, 0);
                    lines.Add(point + "||" + (last.Length > 2 ? last[2] : "-") + "|" + (last.Length > 3 ? last[3] : "") + "|" + (last.Length > 4 ? last[4] : ""));
                }
                moshn.Value = string.Join("\n", lines.ToArray());
            }
        }
        puCount = pu.Count;
    }

    // длина линии в метрах («44 м», «44м») -> километры (0,044)
    void Meters(int row) {
        Match m = Regex.Match(linii.Cell(row, 2), @"^\s*(\d+(?:[.,]\d+)?)\s*м\.?\s*$");
        double v;
        if (m.Success && Num(m.Groups[1].Value, out v)) linii.SetCell(row, 2, Fmt(v / 1000));
    }

    // «ТОП-0,66 150/5 ...» -> 30; «НАМИ-10 10000/100» -> 100
    static double Ratio(string s) {
        System.Text.RegularExpressions.Match m = System.Text.RegularExpressions.Regex.Match(s ?? "", @"(\d+)\s*/\s*(\d+)");
        double a, b;
        if (!m.Success || !double.TryParse(m.Groups[1].Value, out a) || !double.TryParse(m.Groups[2].Value, out b) || b == 0) return 1;
        return a / b;
    }

    void KFor(int row) {
        double k = Ratio(pu.Cell(row, 8)) * Ratio(pu.Cell(row, 9));
        pu.SetCell(row, 10, PotScheme.N(k));
    }

    // разрядность: запомненная по типу счётчика, иначе из справочника [БС: разрядность счётчика] («МЭС-3 = 6+2»), иначе 6+2
    void RazrFor(int row) {
        string type = pu.Cell(row, 1);
        if (type.Length == 0) return;
        string r = memory.Get("БСРазрядность:" + type, "");
        if (r.Length == 0)
            foreach (string s in lists.Get("БС: разрядность счётчика")) {
                int e = s.IndexOf('=');
                if (e > 0 && MeterKey(type).StartsWith(MeterKey(s.Substring(0, e)))) { r = s.Substring(e + 1).Trim(); break; }
            }
        if (r.Length > 0) pu.SetCell(row, 11, r);
    }

    // «CE 318», «СЕ-318», «ce318BY» -> «СЕ318BY»: латинские буквы, похожие на русские, - русскими; без пробелов, дефисов, точек
    static string MeterKey(string t) {
        StringBuilder b = new StringBuilder();
        foreach (char ch in t.ToUpperInvariant()) {
            if (ch == ' ' || ch == '-' || ch == '.' || ch == '_') continue;
            int i = "ABCEHKMOPTXY".IndexOf(ch);
            b.Append(i >= 0 ? "АВСЕНКМОРТХУ"[i] : ch);
        }
        return b.ToString();
    }

    // «6+2» -> «000000,00»; «6» -> «000000»
    static string Zeros(string razr) {
        string[] p = (razr ?? "").Replace(" ", "").Split('+', ',');
        int a, b = 0;
        if (p.Length == 0 || !int.TryParse(p[0], out a) || a <= 0 || a > 12) { a = 6; b = 2; }
        else if (p.Length > 1) int.TryParse(p[1], out b);
        return new string('0', a) + (b > 0 ? "," + new string('0', Math.Min(b, 4)) : "");
    }

    static bool HasDigit(string s) {
        foreach (char c in s) if (char.IsDigit(c)) return true;
        return false;
    }
    static bool Digits(string s) {
        if (s.Trim().Length == 0) return false;
        foreach (char c in s.Trim()) if (!char.IsDigit(c) && c != ',' && c != '.') return false;
        return true;
    }

    // показания не цифрами («без напряжения», пусто) или нули другой разрядности - нули по разрядности
    void ZerosFor(int row) {
        if (pu.Cell(row, 11).Length == 0) pu.SetCell(row, 11, "6+2");
        string v = pu.Cell(row, 5);
        if (!HasDigit(v) || (Digits(v) && v.Replace("0", "").Replace(",", "").Replace(".", "").Length == 0)) pu.SetCell(row, 5, Zeros(pu.Cell(row, 11)));
    }

    public PotScheme Scheme() {
        PotScheme s = new PotScheme();
        string u = V("pot_u");
        s.Uuch = u.StartsWith("10") ? 10 : u.StartsWith("6") ? 6 : 0.38;
        string uc = V("pot_uchet");
        s.Uchet = uc.Contains("ТН") ? 2 : uc.Contains("ТТ") ? 1 : 0;
        if (s.Uuch < 1 && s.Uchet == 2) s.Uchet = 1;
        s.Aron = V("pot_aron") == "Арона";
        s.Abonent = !V("balans").StartsWith("РУП");
        double d;
        if (Num(V("pot_d"), out d) && d > 0) s.D = d;
        s.Rezhim = V("rezhim").Length > 0 ? V("rezhim") : "непрерывная работа";
        if (Num(V("pot_tg"), out d)) s.Tg = d;
        s.TgWhat = V("tg_vid").Length > 0 ? V("tg_vid") : "остальные потребители";
        s.WpMeter = V("pot_wp") == "1";
        s.Chain = V("pot_chain") == "1";
        s.Reactive = V("pot_react") == "1";
        s.Popr = V("pot_popr") == "1";
        s.Numbers = V("pot_num") == "1";
        double r, x, dp, dq, unt;
        if (V("tr_tip").Length > 0 && V("tr_tip") != "нет" && Num(V("tr_r"), out r) && Num(V("tr_x"), out x) && Num(V("tr_dp"), out dp) && Num(V("tr_dq"), out dq) && Num(V("tr_u"), out unt)) {
            s.Tr = new TrafoInfo();
            s.Tr.Type = V("tr_tip"); s.Tr.R = r; s.Tr.X = x; s.Tr.DP = dp; s.Tr.DQ = dq; s.Tr.Unt = unt;
            s.Tr.Name = "Т-1"; s.Tr.Ot = V("tr_ot");
            s.Trs.Add(s.Tr);
        }
        // 30.11: ещё трансформаторы - Т-2, Т-3 ... по порядку строк (номер - как в схеме, даже если Т-1 нет)
        for (int i = 0; i < trafo2.Count; i++) {
            string tt = trafo2.Cell(i, 0);
            if (tt.Length == 0 || tt == "нет") continue;
            if (!Num(trafo2.Cell(i, 1), out unt) || !Num(trafo2.Cell(i, 4), out dp)) continue;
            TrafoInfo t2 = new TrafoInfo();
            t2.Type = tt; t2.Unt = unt; t2.DP = dp;
            if (Num(trafo2.Cell(i, 2), out r)) t2.R = r;
            if (Num(trafo2.Cell(i, 3), out x)) t2.X = x;
            if (Num(trafo2.Cell(i, 5), out dq)) t2.DQ = dq;
            t2.Name = "Т-" + (i + 2); t2.Ot = trafo2.Cell(i, 6);
            s.Trs.Add(t2);
        }
        if (s.Trs.Count != 1) s.Tr = null;
        if (s.Trs.Count == 1) s.Tr = s.Trs[0];
        // приборы учёта: номер по строке, свои ТТ («ТТ тока» не «-») и ТН
        for (int i = 0; i < pu.Count; i++) {
            if (pu.Empty(i) && i > 0) continue;
            PotMeter m = new PotMeter();
            m.No = i + 1;
            string a = pu.Cell(i, 8), b = pu.Cell(i, 9);
            m.TT = a.Length > 0 && a != "-";
            m.TN = b.Length > 0 && b != "-";
            s.Meters.Add(m);
        }
        int n = 0;
        for (int i = 0; i < linii.Count; i++) {
            if (linii.Cell(i, 1).Length == 0) continue;
            PotLine l = new PotLine();
            l.Name = "L" + (++n);
            l.Mark = linii.Cell(i, 1);
            l.U = Kabel.Volt(linii.Cell(i, 0));
            KabelInfo k = Kabel.Find(l.Mark, linii.Cell(i, 0));
            if (k != null) l.Kind = k.Kind;
            double v;
            if (Num(linii.Cell(i, 2), out v)) l.L = v;
            if (Num(linii.Cell(i, 3), out v)) l.R0 = v;
            l.R = Num(linii.Cell(i, 4), out v) ? v : l.R0 * l.L * (l.OnePhase ? 2 : 1);   // 17.12: пустая ячейка - однофазной тоже фаза + ноль
            if (Num(linii.Cell(i, 5), out v)) { l.X0 = v; l.X = v * l.L; }
            if (Num(linii.Cell(i, 6), out v)) l.Q30 = v;
            l.TgD = k != null && k.Section > 95 ? 0.025 : 0.03;
            l.Ot = linii.Cell(i, 7);
            s.Lines.Add(l);
        }
        return s;
    }

    // под разделом: схема одной строкой и проверочный расчёт за месяц (744 ч)
    void PotNote() {
        if (linii == null) return;
        PotScheme s = Scheme();
        string t = "Схема: " + s.Summary() + ". В документ - " + s.Steps().Count + " шаг(ов) расчёта с формулами.";
        double wa;
        if (Num(V("pot_test"), out wa) && wa > 0) {
            List<string> log = new List<string>();
            double sum = s.Calc(wa, wa * s.Tg, 744, log);
            t += "\nПроверка (744 ч, Wа = " + PotScheme.N(wa) + " кВт·ч): " + string.Join(", ", log.ToArray()) + " -> потери ≈ " + Math.Round(sum).ToString(CultureInfo.InvariantCulture) +
                " кВт·ч, учёт с поправкой " + Math.Round(s.Abonent ? wa + sum : wa - sum).ToString(CultureInfo.InvariantCulture) + " кВт·ч.";
        }
        potNote.Text = t;
        if (IsHandleCreated) LayoutCards();
    }

    // текст «Потерь» после схемы: элементы, сведения для расчёта, порядок расчёта с формулами
    public string PoteriXml() {
        PotScheme s = Scheme();
        StringBuilder x = new StringBuilder();
        x.Append(Omml.P("2. Элементы схемы:", true, false));
        if (s.Tree) { TreeXml(s, x); return x.ToString() + RestXml(s); }
        // 05.12: без прибора учёта - потребление по расчёту установленной мощности
        bool noPu = V("bez_pu") == "1";
        if (noPu) x.Append(Omml.P("Прибор расчетного учета отсутствует - потребление электроэнергии определяется расчетом по установленной мощности подключаемой нагрузки.", false, true));
        else x.Append(Omml.P("Расчетный учет электроэнергии - на напряжении " + PotScheme.Uv(s.Uuch) + " кВ, " + (s.Uchet == 0 ? "счетчик прямого включения" :
            s.Uchet == 1 ? "через трансформаторы тока (" + (s.Aron ? "неполнофазная схема подключения счетчика" : "полнофазная схема подключения счетчика") + ")" :
            "через трансформаторы тока и напряжения") + ".", false, true));
        if (s.Lines.Count > 0) {
            x.Append(Omml.P(noPu ? "Линии электропередачи между электроустановкой и границей балансовой принадлежности:" : "Линии электропередачи между точкой учета и границей балансовой принадлежности:", false, true));
            bool hv = false;
            int one = 0;
            foreach (PotLine l in s.Lines) { if (!l.Low) hv = true; if (l.OnePhase) one++; }
            // 17.12 (образец Приложения 8): однофазные линии 0,22 кВ - в таблице сопротивление одного провода «Rф = R0 = r0·L»,
            // в порядке расчёта - только формула «Rл = Rф + R0» (13), без чисел; вперемешку с трёхфазными - «Rл, Ом»
            bool all1 = one == s.Lines.Count;
            string rh = one == 0 ? "Rл = r0·L, Ом" : all1 ? "Rф = R0 = r0·L, Ом" : "Rл, Ом";
            List<string[]> rows = new List<string[]>();
            foreach (PotLine l in s.Lines) {
                if (hv) rows.Add(new string[] { l.Name, PotScheme.N(l.U), l.Kind, l.Mark, PotScheme.N(l.L), PotScheme.N(l.R0), PotScheme.N(l.R), l.X0 >= 0 ? PotScheme.N(l.X0) : "-", l.X >= 0 ? PotScheme.N(l.X) : "-", l.Q30 >= 0 ? PotScheme.N(l.Q30) : "-", TgdText(l) });
                else rows.Add(new string[] { l.Name, PotScheme.N(l.U), l.Kind, l.Mark, PotScheme.N(l.L), PotScheme.N(l.R0), PotScheme.N(all1 ? l.R / 2 : l.R) });
            }
            if (hv) x.Append(Omml.Table(new string[] { "№", "Uн, кВ", "Вид", "Марка, сечение", "L, км", "r0, Ом/км", "Rл, Ом", "x0, Ом/км", "Xл, Ом", "q30, квар/км", "tgδ" }, rows,
                new int[] { 500, 700, 600, 1700, 750, 900, 950, 850, 850, 900, 600 }));
            else x.Append(Omml.Table(new string[] { "№", "Uн, кВ", "Вид", "Марка, сечение", "L, км", "r0, Ом/км", rh }, rows,
                new int[] { 600, 900, 800, 3100, 1100, 1300, 1500 }));
            x.Append(Omml.P("Удельные сопротивления - ТКП 460-2017 (33240), приложение Б, или паспортные данные.", false, true));
        }
        if (s.Tr != null) {
            x.Append(Omml.P("Силовой трансформатор:", false, true));
            List<string[]> tr = new List<string[]>();
            tr.Add(new string[] { s.Tr.Type, PotScheme.N(s.Tr.Unt), PotScheme.N(s.Tr.R), PotScheme.N(s.Tr.X), PotScheme.N(s.Tr.DP), PotScheme.N(s.Tr.DQ) });
            x.Append(Omml.Table(new string[] { "Тип", "Uнт, кВ", "Rт, Ом", "Xт, Ом", "ΔPхх, кВт", "ΔQхх, квар" }, tr, new int[] { 2300, 1300, 1400, 1400, 1450, 1450 }));
        }
        return x.ToString() + RestXml(s);
    }

    // 17.12: tgδ кабеля 6-110 кВ (постоянные потери Qз·tgδ·T) - в таблице линий, в порядке расчёта только формулы
    static string TgdText(PotLine l) { return !l.Low && l.Kind == "КЛ" && l.Q30 > 0 ? PotScheme.N(l.TgD) : "-"; }

    // 30.11: схема «деревом» - приборы учёта, трансформаторы и линии с колонкой «энергия (от чего)»
    void TreeXml(PotScheme s, StringBuilder x) {
        List<PotScheme.Node> nodes = s.Nodes(null);
        List<string> tt = new List<string>(), direct = new List<string>(), all = new List<string>();
        foreach (PotMeter m in s.Meters) { all.Add(m.No.ToString()); if (m.TT) tt.Add(m.No.ToString()); else direct.Add(m.No.ToString()); }
        string uch = "Приборы расчетного учета электроэнергии: ПУ " + string.Join(", ", all.ToArray()) + " (на напряжении " + PotScheme.Uv(s.Uuch) + " кВ";
        if (tt.Count > 0 && direct.Count > 0) uch += "; через трансформаторы тока - ПУ " + string.Join(", ", tt.ToArray()) + ", прямого включения - ПУ " + string.Join(", ", direct.ToArray());
        else if (tt.Count > 0) uch += "; через трансформаторы тока";
        else uch += "; прямого включения";
        if (tt.Count > 0) uch += ", " + (s.Aron ? "неполнофазная схема подключения счетчика" : "полнофазная схема подключения счетчика");
        x.Append(Omml.P(uch + ").", false, true));
        x.Append(Omml.P("Энергия элемента схемы - по приборам учета за ним и по элементам, которые питаются через него.", false, true));
        List<string[]> tr = new List<string[]>();
        foreach (PotScheme.Node n in nodes)
            if (n.Tr != null) tr.Add(new string[] { n.Name, n.Tr.Type, PotScheme.N(n.Tr.Unt), PotScheme.N(n.Tr.R), PotScheme.N(n.Tr.X), PotScheme.N(n.Tr.DP), PotScheme.N(n.Tr.DQ), PotScheme.OtText(n) });
        if (tr.Count > 0) {
            x.Append(Omml.P("Силовые трансформаторы:", false, true));
            x.Append(Omml.Table(new string[] { "№", "Тип", "Uнт, кВ", "Rт, Ом", "Xт, Ом", "ΔPхх, кВт", "ΔQхх, квар", "Энергия (от чего)" }, tr,
                new int[] { 600, 1700, 800, 900, 900, 1000, 1000, 2300 }));
        }
        // 17.12: низковольтные - все однофазные: сопротивление одного провода «Rф = R0 = r0·L» (как в образце), иначе Rл
        bool ph1 = false, all1 = true, xl = false;
        foreach (PotScheme.Node n in nodes) if (n.Line != null && n.Line.Low) { if (n.Line.OnePhase) ph1 = true; else all1 = false; }
        // 17.12: реактивные потери высоковольтной линии считаются через Xл - тогда в таблице и x0, Xл
        foreach (PotScheme.Node n in nodes) if (s.Reactive && n.Line != null && !n.Line.Low && n.Line.X > 0) xl = true;
        foreach (bool high in new bool[] { true, false }) {
            List<string[]> rows = new List<string[]>();
            foreach (PotScheme.Node n in nodes) {
                if (n.Line == null || n.Line.Low == high) continue;
                PotLine l = n.Line;
                if (high && xl) rows.Add(new string[] { l.Name, PotScheme.N(l.U), l.Mark, PotScheme.N(l.L), PotScheme.N(l.R0), PotScheme.N(l.R), l.X >= 0 ? PotScheme.N(l.X) : "-", l.Q30 >= 0 ? PotScheme.N(l.Q30) : "-", TgdText(l), PotScheme.OtText(n) });
                else if (high) rows.Add(new string[] { l.Name, PotScheme.N(l.U), l.Mark, PotScheme.N(l.L), PotScheme.N(l.R0), PotScheme.N(l.R), l.Q30 >= 0 ? PotScheme.N(l.Q30) : "-", TgdText(l), PotScheme.OtText(n) });
                else rows.Add(new string[] { l.Name, PotScheme.Uv(l.U), l.Mark, PotScheme.N(l.L), PotScheme.N(l.R0), PotScheme.N(ph1 && all1 ? l.R / 2 : l.R), PotScheme.OtText(n) });
            }
            if (rows.Count == 0) continue;
            x.Append(Omml.P(high ? "Высоковольтные линии электропередачи:" : "Низковольтные линии электропередачи:", false, true));
            if (high && xl) x.Append(Omml.Table(new string[] { "№", "Uн, кВ", "Марка, сечение", "L, км", "r0, Ом/км", "Rл = r0·L, Ом", "Xл, Ом", "q30, квар/км", "tgδ", "Энергия (от чего)" }, rows,
                new int[] { 500, 700, 1600, 700, 800, 1000, 800, 900, 600, 1600 }));
            else if (high) x.Append(Omml.Table(new string[] { "№", "Uн, кВ", "Марка, сечение", "L, км", "r0, Ом/км", "Rл = r0·L, Ом", "q30, квар/км", "tgδ", "Энергия (от чего)" }, rows,
                new int[] { 500, 700, 1800, 800, 900, 1100, 900, 600, 1900 }));
            // 17.12: раньше при однофазных линиях вместо таблицы низковольтных линий шла одна строка-пояснение (таблица терялась)
            else x.Append(Omml.Table(new string[] { "№", "Uн, кВ", "Марка, сечение", "L, км", "r0, Ом/км", !ph1 ? "Rл = r0·L, Ом" : all1 ? "Rф = R0 = r0·L, Ом" : "Rл, Ом", "Энергия (от чего)" }, rows,
                new int[] { 500, 800, 2600, 900, 1000, 1200, 2200 }));
        }
        x.Append(Omml.P("Удельные сопротивления - ТКП 460-2017 (33240), приложение Б, или паспортные данные.", false, true));
    }

    // разделы 3 и 4 (сведения и порядок расчёта) - общие для обеих схем
    string RestXml(PotScheme s) {
        StringBuilder x = new StringBuilder();
        x.Append(Omml.P("3. Сведения для расчета:", true, false));
        x.Append(Omml.P("Режим работы объектов: " + s.Rezhim + ", дисперсионный коэффициент d = " + PotScheme.N(s.D) + ".", false, true));
        x.Append(Omml.P("Время работы в расчетном месяце T (ч) принимается по таблице:", false, true));
        List<string[]> mt = new List<string[]>();
        mt.Add(new string[] { "744", "672 / 696*", "744", "720", "744", "720", "744", "744", "720", "744", "720", "744" });
        x.Append(Omml.Table(new string[] { "январь", "февраль", "март", "апрель", "май", "июнь", "июль", "август", "сентябрь", "октябрь", "ноябрь", "декабрь" }, mt,
            new int[] { 720, 860, 640, 720, 560, 640, 640, 760, 940, 860, 780, 860 }, 18));
        x.Append(Omml.P("* в високосный год.", false, false));
        double npw, nkwh;
        Calc(out npw, out nkwh);
        // 10.12: без ПУ строку «Wа = ... кВт·ч (установленная мощность ...)» пользователь вычеркнул - её нет
        if (V("bez_pu") != "1") x.Append(Omml.P("Потребление активной энергии за расчетный месяц определяется по показаниям расчетных приборов учета электрической энергии: " + (s.Tree ? "Wа ПУi" : "Wа") + ", кВт·ч.", false, true));
        // 17.12: одни однофазные линии - реактивная энергия в расчёте не участвует, строки нет (как в образце)
        if (s.NeedWp) x.Append(Omml.P(s.WpMeter ? "Потребление реактивной энергии за расчетный месяц - по показаниям расчетных приборов учета: Wр, квар·ч."
            : "Потребление реактивной энергии за расчетный месяц при отсутствии показаний: Wр = Wа·tgφ, где tgφ = " + PotScheme.N(s.Tg) + ".", false, true));
        x.Append(Omml.P("4. Порядок расчета:", true, false));
        int n = 0;
        foreach (PotStep p in s.Steps()) {
            n++;
            x.Append(Omml.P("4." + n + " " + p.Text, false, true));
            foreach (string m in p.Math) x.Append(Omml.MathP(m));
        }
        return x.ToString();
    }

    // под таблицей линий: откуда взяты величины и какой формулой считать
    void KabelNote() {
        List<string> lines = new List<string>();
        for (int i = 0; i < linii.Count; i++) {
            string mark = linii.Cell(i, 1);
            if (mark.Length == 0) continue;
            KabelInfo k = Kabel.Find(mark, linii.Cell(i, 0));
            string own = R0Of(mark);
            string from = own.Length > 0 ? "r0 - из справочника программы [БС: кабель и r0]" : k != null ? "ТКП табл. " + k.Table + " (" + k.What + ")" : "марки нет в таблицах ТКП - r0 впишите сами";
            lines.Add("L" + (i + 1) + " " + mark + ": " + from + "; " + Kabel.Formula(k, linii.Cell(i, 0)));
        }
        kabelNote.Text = lines.Count == 0 ? "Марка - из списка или своя («АВБбШв 4х120», «СИП-2 3х70+1х54,6», «АС-50»): r0, x0, q30 подставятся по таблицам ТКП 460-2017" : string.Join("\n", lines.ToArray());
        kabelNote.Text += "\n«Энергия от» (схема с несколькими ПУ или трансформаторами): что питается через этот элемент - номера ПУ и элементы: «1, 3», «L4, L6, ПУ 9», «Т-1». " +
            "Пусто у всех - одна цепочка: учёт -> линии -> трансформатор -> линии.";
        if (IsHandleCreated) LayoutCards();
    }

    static bool Num(string s, out double d) {
        return double.TryParse(s.Trim().Replace(',', '.'), NumberStyles.Float, CultureInfo.InvariantCulture, out d);
    }

    // 0,12276 - запятая, до 5 знаков, без лишних нулей
    static string Fmt(double d) {
        return Math.Round(d, 5).ToString("0.#####", CultureInfo.InvariantCulture).Replace('.', ',');
    }

    void Enable() {
        bool m = V("minus_on") == "1";
        foreach (string k in new string[] { "minus_x", "minus_y", "minus" }) { Control c = inp[k]; c.Enabled = m; c.BackColor = m ? St.Input : St.Disabled; }
    }

    // ---------- строки из частей ----------

    void OnChanged(string key) {
        if (Array.IndexOf(AddrKeys, key) >= 0) { Compose("adres"); Compose("adres_kr"); Compose("obekt_full"); Compose("obekt_adres"); Compose("paket"); }
        else if (key == "obekt" || key == "kod") {
            Compose("obekt_full"); Compose("obekt_adres");
            if (key == "obekt") {
                SetAuto("obekt_kr", V("obekt")); Compose("paket");
                // вставили строку целиком (резкий рост длины) - разобрать сразу; набирают руками - при выходе из поля
                int len = V("obekt").Length;
                if (len - obLen > 15 && IsHandleCreated) BeginInvoke(new MethodInvoker(delegate { ObjectLine(); }));
                obLen = len;
                DetectVid();
            }
        }
        else if (key == "abonent" || key == "tel") { Compose("potr"); if (key == "abonent") AbonentFill(); }
        else if (key == "pitanie") Compose("mesto");
        else if (key.StartsWith("ezs_")) Compose("akt_dop");
        else if (key == "minus_x" || key == "minus_y") Compose("minus");
        else if (key.StartsWith("plomba") || key == "va_tok") Compose("plomby");
        else if (key == "inzh") Compose("inzh_fio");
        else if (key == "dog_nom") { Compose("paket"); Compose("potr"); }
        else if (key == "kart") Compose("potr");
        else if (key == "shema") ShemaNote();
        else if (key == "rezhim") { string d = DOf(V("rezhim")); if (d.Length > 0) SetV("pot_d", d); }
        else if (key == "tg_vid") { foreach (string[] x in TgVidy) if (x[0] == V("tg_vid")) SetV("pot_tg", x[1]); }
        else if (key == "tr_tip") { TrFor(); TrNote(); }
        else if (key == "vid_obekta") ApplyPreset();
        else if (key == "data_akt") {
            // даты справки следуют за датой акта, пока их не меняли отдельно
            foreach (string k in new string[] { "data_pu", "data_podp" }) if (aktWas.Length == 0 || V(k) == aktWas) SetV(k, V("data_akt"));
            aktWas = V("data_akt");
        }
        else if (key == "pot_uchet") UchetFor();
        if (key == "balans") Compose("liniya");
        if (key == "pot_u") Compose("mesto");
        if (key.StartsWith("pot_") || key.StartsWith("tr_")) PotEnable();
        if (key.StartsWith("pot_") || key.StartsWith("tr_") || key == "balans" || key == "rezhim" || key == "tg_vid") PotNote();
    }

    void SetAuto(string key, string v) {
        // поле, которое не правили руками, - следует за источником
        string old;
        if (autos.TryGetValue(key, out old) && V(key).Replace("\r\n", "\n") != old.Replace("\r\n", "\n")) return;
        bool was = loading;
        loading = true;
        try { SetV(key, v); } finally { loading = was; }
        autos[key] = v;
    }

    void Compose(string key) { SetAuto(key, AutoOf(key)); }

    void ComposeAll() { foreach (string k in Composed) Compose(k); SetAuto("obekt_kr", V("obekt")); }

    void ResetAutos() { foreach (string k in Composed) autos[k] = ""; autos["obekt_kr"] = ""; }

    string Street() {
        string ul = V("ulica").Length > 0 ? (V("ulica_tip") + " " + V("ulica")).Trim() : "";
        string dom = V("dom");
        if (dom.Length == 0) return ul;
        // «43» -> «ул. Авиационная, д. 43»; «в районе дома №43» -> «ул. Авиационная в районе дома №43»
        bool num = char.IsDigit(dom[0]);
        return (ul + (num ? (ul.Length > 0 ? ", " : "") + "д. " + dom : " " + dom)).Trim();
    }

    string AutoOf(string key) {
        switch (key) {
            case "adres": {
                List<string> p = new List<string>();
                if (V("obl").Length > 0) p.Add(V("obl"));
                if (V("rayon").Length > 0) p.Add(V("rayon"));
                if (V("selsovet").Length > 0) p.Add(Ss(V("selsovet")));
                if (V("np").Length > 0) p.Add((V("np_tip") + " " + V("np")).Trim());
                if (Street().Length > 0) p.Add(Street());
                return string.Join(", ", p.ToArray());
            }
            case "adres_kr": {
                List<string> p = new List<string>();
                if (V("np").Length > 0) p.Add((V("np_tip") + " " + V("np")).Trim());
                if (Street().Length > 0) p.Add(Street());
                string a = string.Join(", ", p.ToArray());
                return a;
            }
            case "obekt_full":
                return V("obekt").Length == 0 ? "" : "«" + V("obekt") + (V("adres").Length > 0 ? " по адресу: " + V("adres") : "") + (V("kod").Length > 0 ? " (" + V("kod") + ")" : "") + "»";
            case "obekt_adres":
                return V("obekt").Length == 0 ? "" : V("obekt") + (V("adres").Length > 0 ? " по адресу: " + V("adres") + "." : "") + (V("kod").Length > 0 ? " (" + V("kod") + ")" : "");
            case "potr":
                // 03.12: в наряде после названия - договор, телефон - после адреса
                return V("abonent").Length == 0 ? "" : V("abonent") + (DogKart().Length > 0 ? " (" + DogKart() + ")" : "");
            case "minus":
                return V("minus_x").Length == 0 && V("minus_y").Length == 0 ? "" : "Данные прибора учёта № " + V("minus_x") + " минусуются от данных прибора учёта № " + V("minus_y") + ".";
            case "plomby": return SealsText();
            case "liniya": {
                // акт приемки, п. 3: сама линия, длина и на чьём балансе (без «от ... до»)
                List<string> p = new List<string>();
                for (int i = 0; i < linii.Count; i++) {
                    string mark = linii.Cell(i, 1);
                    if (mark.Length == 0) continue;
                    KabelInfo k = Kabel.Find(mark, linii.Cell(i, 0));
                    double u = Kabel.Volt(linii.Cell(i, 0)), l;
                    string len = Num(linii.Cell(i, 2), out l) ? " L=" + Math.Round(l * 1000).ToString(CultureInfo.InvariantCulture) + " м" : "";
                    p.Add((k != null ? k.Kind : "КЛ") + "-" + (u < 1 ? (u < 0.3 ? "0,22" : "0,4") : linii.Cell(i, 0)) + " кВ " + mark + len);
                }
                if (p.Count == 0) return "";
                return string.Join(", ", p.ToArray()) + " - на балансе " + (V("balans").StartsWith("РУП") ? "РУП «МИНСКЭНЕРГО»" : "абонента") + ".";
            }
            case "inzh_fio": return EngineerFull(V("inzh"));
            case "akt_dop": {
                // «Тип зарядок Mode 3, 29 колонок, 29 коннекторов.»
                List<string> p = new List<string>();
                int k;
                if (int.TryParse(V("ezs_kol"), out k)) p.Add(k + " " + Plural(k, "колонка", "колонки", "колонок"));
                if (int.TryParse(V("ezs_kon"), out k)) p.Add(k + " " + Plural(k, "коннектор", "коннектора", "коннекторов"));
                if (p.Count == 0) return "";
                return (V("ezs_tip").Length > 0 ? "Тип зарядок " + V("ezs_tip") + ", " : "") + string.Join(", ", p.ToArray()) + ".";
            }
            case "mesto": {
                // «КТПБ-4726» -> «КТПБ-4726, РУ-0,4 кВ» (секцию и рубильник дописывают через запятую)
                if (V("pitanie").Length == 0) return "";
                string u = V("pot_u").Length > 0 ? V("pot_u") : "0,4 кВ";
                return V("pitanie") + ", РУ-" + u;
            }
            case "paket": {
                string n = (V("dog_nom").Length > 0 ? "Дог " + V("dog_nom") + " " : "") + V("np") + " " + ShortObject();
                foreach (char ch in Path.GetInvalidFileNameChars()) n = n.Replace(ch, '_');
                while (n.Contains("  ")) n = n.Replace("  ", " ");
                return n.Trim().TrimEnd('.');
            }
        }
        return "";
    }

    static string Plural(int n, string one, string few, string many) {
        int a = Math.Abs(n) % 100, b = a % 10;
        if (a >= 11 && a <= 14) return many;
        return b == 1 ? one : b >= 2 && b <= 4 ? few : many;
    }

    static string Ss(string s) {
        string l = s.ToLowerInvariant();
        return l.Contains("с/с") || l.Contains("сельсовет") ? s : s + " с/с";
    }

    // «Возведение мобильной базовой станции БС-6966» -> «БС-6966» (для названия папки), иначе - первые слова
    string ShortObject() {
        string o = V("obekt");
        Match m = Regex.Match(o, @"[А-ЯA-Z]{1,4}\s*-\s*\d+");
        if (m.Success) return m.Value.Replace(" ", "");
        string[] w = o.Split(new char[] { ' ' }, StringSplitOptions.RemoveEmptyEntries);
        return string.Join(" ", w, 0, Math.Min(3, w.Length));
    }

    // пломбы одного счётчика (строка pu): «МЭСБ 4948093; ВА(63)-МЭСБ 4948094, МЭСБ 4948095; ИК-МЭСБ 4948096;» - как прежняя общая строка
    string SealsOf(int row) {
        string mk = V("plomba_marka");
        string pre = mk.Length > 0 ? mk + " " : "";
        List<string> parts = new List<string>();
        List<string> kk = SealRegistry.Numbers(pu.Cell(row, PlKK)), va = SealRegistry.Numbers(pu.Cell(row, PlVA));
        if (kk.Count > 0) parts.Add(Join(pre, kk));
        if (va.Count > 0) parts.Add("ВА" + (V("va_tok").Length > 0 ? "(" + V("va_tok") + ")" : "") + "-" + Join(pre, va));
        foreach (string[] s in Seals.Parse(pu.Cell(row, PlDr))) {
            List<string> n = SealRegistry.Numbers(s[1]);
            if (n.Count > 0) parts.Add(s[0] + "-" + Join(pre, n));
        }
        return parts.Count == 0 ? "" : string.Join("; ", parts.ToArray()) + ";";
    }

    // счётчик строки pu в акте - «тип № номер» (как «ПУТИПНОМ1»); ни типа, ни номера - «ПУ 2»
    string MeterOf(int row) {
        string tp = pu.Cell(row, 1), n = pu.Cell(row, 2);
        string r = (tp + (n.Length > 0 ? " № " + n : "")).Trim();
        return r.Length > 0 ? r : "ПУ " + (row + 1);
    }

    // 15.12: «Пломбы в акте». Пломбы только у первого счётчика (один счётчик) - одной строкой, как раньше; есть у других -
    // по счётчикам, каждый с новой строки: «тип № номер: пломбы» (счётчик без пломб - пропуск)
    string SealsText() {
        List<string> lines = new List<string>();
        bool others = false;
        for (int i = 0; i < pu.Count; i++) {
            string s = SealsOf(i);
            if (s.Length == 0) continue;
            if (i > 0) others = true;
            lines.Add(MeterOf(i) + ": " + s);
        }
        if (lines.Count == 0) return "";
        return others ? string.Join("\r\n", lines.ToArray()) : SealsOf(0);
    }

    // строки «Пломбы в акте» (собранные или поправленные руками): [счётчик, пломбы]; строка без «счётчик: » - пломбы счётчика first
    public static List<string[]> SealLines(string plomby, string first) {
        List<string[]> r = new List<string[]>();
        foreach (string raw in (plomby ?? "").Replace("\r", "").Split('\n')) {
            string line = raw.Trim();
            if (line.Length == 0) continue;
            int c = line.IndexOf(": ");
            if (c > 0) r.Add(new string[] { line.Substring(0, c).Trim(), line.Substring(c + 2).Trim() });
            else r.Add(new string[] { first, line });
        }
        return r;
    }

    // поле «ПЛОМБЫ» акта: пломбы первого счётчика, дальше - с новой строки такое же предложение на каждый следующий счётчик
    // (head «тип № номер» mid «пломбы» tail - слова абзаца шаблона вокруг «ПУТИПНОМ1» и «ПЛОМБЫ»)
    public static string AktSeals(List<string[]> lines, string head, string mid, string tail) {
        if (lines.Count == 0) return "";
        StringBuilder sb = new StringBuilder(lines[0][1]);
        for (int k = 1; k < lines.Count; k++) sb.Append(tail).Append('\n').Append(head).Append(lines[k][0]).Append(mid).Append(lines[k][1]);
        return sb.ToString();
    }

    // есть ли пломбы в строках счётчиков (пакет новой версии)
    bool SealsInRows() {
        for (int i = 0; i < pu.Count; i++) if (pu.Cell(i, PlKK).Length > 0 || pu.Cell(i, PlVA).Length > 0 || pu.Cell(i, PlDr).Length > 0) return true;
        return false;
    }

    // повтор номера пломбы в пакете (у двух счётчиков или дважды у одного) - в отчёт пломб он попадёт один раз; подсказка - красным
    void PlNote() {
        Dictionary<string, bool> seen = new Dictionary<string, bool>();
        List<string> rep = new List<string>();
        for (int i = 0; i < pu.Count; i++) {
            List<string> nums = SealRegistry.Numbers(pu.Cell(i, PlKK));
            nums.AddRange(SealRegistry.Numbers(pu.Cell(i, PlVA)));
            foreach (string[] s in Seals.Parse(pu.Cell(i, PlDr))) nums.AddRange(SealRegistry.Numbers(s[1]));
            foreach (string n in nums) {
                if (!seen.ContainsKey(n)) seen[n] = true;
                else if (!rep.Contains(n)) rep.Add(n);
            }
        }
        string was = plNote.Text;
        if (rep.Count > 0) {
            plNote.Text = "Повтор номера пломбы: " + string.Join(", ", rep.ToArray()) + " - номер пломбы один на один счётчик, проверьте";
            plNote.ForeColor = St.Bad;
        } else {
            plNote.Text = "Номера пломб - в разделе «Приборы учёта», в строке своего счётчика: КК (клеммная крышка), ВА (вводной автомат), " +
                "другие («ИК 333; ДСТП 444»)";
            plNote.ForeColor = St.Hint;
        }
        if (plNote.Text != was && was.Length > 0 && IsHandleCreated) BeginInvoke(new MethodInvoker(LayoutCards));   // высота подсказки другая
    }

    static string Join(string pre, List<string> nums) {
        List<string> r = new List<string>();
        foreach (string n in nums) r.Add(pre + n);
        return string.Join(", ", r.ToArray());
    }

    // ---------- схема ----------

    void PickShema() {
        using (OpenFileDialog d = new OpenFileDialog()) {
            d.Title = "Схема питания (фото или скан)";
            d.Filter = "Картинки (*.jpg;*.jpeg;*.png;*.bmp)|*.jpg;*.jpeg;*.png;*.bmp|Все файлы (*.*)|*.*";
            try { if (File.Exists(V("shema"))) d.InitialDirectory = Path.GetDirectoryName(V("shema")); } catch { }
            if (d.ShowDialog(this) == DialogResult.OK) SetV("shema", d.FileName);
        }
    }

    void ShemaNote() {
        string f = V("shema");
        if (f.Length == 0) { shemaNote.Text = "схема не выбрана - в «потерях» останется место под схему (вставите в Word)"; shemaNote.ForeColor = St.Hint; return; }
        try {
            using (Image im = Image.FromFile(f)) { shemaNote.Text = "схема: " + Path.GetFileName(f) + ", " + im.Width + "×" + im.Height; shemaNote.ForeColor = St.Good; }
        } catch (Exception ex) { shemaNote.Text = "схема не открывается: " + ex.Message; shemaNote.ForeColor = St.Bad; }
    }

    // ---------- окно ----------

    Control BuildNav() {
        Panel nav = new Panel();
        nav.Dock = DockStyle.Left;
        nav.Width = St.NavWidth;
        nav.BackColor = St.Nav;
        Label title = new Label();
        title.Text = "Пакет документов";
        title.Font = new Font("Segoe UI", 15f, FontStyle.Bold);
        title.ForeColor = Color.White;
        title.SetBounds(22, 22, 210, 34);
        Label sub = new Label();
        sub.Text = "юр лица: БС, ЭЗС и др.";
        sub.Font = St.Small;
        sub.ForeColor = St.NavText;
        sub.SetBounds(24, 58, 210, 20);
        nav.Controls.Add(title);
        nav.Controls.Add(sub);
        NavItem back = new NavItem("← Назад", false);
        back.SetBounds(0, 90, nav.Width, back.Height);
        back.Click += delegate { GoBack(); };
        nav.Controls.Add(back);
        int y = 130;
        foreach (Card c in cards) {
            NavItem n = new NavItem(c.Name, false);
            n.Mark = St.TintOf(c.Name).Mark;
            n.SetBounds(0, y, nav.Width, n.Height);
            Card card = c;
            n.Click += delegate { content.AutoScrollPosition = new Point(0, Math.Max(0, card.Panel.Top - content.AutoScrollPosition.Y - 4)); };
            nav.Controls.Add(n);
            y += n.Height;
        }
        NavItem req = new NavItem("Обязательные поля", true);
        req.Click += delegate { SetupRequired(); };
        NavItem openItem = new NavItem("Открыть сохранённый…", true);
        openItem.Click += delegate { OpenSaved(false); };
        NavItem sample = new NavItem("Новый по образцу…", true);
        sample.Click += delegate { OpenSaved(true); };
        tip.SetToolTip(sample, "Новый пакет из прошлого: абонент, договор, счётчики, схема учёта, подписи - как там; объект, адрес, номера, пломбы, даты - заново");
        NavItem folder = new NavItem("Папка пакетов (БС)", true);
        folder.Click += delegate {
            try { Directory.CreateDirectory(Folder(here)); Process.Start("explorer.exe", "\"" + Folder(here) + "\""); }
            catch (Exception ex) { MessageBox.Show(this, ex.Message, Text); }
        };
        NavItem dirs = new NavItem("Справочники (списки)", true);
        dirs.Click += delegate {
            try { Process.Start("notepad.exe", "\"" + lists.File + "\""); } catch (Exception ex) { MessageBox.Show(this, ex.Message, Text); }
        };
        NavItem[] low = { req, sample, openItem, folder, dirs };
        foreach (NavItem n in low) { n.Anchor = AnchorStyles.Left | AnchorStyles.Bottom | AnchorStyles.Right; nav.Controls.Add(n); }
        nav.Resize += delegate {
            int yy = nav.ClientSize.Height - 16;
            for (int i = low.Length - 1; i >= 0; i--) { yy -= low[i].Height; low[i].SetBounds(0, yy, nav.Width, low[i].Height); }
        };
        St.FitNav(nav);
        return nav;
    }

    Control BuildHeader() {
        Panel p = new Panel();
        p.Dock = DockStyle.Top;
        p.Height = 74;
        p.BackColor = St.Back;
        head.Font = St.Big;
        head.ForeColor = St.Text;
        head.AutoSize = true;
        head.Location = new Point(28, 14);
        headSub.Font = St.Small;
        headSub.ForeColor = St.Hint;
        headSub.AutoSize = true;
        headSub.Location = new Point(30, 46);
        p.Controls.Add(head);
        p.Controls.Add(headSub);
        return p;
    }

    Control BuildBottom() {
        Panel p = new Panel();
        p.Dock = DockStyle.Bottom;
        p.Height = 66;
        p.BackColor = St.Surface;
        p.Paint += delegate(object s, PaintEventArgs e) { using (Pen pen = new Pen(St.Border)) e.Graphics.DrawLine(pen, 0, 0, p.Width, 0); };
        Button clear = Ui.Button("Очистить", false);
        clear.SetBounds(24, 14, 110, 38);
        clear.Click += delegate {
            if (dirty && MessageBox.Show(this, "Очистить форму? Введённое пропадёт.", Text, MessageBoxButtons.YesNo, MessageBoxIcon.Question,
                    MessageBoxDefaultButton.Button2) != DialogResult.Yes) return;
            Clear();
        };
        Button look = Ui.Button("Предпросмотр", false);
        look.Size = new Size(140, 38);
        look.Click += delegate { Preview(); };
        tip.SetToolTip(look, "Отмеченные документы - в Word, ничего не сохраняя (Ctrl+P)");
        Button save = Ui.Button("Сформировать пакет", true);
        save.Size = new Size(220, 40);
        save.Click += delegate { Save(true, true); };
        tip.SetToolTip(save, "Отмеченные документы - в папку «БС\\<название пакета>», данные - чтобы открыть заново (Ctrl+S)");
        status.AutoSize = false;
        status.Font = St.Base;
        status.TextAlign = ContentAlignment.MiddleLeft;
        p.Controls.Add(clear);
        p.Controls.Add(look);
        p.Controls.Add(save);
        p.Controls.Add(status);
        p.Resize += delegate {
            save.Location = new Point(p.ClientSize.Width - 24 - save.Width, 13);
            look.Location = new Point(save.Left - 10 - look.Width, 14);
            status.SetBounds(clear.Right + 20, 14, Math.Max(10, look.Left - clear.Right - 40), 38);
            status.Font = status.Width < 360 ? St.Small : St.Base;
        };
        return p;
    }

    void LayoutCards() {
        content.SuspendLayout();
        int full = content.Width - SystemInformation.VerticalScrollBarWidth;
        int w = Math.Max(640, Math.Min(full - 32, 1120));
        int x = Math.Max(16, (full - w) / 2);
        int y = 4 + content.AutoScrollPosition.Y;
        foreach (Card c in cards) {
            int h = c.Layout(w);
            c.Panel.Location = new Point(x + content.AutoScrollPosition.X, y);
            y += h + 10;
        }
        content.AutoScrollMinSize = new Size(0, y - content.AutoScrollPosition.Y + 6);
        content.ResumeLayout();
    }

    public void GoBack() {
        Hide();
        if (Home != null) Home.Return(Back);
        else if (Back != null && !Back.IsDisposed) { Back.Show(); Back.Activate(); }
    }

    // ---------- данные ----------

    static string First(List<string> l) { return l.Count > 0 ? l[0] : ""; }
    static string Up(string s) { return s.Length == 0 ? s : char.ToUpper(s[0]) + s.Substring(1); }

    public void Clear() {
        loading = true;
        try {
            foreach (KeyValuePair<string, Control> kv in inp) if (!(kv.Value is DateBox) && !(kv.Value is Seg)) SetV(kv.Key, "");
            foreach (string k in new string[] { "dog_data", "data_razgr", "data_pu", "data_podp", "data_akt" }) ((DateBox)inp[k]).Value = DateTime.Today;
            pu.Value = "";
            moshn.Value = "";
            linii.Value = "";
            trafo2.Value = "";
            PlNote();
            SetV("obl", memory.Get("БСОбласть", First(lists.Get("БС: область"))));
            SetV("rayon", memory.Get("БСРайон", First(lists.Get("БС: район"))));
            SetV("np_tip", "д.");
            SetV("ulica_tip", "ул.");
            SetV("deyat", First(lists.Get("БС: характер деятельности")));
            SetV("plomba_marka", memory.Get("БСМаркировка", First(lists.Get("БС: маркировка пломб"))));
            SetV("punkt1", First(lists.Get("БС: доп. соглашение, пункт 1")));
            // тарифная группа - как в прошлый раз (если она ещё в списке), иначе промышленные до 750 кВА; вид объекта поменяет
            string tar = memory.Get("БСТариф", "");
            if (!lists.Get("БС: тарифная группа").Contains(tar)) {
                tar = First(lists.Get("БС: тарифная группа"));
                foreach (string t in lists.Get("БС: тарифная группа")) if (t.Contains("до 750")) { tar = t; break; }
            }
            SetV("tarif", tar);
            SetV("tret", "-");
            SetV("prim", "-");
            SetV("vid", "включение");
            SetV("prichina", First(lists.Get("Наряд: причина")));
            SetV("pot_u", "0,4 кВ");
            SetV("pot_uchet", "прямой");
            SetV("pot_aron", "полнофазная");
            SetV("balans", "абонента");
            SetV("tr_tip", "нет");
            SetV("rezhim", memory.Get("БСРежим", "непрерывная работа"));
            SetV("pot_d", DOf(V("rezhim")));
            SetV("tg_vid", "остальные потребители");
            SetV("pot_tg", "0,33");
            SetV("pot_chain", "1");
            string eng = memory.Get("БСИнженер", "");
            SetV("inzh", Engineers().Contains(eng) ? eng : First(Engineers()));
            SetV("nach", memory.Get("БСНачальник", First(Names())));
            SetV("nach_dolzh", memory.Get("БСДолжностьНачальника", First(lists.Get("Должность начальника"))));
            string docs = memory.Get("БСДокументы", "11111");
            for (int i = 0; i < Docs.Length; i++) SetV(Docs[i][0], i < docs.Length && docs[i] == '0' ? "" : "1");
            ResetAutos();
            ComposeAll();
            savedName = null;
            autoVid = "";
            obLen = 0;
            puCount = pu.Count;
        } finally { loading = false; }
        dirty = false;
        ObNote();
        Enable();
        PotEnable();
        TrNote();
        ShowStarts();
        aktWas = V("data_akt");
        ShemaNote();
        head.Text = "Новый пакет документов";
        headSub.ForeColor = St.Hint;
        headSub.Text = "Заполните договор, объект, приборы учёта, мощность, линии - строки документов собираются сами";
        RefreshState();
    }

    public Dictionary<string, string> Data() {
        Dictionary<string, string> d = new Dictionary<string, string>();
        foreach (string k in inp.Keys) d[k] = V(k);
        d["pu"] = pu.Value;
        d["moshn"] = moshn.Value;
        d["linii"] = linii.Value;
        d["trafo2"] = trafo2.Value;
        // 15.12: пломбы - только в строках pu (общих plomba_klemm / plomba_vvod / plomba_drugoe не пишем: в отчёте пломб был бы повтор)
        return d;
    }

    void OpenSaved(bool asSample) {
        string dir = DataFolder(here);
        if (!Directory.Exists(dir) || Directory.GetFiles(dir, "*.txt").Length == 0) { MessageBox.Show(this, "Сохранённых пакетов документов пока нет.", Text); return; }
        if (dirty && MessageBox.Show(this, "Пакет не сохранён. Открыть другой? Введённое здесь пропадёт.", Text, MessageBoxButtons.YesNo, MessageBoxIcon.Question,
                MessageBoxDefaultButton.Button2) != DialogResult.Yes) return;
        using (SavedDialog dlg = new SavedDialog(dir, 3)) {
            if (dlg.ShowDialog(this) != DialogResult.OK || dlg.Chosen == null) return;
            try { if (asSample) LoadSample(dlg.Chosen); else LoadSaved(dlg.Chosen); }
            catch (Exception ex) { MessageBox.Show(this, "Не удалось открыть:\n" + ex.Message, Text); }
        }
    }

    public void LoadSaved(string file) {
        Dictionary<string, string> d = DogovorForm.ReadData(file);
        string name = Path.GetFileNameWithoutExtension(file);
        Clear();
        loading = true;
        try {
            foreach (string k in new List<string>(inp.Keys)) { string v; if (d.TryGetValue(k, out v)) SetV(k, v); }
            foreach (string k in new string[] { "pu", "moshn", "linii", "trafo2" }) { string v; if (d.TryGetValue(k, out v)) SetV(k, v); }
            // 15.12: пакет прежней версии - общие пломбы (КК, ВА, другие) к первому счётчику; сохранится уже по счётчикам
            if (!SealsInRows())
                foreach (string k in new string[] { "plomba_klemm", "plomba_vvod", "plomba_drugoe" }) {
                    string v;
                    if (d.TryGetValue(k, out v)) pu.SetCell(0, PlCol(k), v.Replace("\r", "").Replace("\n", "; ").Trim());   // ячейка - одна строка
                }
            PlNote();
            // пакет, сохранённый раньше: вид объекта - по наименованию (без подстановок), у зарядных станций тип зарядок - Mode 3
            if (V("vid_obekta").Length == 0) SetV("vid_obekta", VidOf(V("obekt")));
            if (V("vid_obekta") == Presets[1][0] && V("ezs_tip").Length == 0) SetV("ezs_tip", "Mode 3");
            foreach (string k in Composed) autos[k] = AutoOf(k);
            autos["obekt_kr"] = V("obekt");
            // схемы по старому пути нет (другой компьютер, перенесли папку) - копия в папке пакета
            if (V("shema").Length > 0 && !File.Exists(V("shema")))
                foreach (string ext in new string[] { ".jpg", ".jpeg", ".png", ".bmp" }) {
                    string f = Path.Combine(Path.Combine(Folder(here), name), ShemaName + ext);
                    if (File.Exists(f)) { SetV("shema", f); break; }
                }
            savedName = name;
            obLen = V("obekt").Length;
            puCount = pu.Count;
        } finally { loading = false; }
        ObNote();
        dirty = false;
        Enable();
        PotEnable();
        TrNote();
        ShowStarts();
        aktWas = V("data_akt");
        ShemaNote();
        LayoutCards();
        head.Text = "Пакет «" + name + "»";
        headSub.ForeColor = St.Hint;
        string when;
        d.TryGetValue("сохранён", out when);
        headSub.Text = "открыт сохранённый (" + (when ?? "") + ") - исправьте и сформируйте заново";
        RefreshState();
    }

    // новый пакет по образцу сохранённого (тот же абонент - соседняя БС, ещё одна ЭЗС): общее остаётся, своё у объекта - очищается
    public void LoadSample(string file) {
        LoadSaved(file);
        string name = Path.GetFileNameWithoutExtension(file);
        loading = true;
        try {
            foreach (string k in new string[] { "obekt", "kod", "selsovet", "np", "ulica", "dom", "pitanie", "shema",
                    "minus_x", "minus_y", "pot_test", "ezs_kol", "ezs_kon" }) SetV(k, "");
            foreach (string k in Composed) SetV(k, "");
            SetV("minus_on", "");
            foreach (string k in new string[] { "data_razgr", "data_pu", "data_podp", "data_akt" }) ((DateBox)inp[k]).Value = DateTime.Today;
            // счётчики: № , показания, поверка и пломбы (номера пломб у каждого объекта свои) - заново
            for (int i = 0; i < pu.Count; i++) {
                pu.SetCell(i, 2, ""); pu.SetCell(i, 5, Zeros(pu.Cell(i, 11))); pu.SetCell(i, 6, ""); pu.SetCell(i, 7, "");
                pu.SetCell(i, PlKK, ""); pu.SetCell(i, PlVA, ""); pu.SetCell(i, PlDr, "");
            }
            PlNote();
            for (int i = 0; i < linii.Count; i++) { linii.SetCell(i, 2, ""); linii.SetCell(i, 4, ""); }
            ResetAutos();
            ComposeAll();
            savedName = null;
            autoVid = "";
            obLen = 0;
            puCount = pu.Count;
        } finally { loading = false; }
        dirty = false;
        aktWas = V("data_akt");
        Enable();
        KabelNote();
        TrNote();
        PotNote();
        ShemaNote();
        ObNote();
        ShowStarts();
        LayoutCards();
        head.Text = "Новый пакет по образцу";
        headSub.ForeColor = St.Hint;
        headSub.Text = "из «" + name + "»: впишите объект (строку из бумаг), питание, счётчики (№), длины линий, мощность, пломбы";
        RefreshState();
    }

    const string ShemaName = "Схема питания";
    // слова предложения о пломбах в акте (шаблон bs_akt.docx; свой шаблон - слова из него, AktWords)
    const string AktHead = "Клемная крышка прибора учета ", AktMid = " опломбирована пломбой ";
    List<string[]> aktSeals = new List<string[]>();

    void SaveData(string name) {
        string dir = DataFolder(here);
        Directory.CreateDirectory(dir);
        StringBuilder sb = new StringBuilder();
        sb.Append("# Данные пакета БС для программы «Оформление договора» (открыть заново, пломбы - в отчёт пломб)\r\n");
        sb.Append("сохранён=").Append(DateTime.Now.ToString("dd.MM.yyyy HH:mm")).Append("\r\n");
        foreach (KeyValuePair<string, string> kv in Data()) sb.Append(kv.Key).Append('=').Append(Memory.Escape(kv.Value)).Append("\r\n");
        // для отчёта пломб: дата, договор, адрес - как у договоров; № учёта у пломбы - её счётчика (строка pu), pu1_zav - пакетам прежних версий
        sb.Append("data=").Append(Memory.Escape(V("data_akt"))).Append("\r\n");
        sb.Append("pu1_zav=").Append(Memory.Escape(pu.Cell(0, 2))).Append("\r\n");
        string file = Path.Combine(dir, name + ".txt"), tmp = file + ".tmp";
        File.WriteAllText(tmp, sb.ToString(), new UTF8Encoding(true));
        if (File.Exists(file)) File.Replace(tmp, file, null);
        else File.Move(tmp, file);
    }

    // ---------- значения для шаблонов ----------

    public Dictionary<string, string> Compose(List<Dictionary<string, string>> puRows, List<Dictionary<string, string>> mRows, List<Dictionary<string, string>> lRows) {
        Dictionary<string, string> v = new Dictionary<string, string>();
        v["ДОГНОМ"] = V("dog_nom");
        // 05.12: номера договора нет (впишут) - и дату не ставить (у поля даты всегда есть значение - было бы «сегодня»)
        // 10.12: дата договора не введена (в поле осталась сегодняшняя по умолчанию) - пустая линия, не сегодняшняя
        v["ДОГДАТА"] = DogDataKnown() ? V("dog_data") : "____________";
        v["АБОНЕНТ"] = V("abonent");
        v["ТЕЛЕФОН"] = V("tel");
        v["ОБЪЕКТ"] = V("obekt_full");
        string dt = V("deyat").Trim().TrimEnd('.');
        v["ДЕЯТЕЛЬНОСТЬ"] = dt.Length > 0 ? dt : "электрическая энергия используется для электроснабжения базовой станции";
        v["ОБЪЕКТАДРЕС"] = V("obekt_adres");
        v["ОБЪЕКТКР"] = V("obekt_kr");
        v["АДРЕС"] = V("adres").TrimEnd('.');
        v["АДРЕСКР"] = V("adres_kr");
        v["АДРЕСНАР"] = V("adres_kr") + (V("selsovet").Length > 0 ? " (" + Ss(V("selsovet")) + ")" : "") + (V("tel").Length > 0 ? ", тел. " + V("tel") : "");
        v["ПИТАНИЕ"] = V("pitanie");
        // 10.12: строка «Абонент:» - сначала договор и карточка, потом наименование: «дог. 11041/26, ООО «...»»; карточки нет - «дог. 11041»
        List<string> ab = new List<string>();
        if (DogKart().Length > 0) ab.Add(DogKart());
        if (V("abonent").Length > 0) ab.Add(V("abonent"));
        v["АБОНЕНТДОГ"] = string.Join(", ", ab.ToArray());
        v["ДАТАРАЗГР"] = V("data_razgr");
        v["ЛИНИЯ"] = V("liniya");
        v["АКТДОП"] = V("akt_dop").Length > 0 ? " " + V("akt_dop") : "";
        v["МЕСТО"] = V("mesto");
        v["МИНУС"] = V("minus_on") == "1" && V("minus").Length > 0 ? V("minus") : "";
        v["ПЛОМБЫ"] = V("plomby");
        v["ПУНКТ1"] = V("punkt1");
        v["ТАРИФГР"] = V("tarif");
        v["ТРЭТ"] = V("tret");
        v["ПРИМ"] = V("prim");
        v["ВИД"] = V("vid") == "отключение" ? "отключение" : "включение";
        DateTime gd;
        v["ГОДНАР"] = (DateTime.TryParseExact(V("data_podp"), "dd.MM.yyyy", null, System.Globalization.DateTimeStyles.None, out gd) ? gd.Year : DateTime.Today.Year).ToString();
        v["ПРИЧИНА"] = V("prichina");
        v["ПОТРЕБИТЕЛЬ"] = V("potr");
        v["ИНЖЕНЕР"] = V("inzh");
        v["ИНЖЕНЕРФИО"] = V("inzh_fio").Length > 0 ? V("inzh_fio") : V("inzh");
        v["НАЧАЛЬНИК"] = V("nach");
        // 24.11: должность начальника - на выбор (ГРП / ОПСУ); в доп. соглашении у ГРП - «Начальник ГРП ОПСУ», как в образце
        string pos = V("nach_dolzh").Length > 0 ? V("nach_dolzh") : "Начальник ГРП";
        v["НАЧДОЛЖН"] = pos;
        v["НАЧДОЛЖНДС"] = pos == "Начальник ГРП" ? "Начальник ГРП  ОПСУ" : pos;
        v["ДАТАПУ"] = V("data_pu");
        v["ДАТАПОДП"] = V("data_podp");
        DateTime a = ((DateBox)inp["data_akt"]).Value;
        v["ДАТААКТ"] = "«" + a.Day + "» " + Months[a.Month - 1] + " " + a.Year + " г";
        // строки таблиц: ПУ, мощность (в доп. соглашении - у строки ПУ своя мощность), линии
        for (int i = 0; i < pu.Count; i++) {
            if (pu.Empty(i) && i > 0) continue;
            Dictionary<string, string> r = new Dictionary<string, string>();
            string kv = pu.Cell(i, 6);
            r["ПУН"] = (puRows.Count + 1).ToString();
            r["ПУТОЧКА"] = pu.Cell(i, 0);
            r["ПУТИП"] = pu.Cell(i, 1);
            r["ПУНОМЕР"] = pu.Cell(i, 2);
            r["ПУВ"] = pu.Cell(i, 3);
            r["ПУА"] = pu.Cell(i, 4);
            // 10.12: показания по зонам («Т1 076743,06; Т2 042973,30») - как есть; пусто или без цифр - нулями по разрядности
            r["ПУПОКАЗ"] = Digits(pu.Cell(i, 5)) || HasDigit(pu.Cell(i, 5)) ? pu.Cell(i, 5) : Zeros(pu.Cell(i, 11));
            r["ПУКВ"] = kv.Length > 0 && char.IsDigit(kv[kv.Length - 1]) ? kv + " кв." : kv;
            r["ПУГОД"] = pu.Cell(i, 7);
            r["ПУГОДГ"] = pu.Cell(i, 7).Length > 0 ? pu.Cell(i, 7) + " г." : "";
            r["ПУТТ"] = pu.Cell(i, 8);
            r["ПУТН"] = pu.Cell(i, 9);
            r["ПУК"] = pu.Cell(i, 10);
            r["ПУТИПНОМ"] = pu.Cell(i, 1) + (pu.Cell(i, 2).Length > 0 ? "\n№ " + pu.Cell(i, 2) : "");
            int m = Math.Min(puRows.Count, moshn.Count - 1);
            r["ММОЩН"] = Power(moshn.Cell(m, 1));
            r["МРЕЖИМ"] = r["ММОЩН"].Length > 0 ? Mode(moshn.Cell(m, 3), moshn.Cell(m, 4)) : "";
            if (r["ММОЩН"].Length > 0 && r["МРЕЖИМ"].Length > 0) r["ММОЩН"] += ",";
            r["ОБЪЕКТАДРЕС"] = v["ОБЪЕКТАДРЕС"];
            r["ТАРИФГР"] = v["ТАРИФГР"];
            r["ТРЭТ"] = v["ТРЭТ"];
            r["ПРИМ"] = v["ПРИМ"];
            puRows.Add(r);
        }
        if (V("bez_pu") == "1") {
            // 05.12: без счётчика - одна строка «прибор учёта отсутствует»; в доп. соглашении мощность - сумма нагрузок, режим - расчётное
            // потребление в месяц (Σ P·Ки·ч/сут·дней; без выходных - 30,5 дня, как в расчётах проектов)
            puRows.Clear();
            Dictionary<string, string> r = new Dictionary<string, string>();
            r["ПУН"] = "1";
            r["ПУТОЧКА"] = pu.Cell(0, 0).Length > 0 && pu.Cell(0, 1).Length == 0 ? pu.Cell(0, 0) : "-";
            r["ПУТИП"] = "без ПУ";
            foreach (string k in new string[] { "ПУНОМЕР", "ПУВ", "ПУА", "ПУПОКАЗ", "ПУГОД", "ПУТТ", "ПУТН", "ПУК" }) r[k] = "-";
            r["ПУКВ"] = "";
            r["ПУГОДГ"] = "";
            r["ПУТИПНОМ"] = "без ПУ";
            double p, kwh;
            Calc(out p, out kwh);
            double rz;
            r["ММОЩН"] = Num(V("razr_moshn").Replace("кВт", ""), out rz) && rz > 0 ? Fmt(rz) + " кВт" : p > 0 ? Fmt(p) + " кВт" : "";
            // 10.12: разрешённая мощность - «1,5 кВт по т.ч.у.» (расчётное потребление пользователь вычеркнул)
            r["МРЕЖИМ"] = rz > 0 ? "по т.ч.у." : kwh > 0 ? "расчётное потребление " + Math.Round(kwh, 2).ToString("0.00", CultureInfo.InvariantCulture).Replace('.', ',') + " кВт·ч в месяц" : "по расчёту";
            r["ОБЪЕКТАДРЕС"] = v["ОБЪЕКТАДРЕС"];
            r["ТАРИФГР"] = v["ТАРИФГР"];
            r["ТРЭТ"] = v["ТРЭТ"];
            r["ПРИМ"] = v["ПРИМ"];
            puRows.Add(r);
        }
        if (V("bez_pu") == "1") v["ПУТИПНОМ1"] = "";
        else if (puRows.Count > 0) v["ПУТИПНОМ1"] = puRows[0]["ПУТИП"] + (puRows[0]["ПУНОМЕР"].Length > 0 ? " № " + puRows[0]["ПУНОМЕР"] : "");
        else v["ПУТИПНОМ1"] = "";
        // 15.12: пломбы по счётчикам - в акте на каждый счётчик с пломбами своё предложение «Клемная крышка прибора учета <тип № номер>
        // опломбирована пломбой <его пломбы>» (строки «Пломбы в акте»: «тип № номер: пломбы»). Одна строка без «тип № номер: » -
        // как раньше: первый счётчик и строка целиком
        aktSeals = SealLines(V("plomby"), v["ПУТИПНОМ1"]);
        if (V("bez_pu") != "1" && aktSeals.Count > 0) {
            v["ПУТИПНОМ1"] = aktSeals[0][0];
            v["ПЛОМБЫ"] = AktSeals(aktSeals, AktHead, AktMid, "");
        }
        for (int i = 0; i < moshn.Count; i++) {
            if (moshn.Empty(i) && i > 0) continue;
            Dictionary<string, string> r = new Dictionary<string, string>();
            r["МН"] = (mRows.Count + 1).ToString();
            r["МНАГР"] = moshn.Cell(i, 0);
            r["ММОЩН"] = Power(moshn.Cell(i, 1));
            r["МКИ"] = "-";                    // 10.12: коэффициент использования в таблицу не ставят никогда - прочерк
            r["МВРЕМЯ"] = moshn.Cell(i, 3);
            r["МВЫХ"] = moshn.Cell(i, 4);
            mRows.Add(r);
        }
        for (int i = 0; i < linii.Count; i++) {
            if (linii.Empty(i) && i > 0) continue;
            Dictionary<string, string> r = new Dictionary<string, string>();
            r["ЛН"] = (lRows.Count + 1).ToString();
            r["ЛU"] = linii.Cell(i, 0);
            r["ЛМАРКА"] = linii.Cell(i, 1);
            r["ЛДЛИНА"] = linii.Cell(i, 2);
            r["ЛR0"] = linii.Cell(i, 3);
            r["ЛR"] = linii.Cell(i, 4);
            r["ЛX0"] = linii.Cell(i, 5);
            r["ЛQ30"] = linii.Cell(i, 6);
            KabelInfo kb = Kabel.Find(linii.Cell(i, 1), linii.Cell(i, 0));
            r["ЛТАБЛ"] = kb != null ? "ТКП 460-2017, табл. " + kb.Table : "";
            r["ЛФОРМУЛА"] = Kabel.Formula(kb, linii.Cell(i, 0));
            lRows.Add(r);
        }
        return v;
    }

    // 05.12: без счётчика - сумма мощностей нагрузок, кВт, и расчётное потребление в месяц, кВт·ч: P·Ки·часов в сутки·дней
    // (без выходных - 30,5; «N выходных» в неделю - 30,5·(7-N)/7); Ки «-» или пусто - 1
    public void Calc(out double power, out double kwh) {
        power = 0; kwh = 0;
        for (int i = 0; i < moshn.Count; i++) {
            double pw, ki, h;
            if (!Num(moshn.Cell(i, 1).Replace("кВт", ""), out pw)) continue;
            if (!Num(moshn.Cell(i, 2), out ki)) ki = 1;
            Match m = Regex.Match(moshn.Cell(i, 3), @"\d+([.,]\d+)?");
            h = m.Success && Num(m.Value, out h) ? h : 24;
            Match w = Regex.Match(moshn.Cell(i, 4), @"(\d)");
            double days = w.Success ? 30.5 * (7 - int.Parse(w.Value)) / 7.0 : 30.5;
            power += pw;
            kwh += pw * ki * h * days;
        }
    }

    // «20» -> «20 кВт»
    static string Power(string s) {
        s = s.Trim();
        if (s.Length == 0) return s;
        return char.IsDigit(s[s.Length - 1]) ? s + " кВт" : s;
    }

    // доп. соглашение: «24 ч/сут, без выходных»
    static string Mode(string time, string days) {
        string t = time.Trim().TrimEnd('.');
        string d = days.Trim();
        if (d.Length > 0) d = char.ToLower(d[0]) + d.Substring(1);
        return (t + (t.Length > 0 && d.Length > 0 ? ", " : "") + d).Trim();
    }

    // 10.12: доп. соглашение старого шаблона - вставить столбец «Показания» (поле «ПУПОКАЗ») перед «ТРЭТ»; ширина - у «Тарифной группы»
    // 10.12: в шаблоне наряда год был вписан руками («202»+«5»/«6» в соседних кусках текста) - заменить полем «ГОДНАР»
    static readonly Regex GodRx = new Regex("202</w:t></w:r>(<w:r(?: [^>]*)?>(?:<w:rPr>(?:(?!</w:rPr>).)*</w:rPr>)?<w:t>)[0-9]</w:t>", RegexOptions.Singleline);
    static bool NaryadGod(string src, string dst) {
        try {
            List<ZipEntry> entries = Zip.Read(src);
            bool changed = false;
            foreach (ZipEntry e in entries) {
                if (e.Name != "word/document.xml") continue;
                string x = Encoding.UTF8.GetString(e.GetData());
                string y = GodRx.Replace(x, "«ГОДНАР»</w:t></w:r>$1</w:t>");
                if (y != x) { e.SetData(new UTF8Encoding(false).GetBytes(y)); changed = true; }
            }
            if (!changed) return false;
            Zip.Write(dst, entries);
            return true;
        } catch { return false; }
    }

    // 10.12: «дог. 11041/26» (договор/карточка), без карточки - «дог. 11041»
    string DogKart() {
        string d = V("dog_nom"), k = V("kart");
        if (d.Length == 0) return k.Length > 0 ? "карт. " + k : "";
        return "дог. " + d + (k.Length > 0 ? "/" + k : "");
    }

    // 10.12 (правка пользователя по справке): без «Наименование плательщика:» - сразу «Абонент: ...»; «Адрес: ...» - с двоеточием
    // (справка, акт, потери). Старый шаблон правится в рабочей копии
    static readonly Regex[] WordsRx = { new Regex("<w:t xml:space=\"preserve\">Наименование плательщика: *</w:t>"),
        new Regex("(<w:t(?: xml:space=\"preserve\")?>)Адрес «АДРЕС»"), new Regex("<w:t>Адрес</w:t>(</w:r>(?:(?!</w:p>).){0,400}?«АДРЕС»)", RegexOptions.Singleline) };
    static readonly string[] WordsTo = { "<w:t xml:space=\"preserve\"></w:t>", "$1Адрес: «АДРЕС»", "<w:t>Адрес:</w:t>$1" };
    static bool TplWords(string src, string dst) {
        try {
            List<ZipEntry> entries = Zip.Read(src);
            bool changed = false;
            foreach (ZipEntry e in entries) {
                if (e.Name != "word/document.xml") continue;
                string x = Encoding.UTF8.GetString(e.GetData()), y = x;
                for (int i = 0; i < WordsRx.Length; i++) y = WordsRx[i].Replace(y, WordsTo[i]);
                if (y != x) { e.SetData(new UTF8Encoding(false).GetBytes(y)); changed = true; }
            }
            if (!changed) return false;
            Zip.Write(dst, entries);
            return true;
        } catch { return false; }
    }

    // 10.12: в строке «Абонент: «АБОНЕНТ»» (акт, доп. соглашение, справка, потери) - поле «АБОНЕНТДОГ» (договор, карточка, наименование);
    // в преамбуле доп. соглашения («... и «АБОНЕНТ», именуемое...») остаётся одно наименование. Старый шаблон правится в рабочей копии
    static readonly Regex AbonRx = new Regex("(Абонент(?:</w:t>(?:(?!</w:p>).)*?<w:t(?: [^>]*)?>)?:(?:(?!</w:p>).)*?)«АБОНЕНТ»", RegexOptions.Singleline);
    static bool AbonentDog(string src, string dst) {
        try {
            List<ZipEntry> entries = Zip.Read(src);
            bool changed = false;
            foreach (ZipEntry e in entries) {
                if (e.Name != "word/document.xml") continue;
                string x = Encoding.UTF8.GetString(e.GetData());
                string y = AbonRx.Replace(x, "$1«АБОНЕНТДОГ»");
                if (y != x) { e.SetData(new UTF8Encoding(false).GetBytes(y)); changed = true; }
            }
            if (!changed) return false;
            Zip.Write(dst, entries);
            return true;
        } catch { return false; }
    }

    // 10.12: доп. соглашение - линии «в лице ____,» и «действующего на основании ____» заменяются текстом из формы
    static void DopsoglLico(string docx, string lico, string osnov) {
        List<ZipEntry> entries = Zip.Read(docx);
        bool changed = false;
        string under = "((?:<w:r(?: [^>]*)?>(?:<w:rPr>(?:(?!</w:rPr>).)*</w:rPr>)?<w:t>_+</w:t></w:r>)*)";
        foreach (ZipEntry e in entries) {
            if (e.Name != "word/document.xml") continue;
            string x = Encoding.UTF8.GetString(e.GetData()), was = x;
            if (lico.Length > 0)
                x = new Regex("<w:t>в лице_+</w:t></w:r>" + under, RegexOptions.Singleline).Replace(x, "<w:t xml:space=\"preserve\">в лице " + Esc(lico) + "</w:t></w:r>", 1);
            if (osnov.Length > 0)
                x = new Regex("<w:t xml:space=\"preserve\"> действующего на основании_+</w:t></w:r>" + under, RegexOptions.Singleline)
                    .Replace(x, "<w:t xml:space=\"preserve\"> действующего на основании " + Esc(osnov) + "</w:t></w:r>", 1);
            if (x != was) { e.SetData(new UTF8Encoding(false).GetBytes(x)); changed = true; }
        }
        if (changed) Zip.Write(docx, entries);
    }

    static string Esc(string s) { return s.Replace("&", "&amp;").Replace("<", "&lt;").Replace(">", "&gt;"); }

    // 10.12: доп. соглашение старого шаблона - в «№ п/п» строки ПУ стояла «1» (у всех строк), запятая после мощности - в шаблоне
    static bool DopsoglNomer(string src, string dst) {
        try {
            List<ZipEntry> entries = Zip.Read(src);
            bool changed = false;
            foreach (ZipEntry e in entries) {
                if (e.Name != "word/document.xml") continue;
                string x = Encoding.UTF8.GetString(e.GetData());
                int i = x.IndexOf("«ПУТОЧКА»");
                if (i < 0) return false;
                int r0 = x.LastIndexOf("<w:tr ", i), c1 = x.IndexOf("</w:tc>", r0);
                int one = x.IndexOf("<w:t>1</w:t>", r0);
                if (r0 < 0 || one < 0 || one > c1) return false;
                x = x.Substring(0, one) + "<w:t>«ПУН»</w:t>" + x.Substring(one + "<w:t>1</w:t>".Length);
                x = x.Replace("«ММОЩН»,</w:t>", "«ММОЩН»</w:t>");
                e.SetData(new UTF8Encoding(false).GetBytes(x)); changed = true;
            }
            if (!changed) return false;
            Zip.Write(dst, entries);
            return true;
        } catch { return false; }
    }

    static bool DopsoglPokaz(string src, string dst) {
        const string Wn = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        const int NEW = 1000;
        try {
            List<ZipEntry> entries = Zip.Read(src);
            foreach (ZipEntry e in entries) {
                if (e.Name != "word/document.xml") continue;
                XmlDocument d = new XmlDocument();
                d.PreserveWhitespace = true;
                using (MemoryStream ms = new MemoryStream(e.GetData())) d.Load(ms);
                XmlNamespaceManager ns = new XmlNamespaceManager(d.NameTable);
                ns.AddNamespace("w", Wn);
                XmlNode tbl = null;
                foreach (XmlNode t in d.SelectNodes("//w:tbl", ns)) if (t.InnerText.Contains("ТРЭТ") && t.InnerText.Contains("Тарифная группа")) { tbl = t; break; }
                if (tbl == null) return false;
                XmlNodeList cols = tbl.SelectNodes("w:tblGrid/w:gridCol", ns);
                if (cols.Count != 11) return false;
                XmlElement tgc = (XmlElement)cols[8];
                tgc.SetAttribute("w", Wn, (int.Parse(tgc.GetAttribute("w", Wn)) - NEW).ToString());
                XmlElement nc = (XmlElement)cols[9].CloneNode(true);
                nc.SetAttribute("w", Wn, NEW.ToString());
                cols[9].ParentNode.InsertBefore(nc, cols[9]);
                int ri = 0;
                foreach (XmlNode tr in tbl.SelectNodes("w:tr", ns)) {
                    XmlNodeList tcs = tr.SelectNodes("w:tc", ns);
                    if (tcs.Count == 2) {
                        XmlElement gs = (XmlElement)tcs[1].SelectSingleNode("w:tcPr/w:gridSpan", ns);
                        if (gs != null) gs.SetAttribute("val", Wn, (int.Parse(gs.GetAttribute("val", Wn)) + 1).ToString());
                        ri++;
                        continue;
                    }
                    XmlNode trt = tcs[tcs.Count - 2], tg = tcs[tcs.Count - 3];
                    XmlElement tgw = (XmlElement)tg.SelectSingleNode("w:tcPr/w:tcW", ns);
                    tgw.SetAttribute("w", Wn, (int.Parse(tgw.GetAttribute("w", Wn)) - NEW).ToString());
                    XmlNode c = trt.CloneNode(true);
                    ((XmlElement)c.SelectSingleNode("w:tcPr/w:tcW", ns)).SetAttribute("w", Wn, NEW.ToString());
                    XmlNodeList ts = c.SelectNodes(".//w:t", ns);
                    string was = trt.InnerText.Trim();
                    if (ts.Count > 0 && (was == "ТРЭТ" || was == "«ТРЭТ»")) {
                        ts[0].InnerText = was == "ТРЭТ" ? "Показания" : "«ПУПОКАЗ»";
                        for (int k = 1; k < ts.Count; k++) ts[k].InnerText = "";
                    }
                    trt.ParentNode.InsertBefore(c, trt);
                    ri++;
                }
                using (MemoryStream ms = new MemoryStream()) {
                    XmlWriterSettings ws = new XmlWriterSettings();
                    ws.Encoding = new UTF8Encoding(false);
                    using (XmlWriter xw = XmlWriter.Create(ms, ws)) d.Save(xw);
                    e.SetData(ms.ToArray());
                }
            }
            Zip.Write(dst, entries);
            return true;
        } catch { return false; }
    }

    // 05.12: справка без счётчика - «прошу ввести в расчёты объект по установленной мощности (прибор учёта отсутствует)»
    static void NoMeterText(string docx) {
        List<ZipEntry> entries = Zip.Read(docx);
        bool changed = false;
        foreach (ZipEntry e in entries) {
            if (e.Name != "word/document.xml") continue;
            string x = Encoding.UTF8.GetString(e.GetData()), was = x;
            x = x.Replace("прошу ввести в расчёты следующие приборы учета", "прошу ввести в расчёты объект по установленной мощности (прибор учёта отсутствует)");
            x = x.Replace("Данные приборов учета для производства расчетов", "Данные для производства расчетов");
            // акт, п. 3: «...сторон от <дата> прибор учета электроэнергии, отходящая КЛ...» - без счётчика: «...сторон от <дата> КЛ ... - на балансе абонента»
            x = x.Replace("<w:t xml:space=\"preserve\"> прибор учета электроэнергии, отходящая </w:t>", "<w:t xml:space=\"preserve\"> </w:t>");
            // акт: строки про пломбу клеммной крышки счётчика нет
            x = Regex.Replace(x, "<w:p[ >](?:(?!</w:p>).)*?Клемная крышка прибора учета(?:(?!</w:p>).)*</w:p>", "", RegexOptions.Singleline);
            if (x != was) { e.SetData(new UTF8Encoding(false).GetBytes(x)); changed = true; }
        }
        if (changed) Zip.Write(docx, entries);
    }

    // 15.12: слова абзаца акта о пломбах вокруг полей: [до «ПУТИПНОМ1», между ним и «ПЛОМБЫ», после «ПЛОМБЫ»]; нет такого абзаца - null
    static string[] AktWords(string tpl) {
        const string Wn = "http://schemas.openxmlformats.org/wordprocessingml/2006/main", A = "«ПУТИПНОМ1»", B = "«ПЛОМБЫ»";
        try {
            foreach (ZipEntry e in Zip.Read(tpl)) {
                if (e.Name != "word/document.xml") continue;
                XmlDocument d = new XmlDocument();
                d.PreserveWhitespace = true;
                using (MemoryStream ms = new MemoryStream(e.GetData())) d.Load(ms);
                XmlNamespaceManager ns = new XmlNamespaceManager(d.NameTable);
                ns.AddNamespace("w", Wn);
                foreach (XmlNode p in d.SelectNodes("//w:p", ns)) {
                    StringBuilder sb = new StringBuilder();
                    foreach (XmlNode x in p.SelectNodes(".//w:t", ns)) sb.Append(x.InnerText);
                    string s = sb.ToString();
                    int a = s.IndexOf(A), b = s.IndexOf(B);
                    if (a < 0 || b < a + A.Length) continue;
                    string[] r = { s.Substring(0, a), s.Substring(a + A.Length, b - a - A.Length), s.Substring(b + B.Length) };
                    // в словах другое поле шаблона - так не повторить, слова по умолчанию
                    if (Regex.IsMatch(r[0] + r[1] + r[2], "«[□¶]?[A-ZА-ЯЁ0-9_]+»")) return null;
                    return r;
                }
            }
        } catch { }
        return null;
    }

    // 15.12: абзац акта с предложениями о пломбах (по счётчикам - через перенос строки) -> каждое предложение своим абзацем
    // (тот же отступ первой строки и шрифт). Абзац - тот, в тексте которого есть start
    static void BreaksToParagraphs(string docx, string start) {
        const string Wn = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        List<ZipEntry> entries = Zip.Read(docx);
        bool changed = false;
        foreach (ZipEntry e in entries) {
            if (e.Name != "word/document.xml") continue;
            XmlDocument d = new XmlDocument();
            d.PreserveWhitespace = true;
            using (MemoryStream ms = new MemoryStream(e.GetData())) d.Load(ms);
            XmlNamespaceManager ns = new XmlNamespaceManager(d.NameTable);
            ns.AddNamespace("w", Wn);
            List<XmlNode> paras = new List<XmlNode>();
            foreach (XmlNode p in d.SelectNodes("//w:p[w:r/w:br]", ns)) paras.Add(p);
            foreach (XmlNode p in paras) {
                StringBuilder sb = new StringBuilder();
                foreach (XmlNode x in p.SelectNodes("w:r/w:t", ns)) sb.Append(x.InnerText);
                if (sb.ToString().IndexOf(start) < 0) continue;
                XmlNode pPr = p.SelectSingleNode("w:pPr", ns), cur = p;
                List<XmlNode> kids = new List<XmlNode>();
                foreach (XmlNode k in p.ChildNodes) kids.Add(k);
                foreach (XmlNode r in kids) {
                    if (r == pPr) continue;
                    if (cur != p) cur.AppendChild(r);
                    if (r.LocalName != "r" || r.NamespaceURI != Wn) continue;
                    XmlNode rPr = r.SelectSingleNode("w:rPr", ns), piece = r;
                    List<XmlNode> parts = new List<XmlNode>();
                    foreach (XmlNode k in r.ChildNodes) parts.Add(k);
                    foreach (XmlNode k in parts) {
                        if (k == rPr) continue;
                        bool br = k.LocalName == "br" && k.NamespaceURI == Wn && ((XmlElement)k).GetAttribute("type", Wn).Length == 0;
                        if (br) {
                            r.RemoveChild(k);
                            XmlElement np = d.CreateElement("w", "p", Wn);
                            if (pPr != null) np.AppendChild(pPr.CloneNode(true));
                            cur.ParentNode.InsertAfter(np, cur);
                            XmlElement nr = d.CreateElement("w", "r", Wn);
                            if (rPr != null) nr.AppendChild(rPr.CloneNode(true));
                            np.AppendChild(nr);
                            cur = np;
                            piece = nr;
                        } else if (piece != r) piece.AppendChild(k);
                    }
                }
                changed = true;
            }
            if (!changed) continue;
            using (MemoryStream ms = new MemoryStream()) {
                XmlWriterSettings ws = new XmlWriterSettings();
                ws.Encoding = new UTF8Encoding(false);
                using (XmlWriter xw = XmlWriter.Create(ms, ws)) d.Save(xw);
                e.SetData(ms.ToArray());
            }
        }
        if (changed) Zip.Write(docx, entries);
    }

    // заполнить один документ: строки таблиц (ПУ, мощность, линии) -> поля «ИМЯ_1», «ИМЯ_2»...; потери - со своей схемой
    public string Fill(string[] doc, string output) {
        string tpl = Path.Combine(here, doc[1]);
        if (!File.Exists(tpl)) throw new FileNotFoundException("Нет шаблона " + doc[1] + " рядом с программой");
        List<Dictionary<string, string>> puRows = new List<Dictionary<string, string>>(), mRows = new List<Dictionary<string, string>>(), lRows = new List<Dictionary<string, string>>();
        Dictionary<string, string> v = Compose(puRows, mRows, lRows);
        List<string> temps = new List<string>();
        // 10.12: доп. соглашение - столбец «Показания» перед «ТРЭТ»; шаблон старый (не заменился) - добавить в рабочей копии
        if (doc[1] == "bs_dopsogl.docx" && !DocxTemplate.Fields(tpl).Contains("ПУПОКАЗ")) {
            string up = output + ".pokaz.tmp";
            if (DopsoglPokaz(tpl, up)) { temps.Add(up); tpl = up; }
        }
        if (doc[1] == "bs_dopsogl.docx" && !DocxTemplate.Fields(tpl).Contains("ПУН")) {
            string up = output + ".nomer.tmp";
            if (DopsoglNomer(tpl, up)) { temps.Add(up); tpl = up; }
        }
        {
            string up = output + ".words.tmp";
            if (TplWords(tpl, up)) { temps.Add(up); tpl = up; }
        }
        if (!DocxTemplate.Fields(tpl).Contains("АБОНЕНТДОГ")) {
            string up = output + ".abon.tmp";
            if (AbonentDog(tpl, up)) { temps.Add(up); tpl = up; }
        }
        if (doc[1] == "bs_dopsogl.docx" && V("ds_mesto").Length > 0)
            foreach (Dictionary<string, string> r in puRows) r["ПУТОЧКА"] = V("ds_mesto");
        if (doc[1] == "bs_naryad.docx" && !DocxTemplate.Fields(tpl).Contains("ГОДНАР")) {
            string up = output + ".god.tmp";
            if (NaryadGod(tpl, up)) { temps.Add(up); tpl = up; }
        }
        // 15.12: пломбы нескольких счётчиков - предложение на каждый словами абзаца шаблона (свой шаблон - свои слова)
        string[] aw = null;
        if (doc[1] == "bs_akt.docx" && V("bez_pu") != "1" && aktSeals.Count > 1) {
            aw = AktWords(tpl);
            if (aw != null) v["ПЛОМБЫ"] = AktSeals(aktSeals, aw[0], aw[1], aw[2]);
            else aw = new string[] { AktHead, AktMid, "" };
        }
        List<string> fields = DocxTemplate.Fields(tpl);
        string cur = tpl;
        try {
            string[][] tables = { new string[] { "ПУТОЧКА", "pu" }, new string[] { "МНАГР", "m" }, new string[] { "ЛМАРКА", "l" } };
            foreach (string[] t in tables) {
                if (!fields.Contains(t[0])) continue;
                List<Dictionary<string, string>> rows = t[1] == "pu" ? puRows : t[1] == "m" ? mRows : lRows;
                if (rows.Count == 0) rows.Add(new Dictionary<string, string>());
                string next = output + "." + t[1] + ".tmp";
                temps.Add(next);
                DocxTemplate.ExpandRows(cur, next, t[0], null, rows, new string[0], new string[] { "ОБЪЕКТАДРЕС", "ТАРИФГР", "ТРЭТ", "ПРИМ" });
                cur = next;
                for (int i = 0; i < rows.Count; i++) foreach (KeyValuePair<string, string> kv in rows[i]) v[kv.Key + "_" + (i + 1)] = kv.Value;
            }
            v["ПОТЕРИРАСЧЕТ"] = "@@ПОТЕРИ@@";
            DocxTemplate.Fill(cur, output, v);
            if (doc[1] == "bs_poteri.docx" && V("shema").Length > 0) PutShema(output, V("shema"));
            if (doc[1] == "bs_poteri.docx") Omml.Insert(output, "@@ПОТЕРИ@@", PoteriXml());
            if (aw != null && aw[0].Trim().Length > 0) BreaksToParagraphs(output, aw[0] + aktSeals[0][0] + aw[1]);
            if (V("bez_pu") == "1") NoMeterText(output);
            if (doc[1] == "bs_dopsogl.docx" && (V("ds_lico").Length > 0 || V("ds_osnov").Length > 0)) DopsoglLico(output, V("ds_lico"), V("ds_osnov"));
        } finally {
            foreach (string t in temps) try { File.Delete(t); } catch { }
        }
        return output;
    }

    // схема питания: картинка-заглушка шаблона (единственная .jpeg в документе) заменяется фото пользователя (в JPEG,
    // не шире 1600 точек); размер на листе - ширина как у заглушки, высота - по пропорциям (не выше 20 см)
    public static void PutShema(string docx, string picture) {
        byte[] jpg;
        int w, h;
        using (Image src = Image.FromFile(picture)) {
            double k = Math.Min(1.0, 1600.0 / Math.Max(src.Width, src.Height));
            w = Math.Max(1, (int)(src.Width * k));
            h = Math.Max(1, (int)(src.Height * k));
            using (Bitmap b = new Bitmap(w, h)) {
                using (Graphics g = Graphics.FromImage(b)) {
                    g.InterpolationMode = InterpolationMode.HighQualityBicubic;
                    g.DrawImage(src, 0, 0, w, h);
                }
                using (MemoryStream ms = new MemoryStream()) { b.Save(ms, ImageFormat.Jpeg); jpg = ms.ToArray(); }
            }
        }
        List<ZipEntry> entries = Zip.Read(docx);
        foreach (ZipEntry e in entries) {
            if (e.Name.StartsWith("word/media/") && e.Name.EndsWith(".jpeg")) e.SetData(jpg);
            if (e.Name != "word/document.xml") continue;
            string xml = Encoding.UTF8.GetString(e.GetData());
            Match m = Regex.Match(xml, "<wp:extent cx=\"(\\d+)\" cy=\"(\\d+)\"/>");
            if (!m.Success) continue;
            long cx = long.Parse(m.Groups[1].Value), cy = cx * h / w, maxCy = 7200000;
            if (cy > maxCy) { cx = cx * maxCy / cy; cy = maxCy; }
            string oldCx = m.Groups[1].Value, oldCy = m.Groups[2].Value;
            xml = xml.Replace("<wp:extent cx=\"" + oldCx + "\" cy=\"" + oldCy + "\"/>", "<wp:extent cx=\"" + cx + "\" cy=\"" + cy + "\"/>");
            xml = xml.Replace("<a:ext cx=\"" + oldCx + "\" cy=\"" + oldCy + "\"/>", "<a:ext cx=\"" + cx + "\" cy=\"" + cy + "\"/>");
            e.SetData(Encoding.UTF8.GetBytes(xml));
        }
        Zip.Write(docx, entries);
    }

    List<string[]> Chosen() {
        List<string[]> r = new List<string[]>();
        foreach (string[] d in Docs) if (V(d[0]) == "1") r.Add(d);
        return r;
    }

    public List<string> Preview() {
        List<string> made = new List<string>();
        List<string[]> docs = Chosen();
        if (docs.Count == 0) { MessageBox.Show(this, "Не отмечено ни одного документа (раздел «Документы»).", Text); return made; }
        try {
            foreach (string[] d in docs) {
                string f = DocPreview.NewFile(here, d[2]);
                Fill(d, f);
                made.Add(f);
            }
            foreach (string f in made) DocPreview.Show(this, f);
        } catch (Exception ex) {
            MessageBox.Show(this, "Предпросмотр не получился:\n" + ex.Message, Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
        return made;
    }

    public string PackageName() {
        string n = V("paket");
        foreach (char ch in Path.GetInvalidFileNameChars()) n = n.Replace(ch, '_');
        n = n.Trim().TrimEnd('.');
        return n.Length > 0 ? n : "Пакет документов " + DateTime.Now.ToString("yyyy-MM-dd HH-mm");
    }

    // сформировать пакет: отмеченные документы - в папку «БС\<название>»; openFolder - открыть папку. Возвращает папку или null
    public string Save(bool openFolder, bool ask) {
        List<string> m = Missing();
        if (ask && m.Count > 0) {
            List<string> names = new List<string>();
            foreach (string k in m) names.Add("  • " + Caption(k));
            if (MessageBox.Show(this, "Не заполнено:\n" + string.Join("\n", names.ToArray()) + "\n\nВсё равно сформировать? (Незаполненное можно дописать в Word.)",
                    "Проверка перед сохранением", MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2) != DialogResult.Yes) return null;
        }
        List<string[]> docs = Chosen();
        if (docs.Count == 0) { if (ask) MessageBox.Show(this, "Не отмечено ни одного документа (раздел «Документы»).", Text); return null; }
        string name = PackageName();
        string dir = Path.Combine(Folder(here), name);
        if (ask && savedName != name && Directory.Exists(dir) && Directory.GetFiles(dir, "*.docx").Length > 0
            && MessageBox.Show(this, "Пакет «" + name + "» уже есть. Заменить его документы?", Text, MessageBoxButtons.YesNo, MessageBoxIcon.Question,
                MessageBoxDefaultButton.Button2) != DialogResult.Yes) return null;
        List<string> busy = new List<string>();
        try {
            Directory.CreateDirectory(dir);
            foreach (string[] d in docs) {
                string f = Path.Combine(dir, d[2] + ".docx");
                string tmp = f + ".new";
                Fill(d, tmp);
                try { if (File.Exists(f)) File.Delete(f); File.Move(tmp, f); }
                catch (IOException) { busy.Add(d[2]); try { File.Delete(tmp); } catch { } }
            }
            // 24.11: схема - копией в папку пакета: сохранённый пакет откроется со схемой и на другом компьютере
            string sh = V("shema");
            if (sh.Length > 0 && File.Exists(sh)) {
                string copy = Path.Combine(dir, ShemaName + Path.GetExtension(sh).ToLowerInvariant());
                if (string.Compare(Path.GetFullPath(sh), Path.GetFullPath(copy), StringComparison.OrdinalIgnoreCase) != 0) File.Copy(sh, copy, true);
                bool was = loading;
                loading = true;
                try { SetV("shema", copy); } finally { loading = was; }
            }
            SaveData(name);
        } catch (Exception ex) {
            MessageBox.Show(this, "Пакет не сформирован:\n" + ex.Message, Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            return null;
        }
        Remember();
        savedName = name;
        dirty = false;
        head.Text = "Пакет «" + name + "»";
        headSub.ForeColor = St.Good;
        headSub.Text = "Сформирован: " + docs.Count + " документ(ов) в папке БС\\" + name;
        if (busy.Count > 0)
            MessageBox.Show(this, "Открыты в Word и не заменены:\n" + string.Join("\n", busy.ToArray()) + "\n\nЗакройте их в Word и сформируйте ещё раз.", Text,
                MessageBoxButtons.OK, MessageBoxIcon.Warning);
        RefreshState();
        if (openFolder) try { Process.Start("explorer.exe", "\"" + dir + "\""); } catch { }
        return dir;
    }

    void Remember() {
        memory.Remember("бс абонент", V("abonent"));
        memory.Remember("бс объект", V("obekt"));
        memory.Remember("бс код", V("kod"));
        memory.Remember("бс деятельность", V("deyat"));
        memory.Remember("бс питание", V("pitanie"));
        memory.Remember("бс место", V("mesto"));
        memory.Remember("нп", V("np"));
        memory.Remember("улица", V("ulica"));
        memory.Remember("сельсовет", V("selsovet"));
        for (int i = 0; i < pu.Count; i++) memory.Remember("бс счётчик", pu.Cell(i, 1));
        memory.Values["БСОбласть"] = V("obl");
        memory.Values["БСРайон"] = V("rayon");
        memory.Values["БСМаркировка"] = V("plomba_marka");
        memory.Values["БСИнженер"] = V("inzh");
        memory.Values["БСНачальник"] = V("nach");
        memory.Values["БСРежим"] = V("rezhim");
        for (int i = 0; i < pu.Count; i++) if (pu.Cell(i, 1).Length > 0 && pu.Cell(i, 11).Length > 0) memory.Values["БСРазрядность:" + pu.Cell(i, 1)] = pu.Cell(i, 11);
        memory.Values["БСДолжностьНачальника"] = V("nach_dolzh");
        memory.Values["БСТариф"] = V("tarif");
        // абонент: договор, дата, телефон - выберут абонента ещё раз, подставятся сами
        if (V("abonent").Length > 0) memory.Values["БСАбонент:" + V("abonent")] = V("dog_nom") + "|" + V("dog_data") + "|" + V("tel");
        // тип счётчика: напряжение и ток
        for (int i = 0; i < pu.Count; i++) if (pu.Cell(i, 1).Length > 0) memory.Values["БССчётчик:" + pu.Cell(i, 1)] = pu.Cell(i, 3) + "|" + pu.Cell(i, 4);
        StringBuilder docs = new StringBuilder();
        foreach (string[] d in Docs) docs.Append(V(d[0]) == "1" ? '1' : '0');
        memory.Values["БСДокументы"] = docs.ToString();
        memory.Save();
    }

    // ---------- обязательные поля и состояние ----------

    void LoadRequired() {
        requiredSet = new Dictionary<string, bool>();
        string v = memory.Get("БСОбязательные", null);
        string[] keys = v == null ? DefaultRequired : v.Split(new char[] { ',' }, StringSplitOptions.RemoveEmptyEntries);
        foreach (string k in keys) requiredSet[k.Trim()] = true;
    }

    void SetupRequired() {
        RequiredDialog d = new RequiredDialog(fieldList, requiredSet, DefaultRequired);
        if (d.ShowDialog(this) != DialogResult.OK) return;
        requiredSet = d.Result;
        List<string> keys = new List<string>();
        foreach (string[] f in fieldList) if (requiredSet.ContainsKey(f[0])) keys.Add(f[0]);
        memory.Values["БСОбязательные"] = string.Join(",", keys.ToArray());
        memory.Save();
        RefreshState();
    }

    bool Filled(string key) {
        if (key == "pu") return V("bez_pu") == "1" || pu.Cell(0, 1).Length > 0 && pu.Cell(0, 2).Length > 0;
        if (key == "moshn") return moshn.Cell(0, 1).Length > 0;
        if (key == "linii") return linii.Cell(0, 1).Length > 0 && linii.Cell(0, 2).Length > 0;
        if (key == "shema") return V("shema").Length > 0 && File.Exists(V("shema"));
        return V(key).Length > 0;
    }

    List<string> Missing() {
        List<string> m = new List<string>();
        foreach (string[] f in fieldList) if (requiredSet.ContainsKey(f[0]) && !Filled(f[0]) && Needed(f[0])) m.Add(f[0]);
        if (V("dog_nom").Length > 0 && !DogDataKnown()) m.Add("dog_data");
        return m;
    }

    // дата договора введена: не сегодняшняя (сегодняшняя стоит в поле по умолчанию - договор от сегодня бывает редко)
    bool DogDataKnown() {
        return V("dog_nom").Length > 0 && V("dog_data").Length > 0 && V("dog_data") != DateTime.Today.ToString("dd.MM.yyyy");
    }

    // 05.12: поле нужно, только если формируется документ с ним: схема и линии - для потерь, линия в акте - для акта приемки
    bool Needed(string key) {
        if (key == "shema" || key == "linii") return V("doc_pot") == "1";
        if (key == "liniya") return V("doc_akt") == "1";
        return true;
    }

    string Caption(string key) {
        foreach (string[] f in fieldList) if (f[0] == key) return f[1];
        return key;
    }

    void RefreshState() {
        List<string> m = Missing();
        if (m.Count == 0) { status.Text = savedName != null && !dirty ? "Пакет сформирован" : "Обязательное заполнено"; status.ForeColor = St.Good; }
        else {
            List<string> names = new List<string>();
            foreach (string k in m) names.Add(Caption(k));
            status.Text = "Не заполнено: " + string.Join(", ", names.ToArray());
            status.ForeColor = St.Bad;
        }
    }

    public string StatusText { get { return status.Text; } }

    public bool AskSaveBeforeExit() {
        if (!dirty) return true;
        DialogResult r = MessageBox.Show(this, "Пакет документов не сформирован. Сформировать его?\n\nДа - сформировать и выйти\nНет - выйти без сохранения\nОтмена - вернуться", Text,
            MessageBoxButtons.YesNoCancel, MessageBoxIcon.Question);
        if (r == DialogResult.Cancel) return false;
        if (r == DialogResult.Yes) return Save(false, true) != null;
        return true;
    }
}
// ==== КОНЕЦ БЛОКА ФОРМЫ БС ====
