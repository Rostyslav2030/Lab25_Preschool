// ЛАБОРАТОРНА РОБОТА №25
// Підключення до баз даних
// Предметна область: Дошкільний заклад
// Варіант 14. Нєвєров 203-ТН
// БД: DataSet + XML (без зовнішніх NuGet-пакетів)

using System;
using System.Data;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Windows.Forms;

namespace Lab25_Preschool
{
    public class Form1 : Form
    {
        // ---- БД ----
        private readonly DataSet ds = new DataSet("Preschool");
        private DataTable TGroups => ds.Tables["groups"];
        private DataTable TChildren => ds.Tables["children"];
        private string DbFile => Path.Combine(
            Path.GetDirectoryName(Application.ExecutablePath), "preschool.xml");

        // ---- UI ----
        private TabControl tabs;
        private TabPage tabChildren, tabGroups, tabReports, tabSearch;

        // Вкладка Діти
        private DataGridView dgvChildren;
        private TextBox txtCName, txtCBirth, txtCParent, txtCPhone;
        private ComboBox cmbGroup;
        private CheckBox chkFee;
        private Button btnCA, btnCU, btnCD, btnCClear;
        private Label lblCS;

        // Вкладка Групи
        private DataGridView dgvGroups;
        private TextBox txtGName, txtGTeacher, txtGCap;
        private Button btnGA, btnGU, btnGD, btnGClear;
        private Label lblGS;

        // Вкладка Звіти
        private DataGridView dgvReport;
        private Label lblRepTitle;

        // Вкладка Пошук
        private TextBox txtSearch;
        private DataGridView dgvSearch;

        // ============================================================
        public Form1()
        {
            Text = "Дошкільний заклад";
            Width = 880;
            Height = 620;
            MinimumSize = new Size(820, 580);
            StartPosition = FormStartPosition.CenterScreen;

            InitDataSet();
            BuildUI();
            RefreshAll();
        }

        // ============================================================
        //  Ініціалізація DataSet
        // ============================================================
        private void InitDataSet()
        {
            // --- Таблиця groups ---
            var tg = new DataTable("groups");
            tg.Columns.Add("gid", typeof(int));
            tg.Columns.Add("name", typeof(string));
            tg.Columns.Add("teacher", typeof(string));
            tg.Columns.Add("capacity", typeof(int));
            tg.PrimaryKey = new[] { tg.Columns["gid"] };
            tg.Columns["gid"].AutoIncrement = true;
            tg.Columns["gid"].AutoIncrementSeed = 1;
            tg.Columns["gid"].AutoIncrementStep = 1;
            ds.Tables.Add(tg);

            // --- Таблиця children ---
            var tc = new DataTable("children");
            tc.Columns.Add("cid", typeof(int));
            tc.Columns.Add("full_name", typeof(string));
            tc.Columns.Add("birth_date", typeof(string));
            tc.Columns.Add("group_id", typeof(int));
            tc.Columns.Add("parent", typeof(string));
            tc.Columns.Add("phone", typeof(string));
            tc.Columns.Add("fee_paid", typeof(bool));
            tc.PrimaryKey = new[] { tc.Columns["cid"] };
            tc.Columns["cid"].AutoIncrement = true;
            tc.Columns["cid"].AutoIncrementSeed = 1;
            tc.Columns["cid"].AutoIncrementStep = 1;
            ds.Tables.Add(tc);

            // --- Зв'язок ---
            ds.Relations.Add("group_children",
                tg.Columns["gid"], tc.Columns["group_id"], false);

            // --- Завантажити або створити XML ---
            if (File.Exists(DbFile))
            {
                ds.ReadXml(DbFile);
            }
            else
            {
                // Тестові дані
                AddGroup("Сонечко", "Коваль О.І.", 20);
                AddGroup("Промінець", "Сердюк Н.В.", 18);
                AddGroup("Веселка", "Бондар Т.А.", 22);

                AddChild("Петренко Дарина", "2021-03-15", 1, "Петренко О.М.", "050-111-2233", true);
                AddChild("Савченко Андрій", "2020-07-22", 1, "Савченко І.В.", "067-222-3344", false);
                AddChild("Козак Марина", "2022-01-10", 2, "Козак Н.С.", "073-333-4455", true);
                AddChild("Грищенко Вадим", "2021-11-05", 3, "Грищенко В.П.", "063-444-5566", false);
                AddChild("Бойко Софія", "2022-06-30", 2, "Бойко Л.М.", "050-555-6677", true);
                SaveDb();
            }
        }

        private void SaveDb() => ds.WriteXml(DbFile, XmlWriteMode.WriteSchema);

        // ============================================================
        //  Допоміжні методи додавання
        // ============================================================
        private void AddGroup(string name, string teacher, int cap)
        {
            var r = TGroups.NewRow();
            r["name"] = name; r["teacher"] = teacher; r["capacity"] = cap;
            TGroups.Rows.Add(r);
        }

        private void AddChild(string name, string birth, int gid,
                              string parent, string phone, bool fee)
        {
            var r = TChildren.NewRow();
            r["full_name"] = name; r["birth_date"] = birth;
            r["group_id"] = gid; r["parent"] = parent;
            r["phone"] = phone; r["fee_paid"] = fee;
            TChildren.Rows.Add(r);
        }

        // ============================================================
        //  Оновлення DGV
        // ============================================================
        private void RefreshAll() { RefreshChildren(); RefreshGroups(); FillGroupCombo(); }

        private DataTable ChildrenView()
        {
            var view = new DataTable();
            view.Columns.Add("cid", typeof(int));
            view.Columns.Add("Ім'я дитини", typeof(string));
            view.Columns.Add("Дата народж.", typeof(string));
            view.Columns.Add("Група", typeof(string));
            view.Columns.Add("Батьки/опікуни", typeof(string));
            view.Columns.Add("Телефон", typeof(string));
            view.Columns.Add("Оплата", typeof(string));
            foreach (DataRow c in TChildren.Rows)
            {
                var gr = TGroups.Rows.Find(c["group_id"]);
                view.Rows.Add(
                    c["cid"], c["full_name"], c["birth_date"],
                    gr?["name"] ?? "",
                    c["parent"], c["phone"],
                    (bool)c["fee_paid"] ? "Оплачено" : "Борг");
            }
            return view;
        }

        private void RefreshChildren()
        {
            dgvChildren.DataSource = ChildrenView();
            dgvChildren.Columns["cid"].Visible = false;
        }

        private void RefreshGroups()
        {
            var view = new DataTable();
            view.Columns.Add("gid", typeof(int));
            view.Columns.Add("Назва", typeof(string));
            view.Columns.Add("Вихователь", typeof(string));
            view.Columns.Add("Місць (план)", typeof(int));
            view.Columns.Add("Дітей (факт)", typeof(int));
            view.Columns.Add("Вільних місць", typeof(int));
            foreach (DataRow g in TGroups.Rows)
            {
                int fact = TChildren.AsEnumerable()
                    .Count(c => !c.IsNull("group_id") && (int)c["group_id"] == (int)g["gid"]);
                int cap = (int)g["capacity"];
                view.Rows.Add(g["gid"], g["name"], g["teacher"], cap, fact, cap - fact);
            }
            dgvGroups.DataSource = view;
            dgvGroups.Columns["gid"].Visible = false;
        }

        private void FillGroupCombo()
        {
            var prev = cmbGroup.SelectedValue;
            var dt = new DataTable();
            dt.Columns.Add("gid", typeof(int));
            dt.Columns.Add("name", typeof(string));
            foreach (DataRow g in TGroups.Rows)
                dt.Rows.Add(g["gid"], g["name"]);

            cmbGroup.DataSource = dt;
            cmbGroup.DisplayMember = "name";
            cmbGroup.ValueMember = "gid";
            if (prev != null)
                try { cmbGroup.SelectedValue = prev; } catch { }
        }

        // ============================================================
        //  CRUD — Діти
        // ============================================================
        private void BtnCA_Click(object s, EventArgs e)
        {
            if (!ValidC()) return;
            AddChild(txtCName.Text.Trim(), txtCBirth.Text.Trim(),
                     (int)cmbGroup.SelectedValue,
                     txtCParent.Text.Trim(), txtCPhone.Text.Trim(), chkFee.Checked);
            SaveDb(); RefreshChildren();
            Status(lblCS, "Дитину додано", Color.Green); ClearC();
        }

        private void BtnCU_Click(object s, EventArgs e)
        {
            if (dgvChildren.CurrentRow == null) { Status(lblCS, "Виберіть запис", Color.Orange); return; }
            if (!ValidC()) return;
            int cid = (int)dgvChildren.CurrentRow.Cells["cid"].Value;
            var row = TChildren.Rows.Find(cid);
            if (row == null) return;
            row["full_name"] = txtCName.Text.Trim();
            row["birth_date"] = txtCBirth.Text.Trim();
            row["group_id"] = (int)cmbGroup.SelectedValue;
            row["parent"] = txtCParent.Text.Trim();
            row["phone"] = txtCPhone.Text.Trim();
            row["fee_paid"] = chkFee.Checked;
            SaveDb(); RefreshChildren();
            Status(lblCS, "Запис оновлено", Color.Green);
        }

        private void BtnCD_Click(object s, EventArgs e)
        {
            if (dgvChildren.CurrentRow == null) return;
            if (MessageBox.Show("Видалити?", "", MessageBoxButtons.OKCancel,
                MessageBoxIcon.Warning) != DialogResult.OK) return;
            int cid = (int)dgvChildren.CurrentRow.Cells["cid"].Value;
            TChildren.Rows.Find(cid)?.Delete();
            SaveDb(); RefreshChildren();
            Status(lblCS, "Видалено", Color.Red); ClearC();
        }

        private void DgvC_SelectionChanged(object s, EventArgs e)
        {
            if (dgvChildren.CurrentRow == null) return;
            var r = dgvChildren.CurrentRow;
            txtCName.Text = r.Cells[1].Value?.ToString() ?? "";
            txtCBirth.Text = r.Cells[2].Value?.ToString() ?? "";
            txtCParent.Text = r.Cells[4].Value?.ToString() ?? "";
            txtCPhone.Text = r.Cells[5].Value?.ToString() ?? "";
            chkFee.Checked = r.Cells[6].Value?.ToString() == "Оплачено";
            // знаходимо групу по назві
            string grpName = r.Cells[3].Value?.ToString() ?? "";
            var dt = (DataTable)cmbGroup.DataSource;
            if (dt == null) return;
            foreach (DataRow row in dt.Rows)
                if (row["name"].ToString() == grpName)
                { cmbGroup.SelectedValue = row["gid"]; break; }
        }

        private bool ValidC()
        {
            if (string.IsNullOrWhiteSpace(txtCName.Text)) { Status(lblCS, "Вкажіть ім'я", Color.Red); return false; }
            if (string.IsNullOrWhiteSpace(txtCBirth.Text)) { Status(lblCS, "Вкажіть дату", Color.Red); return false; }
            if (cmbGroup.SelectedValue == null) { Status(lblCS, "Оберіть групу", Color.Red); return false; }
            return true;
        }

        private void ClearC()
        {
            txtCName.Clear(); txtCBirth.Clear(); txtCParent.Clear(); txtCPhone.Clear();
            chkFee.Checked = false;
        }

        // ============================================================
        //  CRUD — Групи
        // ============================================================
        private void BtnGA_Click(object s, EventArgs e)
        {
            if (!ValidG()) return;
            AddGroup(txtGName.Text.Trim(), txtGTeacher.Text.Trim(),
                     int.TryParse(txtGCap.Text, out int c) ? c : 20);
            SaveDb(); RefreshGroups(); FillGroupCombo();
            Status(lblGS, "Групу додано", Color.Green); ClearG();
        }

        private void BtnGU_Click(object s, EventArgs e)
        {
            if (dgvGroups.CurrentRow == null) { Status(lblGS, "Виберіть групу", Color.Orange); return; }
            if (!ValidG()) return;
            int gid = (int)dgvGroups.CurrentRow.Cells["gid"].Value;
            var row = TGroups.Rows.Find(gid);
            if (row == null) return;
            row["name"] = txtGName.Text.Trim();
            row["teacher"] = txtGTeacher.Text.Trim();
            row["capacity"] = int.TryParse(txtGCap.Text, out int c2) ? c2 : 20;
            SaveDb(); RefreshGroups(); FillGroupCombo();
            Status(lblGS, "Оновлено", Color.Green);
        }

        private void BtnGD_Click(object s, EventArgs e)
        {
            if (dgvGroups.CurrentRow == null) return;
            int gid = (int)dgvGroups.CurrentRow.Cells["gid"].Value;
            bool hasKids = TChildren.AsEnumerable()
                .Any(c => !c.IsNull("group_id") && (int)c["group_id"] == gid);
            if (hasKids)
            {
                MessageBox.Show("У цій групі є діти. Спочатку перенесіть або видаліть їх.",
                "Помилка", MessageBoxButtons.OK, MessageBoxIcon.Warning); return;
            }
            if (MessageBox.Show("Видалити групу?", "", MessageBoxButtons.OKCancel,
                MessageBoxIcon.Warning) != DialogResult.OK) return;
            TGroups.Rows.Find(gid)?.Delete();
            SaveDb(); RefreshGroups(); FillGroupCombo();
            Status(lblGS, "Видалено", Color.Red); ClearG();
        }

        private void DgvG_SelectionChanged(object s, EventArgs e)
        {
            if (dgvGroups.CurrentRow == null) return;
            var r = dgvGroups.CurrentRow;
            txtGName.Text = r.Cells[1].Value?.ToString() ?? "";
            txtGTeacher.Text = r.Cells[2].Value?.ToString() ?? "";
            txtGCap.Text = r.Cells[3].Value?.ToString() ?? "";
        }

        private bool ValidG()
        {
            if (string.IsNullOrWhiteSpace(txtGName.Text)) { Status(lblGS, "Вкажіть назву", Color.Red); return false; }
            if (string.IsNullOrWhiteSpace(txtGTeacher.Text)) { Status(lblGS, "Вкажіть вихователя", Color.Red); return false; }
            return true;
        }

        private void ClearG()
        {
            txtGName.Clear(); txtGTeacher.Clear(); txtGCap.Clear();
        }

        // ============================================================
        //  Звіти
        // ============================================================
        private void BtnRep1_Click(object s, EventArgs e)  // Діти по групах
        {
            lblRepTitle.Text = "Звіт 1: Кількість дітей у кожній групі";
            dgvReport.DataSource = BuildReport1();
        }

        private void BtnRep2_Click(object s, EventArgs e)  // Боржники
        {
            lblRepTitle.Text = "Звіт 2: Діти з неоплаченою абонентною платою";
            dgvReport.DataSource = BuildReport2();
        }

        private DataTable BuildReport1()
        {
            var dt = new DataTable();
            dt.Columns.Add("Група", typeof(string));
            dt.Columns.Add("Вихователь", typeof(string));
            dt.Columns.Add("Місць (план)", typeof(int));
            dt.Columns.Add("Дітей (факт)", typeof(int));
            dt.Columns.Add("Вільних місць", typeof(int));
            foreach (DataRow g in TGroups.Rows)
            {
                int fact = TChildren.AsEnumerable()
                    .Count(c => !c.IsNull("group_id") && (int)c["group_id"] == (int)g["gid"]);
                int cap = (int)g["capacity"];
                dt.Rows.Add(g["name"], g["teacher"], cap, fact, cap - fact);
            }
            return dt;
        }

        private DataTable BuildReport2()
        {
            var dt = new DataTable();
            dt.Columns.Add("Ім'я дитини", typeof(string));
            dt.Columns.Add("Дата народж.", typeof(string));
            dt.Columns.Add("Група", typeof(string));
            dt.Columns.Add("Батьки/опікуни", typeof(string));
            dt.Columns.Add("Телефон", typeof(string));
            foreach (DataRow c in TChildren.Rows)
            {
                if ((bool)c["fee_paid"]) continue;
                var gr = TGroups.Rows.Find(c["group_id"]);
                dt.Rows.Add(c["full_name"], c["birth_date"],
                            gr?["name"] ?? "", c["parent"], c["phone"]);
            }
            return dt;
        }

        // ============================================================
        //  Пошук
        // ============================================================
        private void BtnSearch_Click(object s, EventArgs e)
        {
            string q = (txtSearch.Text ?? "").Trim().ToLower();
            var view = ChildrenView();
            var result = new DataTable();
            foreach (DataColumn col in view.Columns)
                result.Columns.Add(col.ColumnName, col.DataType);
            result.Columns.Remove("cid");

            foreach (DataRow r in view.Rows)
            {
                bool match =
                    r["Ім'я дитини"].ToString().ToLower().Contains(q) ||
                    r["Група"].ToString().ToLower().Contains(q) ||
                    r["Батьки/опікуни"].ToString().ToLower().Contains(q);
                if (match)
                {
                    var nr = result.NewRow();
                    foreach (DataColumn col in result.Columns)
                        nr[col.ColumnName] = r[col.ColumnName];
                    result.Rows.Add(nr);
                }
            }
            dgvSearch.DataSource = result;
        }

        // ============================================================
        //  Helpers
        // ============================================================
        private static void Status(Label l, string msg, Color c)
        { l.Text = msg; l.ForeColor = c; }

        // ============================================================
        //  Build UI
        // ============================================================
        private void BuildUI()
        {
            tabs = new TabControl { Dock = DockStyle.Fill, Font = new Font("Segoe UI", 9.5f) };
            Controls.Add(tabs);
            tabChildren = new TabPage("Діти");
            tabGroups = new TabPage("Групи");
            tabReports = new TabPage("Звіти");
            tabSearch = new TabPage("Пошук");
            tabs.TabPages.AddRange(new[] { tabChildren, tabGroups, tabReports, tabSearch });
            BuildChildTab(); BuildGroupTab(); BuildRepTab(); BuildSearchTab();
        }

        private void BuildChildTab()
        {
            var p = tabChildren;
            dgvChildren = Dgv(); dgvChildren.SetBounds(6, 6, 852, 296);
            dgvChildren.SelectionChanged += DgvC_SelectionChanged;
            p.Controls.Add(dgvChildren);

            int y = 308, x = 6;
            p.Controls.Add(Lbl("Ім'я:", x, y)); txtCName = Txt(x + 80, y, 220); p.Controls.Add(txtCName);
            p.Controls.Add(Lbl("Дата:", x + 310, y)); txtCBirth = Txt(x + 390, y, 110); p.Controls.Add(txtCBirth);

            y += 30;
            p.Controls.Add(Lbl("Батьки:", x, y)); txtCParent = Txt(x + 80, y, 220); p.Controls.Add(txtCParent);
            p.Controls.Add(Lbl("Тел.:", x + 310, y)); txtCPhone = Txt(x + 390, y, 130); p.Controls.Add(txtCPhone);

            y += 30;
            p.Controls.Add(Lbl("Група:", x, y));
            cmbGroup = new ComboBox { Left = x + 80, Top = y, Width = 200, DropDownStyle = ComboBoxStyle.DropDownList };
            chkFee = new CheckBox { Text = "Оплату внесено", Left = x + 300, Top = y, Width = 160, Font = new Font("Segoe UI", 9f) };
            p.Controls.Add(cmbGroup); p.Controls.Add(chkFee);

            y += 36;
            btnCA = Btn("Додати", x, y, Color.Green); btnCA.Click += BtnCA_Click;
            btnCU = Btn("Оновити", x + 90, y, Color.SteelBlue); btnCU.Click += BtnCU_Click;
            btnCD = Btn("Видалити", x + 180, y, Color.Firebrick); btnCD.Click += BtnCD_Click;
            btnCClear = Btn("Очистити", x + 270, y, Color.Gray); btnCClear.Click += (ss, ee) => ClearC();
            lblCS = new Label { Left = x + 370, Top = y + 5, Width = 300 };
            p.Controls.AddRange(new Control[] { btnCA, btnCU, btnCD, btnCClear, lblCS });
        }

        private void BuildGroupTab()
        {
            var p = tabGroups;
            dgvGroups = Dgv(); dgvGroups.SetBounds(6, 6, 852, 310);
            dgvGroups.SelectionChanged += DgvG_SelectionChanged;
            p.Controls.Add(dgvGroups);

            int y = 322, x = 6;
            p.Controls.Add(Lbl("Назва:", x, y)); txtGName = Txt(x + 110, y, 180); p.Controls.Add(txtGName);
            p.Controls.Add(Lbl("Вихователь:", x + 300, y)); txtGTeacher = Txt(x + 420, y, 200); p.Controls.Add(txtGTeacher);

            y += 30;
            p.Controls.Add(Lbl("Місць:", x, y)); txtGCap = Txt(x + 110, y, 60); p.Controls.Add(txtGCap);

            y += 36;
            btnGA = Btn("Додати", x, y, Color.Green); btnGA.Click += BtnGA_Click;
            btnGU = Btn("Оновити", x + 90, y, Color.SteelBlue); btnGU.Click += BtnGU_Click;
            btnGD = Btn("Видалити", x + 180, y, Color.Firebrick); btnGD.Click += BtnGD_Click;
            btnGClear = Btn("Очистити", x + 270, y, Color.Gray); btnGClear.Click += (ss, ee) => ClearG();
            lblGS = new Label { Left = x + 370, Top = y + 5, Width = 300 };
            p.Controls.AddRange(new Control[] { btnGA, btnGU, btnGD, btnGClear, lblGS });
        }

        private void BuildRepTab()
        {
            var p = tabReports;
            var b1 = Btn("Звіт 1: діти по групах", 6, 6, Color.SteelBlue, 230); b1.Click += BtnRep1_Click;
            var b2 = Btn("Звіт 2: боржники по оплаті", 244, 6, Color.DarkOrange, 240); b2.Click += BtnRep2_Click;
            lblRepTitle = new Label
            {
                Left = 6,
                Top = 40,
                Width = 860,
                Text = "Оберіть звіт",
                Font = new Font("Segoe UI", 10f, FontStyle.Bold),
                ForeColor = Color.Navy
            };
            dgvReport = Dgv(); dgvReport.SetBounds(6, 64, 852, 416);
            p.Controls.AddRange(new Control[] { b1, b2, lblRepTitle, dgvReport });
        }

        private void BuildSearchTab()
        {
            var p = tabSearch;
            p.Controls.Add(Lbl("Пошук (ім'я, група, батьки):", 6, 12));
            txtSearch = Txt(220, 10, 370);
            txtSearch.KeyDown += (ss, ee) => { if (ee.KeyCode == Keys.Enter) BtnSearch_Click(null, null); };
            var bS = Btn("Знайти", 598, 8, Color.DarkGreen, 100); bS.Click += BtnSearch_Click;
            dgvSearch = Dgv(); dgvSearch.SetBounds(6, 44, 852, 436);
            p.Controls.AddRange(new Control[] { txtSearch, bS, dgvSearch });
        }

        // ---- factory методи ----
        private static DataGridView Dgv() => new DataGridView
        {
            ReadOnly = true,
            AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
            SelectionMode = DataGridViewSelectionMode.FullRowSelect,
            MultiSelect = false,
            AllowUserToAddRows = false,
            AllowUserToDeleteRows = false,
            BackgroundColor = Color.White,
            BorderStyle = BorderStyle.None,
            RowHeadersVisible = false,
            Font = new Font("Segoe UI", 9f)
        };

        private static Label Lbl(string t, int x, int y) =>
            new Label { Text = t, Left = x, Top = y + 3, AutoSize = true, Font = new Font("Segoe UI", 9f) };

        private static TextBox Txt(int x, int y, int w) =>
            new TextBox { Left = x, Top = y, Width = w, Font = new Font("Segoe UI", 9f) };

        private static Button Btn(string t, int x, int y, Color c, int w = 82) =>
            new Button
            {
                Text = t,
                Left = x,
                Top = y,
                Width = w,
                Height = 26,
                BackColor = c,
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 8.5f, FontStyle.Bold)
            };

        // ============================================================
        [STAThread]
        static void Main()
        {
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            Application.Run(new Form1());
        }
    }
}
