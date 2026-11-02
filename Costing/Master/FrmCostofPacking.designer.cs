namespace SWOT_MFG
{
    partial class FrmCostofPacking
    {
        /// <summary>
        /// Required designer variable.
        /// </summary>
        private System.ComponentModel.IContainer components = null;

        /// <summary>
        /// Clean up any resources being used.
        /// </summary>
        /// <param name="disposing">true if managed resources should be disposed; otherwise, false.</param>
        protected override void Dispose(bool disposing)
        {
            if (disposing && (components != null))
            {
                components.Dispose();
            }
            base.Dispose(disposing);
        }

        #region Windows Form Designer generated code

        /// <summary>
        /// Required method for Designer support - do not modify
        /// the contents of this method with the code editor.
        /// </summary>
        private void InitializeComponent()
        {
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmCostofPacking));
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle1 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle5 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle6 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle2 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle3 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle4 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle7 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle10 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle11 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle8 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle9 = new System.Windows.Forms.DataGridViewCellStyle();
            this.tabCost = new System.Windows.Forms.TabControl();
            this.Add = new System.Windows.Forms.TabPage();
            this.label9 = new System.Windows.Forms.Label();
            this.Btncancel = new System.Windows.Forms.Button();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.txtCost = new System.Windows.Forms.TextBox();
            this.label6 = new System.Windows.Forms.Label();
            this.TxtRevDate = new System.Windows.Forms.TextBox();
            this.TxtRevno = new System.Windows.Forms.TextBox();
            this.label5 = new System.Windows.Forms.Label();
            this.label4 = new System.Windows.Forms.Label();
            this.txtProductName = new System.Windows.Forms.TextBox();
            this.TxtProductNo = new System.Windows.Forms.TextBox();
            this.label3 = new System.Windows.Forms.Label();
            this.label2 = new System.Windows.Forms.Label();
            this.Grdcost = new SWOT_MFG.DataGridViewEx();
            this.CashEntryDate = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.AccountHead = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Qty = new SWOT_MFG.TNumEditDataGridViewColumn();
            this.UOM = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Rate = new SWOT_MFG.TNumEditDataGridViewColumn();
            this.Amount = new SWOT_MFG.TNumEditDataGridViewColumn();
            this.txtCustName = new System.Windows.Forms.TextBox();
            this.TxtCustCode = new System.Windows.Forms.TextBox();
            this.label1 = new System.Windows.Forms.Label();
            this.lblpartno = new System.Windows.Forms.Label();
            this.Edit = new System.Windows.Forms.TabPage();
            this.label8 = new System.Windows.Forms.Label();
            this.GrdEditCost = new SWOT_MFG.DataGridViewEx();
            this.Sno = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn2 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column1 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column4 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column5 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column2 = new System.Windows.Forms.DataGridViewImageColumn();
            this.Column3 = new System.Windows.Forms.DataGridViewImageColumn();
            this.Btnshowall = new System.Windows.Forms.Button();
            this.Txtsearch = new System.Windows.Forms.TextBox();
            this.Report = new System.Windows.Forms.TabPage();
            this.GrdPack = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.btnrefresh = new System.Windows.Forms.Button();
            this.btnexport = new System.Windows.Forms.Button();
            this.btnprocess = new System.Windows.Forms.Button();
            this.kl = new System.Windows.Forms.Label();
            this.txtrvno = new System.Windows.Forms.TextBox();
            this.label7 = new System.Windows.Forms.Label();
            this.tabCost.SuspendLayout();
            this.Add.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.Grdcost)).BeginInit();
            this.Edit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdEditCost)).BeginInit();
            this.Report.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdPack)).BeginInit();
            this.SuspendLayout();
            // 
            // tabCost
            // 
            this.tabCost.Controls.Add(this.Add);
            this.tabCost.Controls.Add(this.Edit);
            this.tabCost.Controls.Add(this.Report);
            this.tabCost.Location = new System.Drawing.Point(12, 2);
            this.tabCost.Name = "tabCost";
            this.tabCost.SelectedIndex = 0;
            this.tabCost.Size = new System.Drawing.Size(751, 432);
            this.tabCost.TabIndex = 0;
            this.tabCost.SelectedIndexChanged += new System.EventHandler(this.tabCost_SelectedIndexChanged);
            // 
            // Add
            // 
            this.Add.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.Add.Controls.Add(this.label9);
            this.Add.Controls.Add(this.Btncancel);
            this.Add.Controls.Add(this.BtnSubmit);
            this.Add.Controls.Add(this.txtCost);
            this.Add.Controls.Add(this.label6);
            this.Add.Controls.Add(this.TxtRevDate);
            this.Add.Controls.Add(this.TxtRevno);
            this.Add.Controls.Add(this.label5);
            this.Add.Controls.Add(this.label4);
            this.Add.Controls.Add(this.txtProductName);
            this.Add.Controls.Add(this.TxtProductNo);
            this.Add.Controls.Add(this.label3);
            this.Add.Controls.Add(this.label2);
            this.Add.Controls.Add(this.Grdcost);
            this.Add.Controls.Add(this.txtCustName);
            this.Add.Controls.Add(this.TxtCustCode);
            this.Add.Controls.Add(this.label1);
            this.Add.Controls.Add(this.lblpartno);
            this.Add.Location = new System.Drawing.Point(4, 22);
            this.Add.Name = "Add";
            this.Add.Padding = new System.Windows.Forms.Padding(3);
            this.Add.Size = new System.Drawing.Size(743, 406);
            this.Add.TabIndex = 0;
            this.Add.Text = "Add";
            // 
            // label9
            // 
            this.label9.AutoSize = true;
            this.label9.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.label9.ForeColor = System.Drawing.Color.MediumBlue;
            this.label9.Location = new System.Drawing.Point(139, 55);
            this.label9.Name = "label9";
            this.label9.Size = new System.Drawing.Size(11, 13);
            this.label9.TabIndex = 34;
            this.label9.Text = "*";
            // 
            // Btncancel
            // 
            this.Btncancel.BackColor = System.Drawing.Color.White;
            this.Btncancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("Btncancel.BackgroundImage")));
            this.Btncancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.Btncancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Btncancel.ForeColor = System.Drawing.Color.White;
            this.Btncancel.Location = new System.Drawing.Point(374, 349);
            this.Btncancel.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.Btncancel.Name = "Btncancel";
            this.Btncancel.Size = new System.Drawing.Size(100, 34);
            this.Btncancel.TabIndex = 33;
            this.Btncancel.Text = "&Cancel";
            this.Btncancel.UseVisualStyleBackColor = false;
            this.Btncancel.Click += new System.EventHandler(this.Btncancel_Click);
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.White;
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(268, 349);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(100, 34);
            this.BtnSubmit.TabIndex = 32;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // txtCost
            // 
            this.txtCost.BackColor = System.Drawing.Color.White;
            this.txtCost.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtCost.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtCost.Location = new System.Drawing.Point(169, 311);
            this.txtCost.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.txtCost.Name = "txtCost";
            this.txtCost.ReadOnly = true;
            this.txtCost.Size = new System.Drawing.Size(145, 21);
            this.txtCost.TabIndex = 31;
            this.txtCost.Tag = "";
            // 
            // label6
            // 
            this.label6.AutoSize = true;
            this.label6.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label6.Location = new System.Drawing.Point(33, 313);
            this.label6.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label6.Name = "label6";
            this.label6.Size = new System.Drawing.Size(115, 15);
            this.label6.TabIndex = 30;
            this.label6.Text = "Total Cost/ Product :";
            // 
            // TxtRevDate
            // 
            this.TxtRevDate.BackColor = System.Drawing.Color.LightGray;
            this.TxtRevDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtRevDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtRevDate.Location = new System.Drawing.Point(515, 15);
            this.TxtRevDate.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtRevDate.Name = "TxtRevDate";
            this.TxtRevDate.ReadOnly = true;
            this.TxtRevDate.Size = new System.Drawing.Size(145, 21);
            this.TxtRevDate.TabIndex = 28;
            this.TxtRevDate.Tag = "";
            // 
            // TxtRevno
            // 
            this.TxtRevno.BackColor = System.Drawing.Color.LightGray;
            this.TxtRevno.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtRevno.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtRevno.Location = new System.Drawing.Point(184, 15);
            this.TxtRevno.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtRevno.Name = "TxtRevno";
            this.TxtRevno.ReadOnly = true;
            this.TxtRevno.Size = new System.Drawing.Size(145, 21);
            this.TxtRevno.TabIndex = 27;
            this.TxtRevno.Tag = "";
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label5.Location = new System.Drawing.Point(397, 16);
            this.label5.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(89, 15);
            this.label5.TabIndex = 26;
            this.label5.Text = "Revision Date :";
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.Location = new System.Drawing.Point(61, 17);
            this.label4.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(79, 15);
            this.label4.TabIndex = 25;
            this.label4.Text = "Revision No :";
            // 
            // txtProductName
            // 
            this.txtProductName.BackColor = System.Drawing.Color.White;
            this.txtProductName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtProductName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtProductName.Location = new System.Drawing.Point(515, 51);
            this.txtProductName.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.txtProductName.Name = "txtProductName";
            this.txtProductName.ReadOnly = true;
            this.txtProductName.Size = new System.Drawing.Size(145, 21);
            this.txtProductName.TabIndex = 24;
            this.txtProductName.Tag = "";
            // 
            // TxtProductNo
            // 
            this.TxtProductNo.BackColor = System.Drawing.Color.White;
            this.TxtProductNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtProductNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtProductNo.Location = new System.Drawing.Point(184, 51);
            this.TxtProductNo.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtProductNo.Name = "TxtProductNo";
            this.TxtProductNo.ReadOnly = true;
            this.TxtProductNo.Size = new System.Drawing.Size(145, 21);
            this.TxtProductNo.TabIndex = 23;
            this.TxtProductNo.Tag = "S Product No";
            this.TxtProductNo.DoubleClick += new System.EventHandler(this.TxtProductNo_DoubleClick);
            this.TxtProductNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtProductNo_KeyDown);
            this.TxtProductNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtProductNo_KeyPress);
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.Location = new System.Drawing.Point(394, 51);
            this.label3.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(92, 15);
            this.label3.TabIndex = 22;
            this.label3.Text = "Product Name :";
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.Location = new System.Drawing.Point(58, 53);
            this.label2.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(74, 15);
            this.label2.TabIndex = 21;
            this.label2.Text = "Product No :";
            // 
            // Grdcost
            // 
            this.Grdcost.BackgroundColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            dataGridViewCellStyle1.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle1.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle1.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle1.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle1.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle1.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.Grdcost.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle1;
            this.Grdcost.ColumnHeadersHeight = 40;
            this.Grdcost.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.Grdcost.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.CashEntryDate,
            this.AccountHead,
            this.Qty,
            this.UOM,
            this.Rate,
            this.Amount});
            this.Grdcost.GridColor = System.Drawing.Color.Black;
            this.Grdcost.Location = new System.Drawing.Point(7, 78);
            this.Grdcost.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.Grdcost.Name = "Grdcost";
            dataGridViewCellStyle5.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle5.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle5.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle5.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle5.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle5.WrapMode = System.Windows.Forms.DataGridViewTriState.False;
            this.Grdcost.RowHeadersDefaultCellStyle = dataGridViewCellStyle5;
            this.Grdcost.RowHeadersWidth = 70;
            dataGridViewCellStyle6.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Grdcost.RowsDefaultCellStyle = dataGridViewCellStyle6;
            this.Grdcost.Size = new System.Drawing.Size(729, 218);
            this.Grdcost.TabIndex = 29;
            this.Grdcost.Tag = "SSNSNN";
            this.Grdcost.CellDoubleClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.Grdcost_CellDoubleClick);
            this.Grdcost.CellEnter += new System.Windows.Forms.DataGridViewCellEventHandler(this.Grdcost_CellEnter);
            this.Grdcost.CellLeave += new System.Windows.Forms.DataGridViewCellEventHandler(this.Grdcost_CellLeave);
            this.Grdcost.RowsAdded += new System.Windows.Forms.DataGridViewRowsAddedEventHandler(this.Grdcost_RowsAdded);
            this.Grdcost.RowsRemoved += new System.Windows.Forms.DataGridViewRowsRemovedEventHandler(this.Grdcost_RowsRemoved);
            this.Grdcost.KeyDown += new System.Windows.Forms.KeyEventHandler(this.Grdcost_KeyDown);
            this.Grdcost.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.Grdcost_KeyPress);
            // 
            // CashEntryDate
            // 
            this.CashEntryDate.HeaderText = "Part No/Material Code ";
            this.CashEntryDate.Name = "CashEntryDate";
            this.CashEntryDate.ReadOnly = true;
            this.CashEntryDate.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            // 
            // AccountHead
            // 
            this.AccountHead.HeaderText = "Part Name/Material Name";
            this.AccountHead.Name = "AccountHead";
            this.AccountHead.ReadOnly = true;
            this.AccountHead.Width = 150;
            // 
            // Qty
            // 
            this.Qty.AllowNegative = false;
            this.Qty.DecimalLength = 2;
            dataGridViewCellStyle2.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleRight;
            dataGridViewCellStyle2.BackColor = System.Drawing.SystemColors.Window;
            dataGridViewCellStyle2.Format = "F2";
            this.Qty.DefaultCellStyle = dataGridViewCellStyle2;
            this.Qty.HeaderText = "Qty";
            this.Qty.Name = "Qty";
            this.Qty.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            // 
            // UOM
            // 
            this.UOM.HeaderText = "UOM";
            this.UOM.Name = "UOM";
            this.UOM.ReadOnly = true;
            // 
            // Rate
            // 
            this.Rate.AllowNegative = false;
            this.Rate.DecimalLength = 2;
            dataGridViewCellStyle3.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleRight;
            dataGridViewCellStyle3.Format = "F2";
            this.Rate.DefaultCellStyle = dataGridViewCellStyle3;
            this.Rate.HeaderText = "Rate";
            this.Rate.Name = "Rate";
            this.Rate.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            // 
            // Amount
            // 
            this.Amount.AllowNegative = false;
            this.Amount.DecimalLength = 2;
            dataGridViewCellStyle4.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleRight;
            dataGridViewCellStyle4.Format = "F2";
            this.Amount.DefaultCellStyle = dataGridViewCellStyle4;
            this.Amount.HeaderText = "Amount";
            this.Amount.Name = "Amount";
            this.Amount.ReadOnly = true;
            // 
            // txtCustName
            // 
            this.txtCustName.BackColor = System.Drawing.Color.White;
            this.txtCustName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtCustName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtCustName.Location = new System.Drawing.Point(499, 189);
            this.txtCustName.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.txtCustName.Name = "txtCustName";
            this.txtCustName.ReadOnly = true;
            this.txtCustName.Size = new System.Drawing.Size(145, 21);
            this.txtCustName.TabIndex = 20;
            this.txtCustName.Tag = "";
            this.txtCustName.Visible = false;
            // 
            // TxtCustCode
            // 
            this.TxtCustCode.BackColor = System.Drawing.Color.White;
            this.TxtCustCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtCustCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtCustCode.Location = new System.Drawing.Point(145, 189);
            this.TxtCustCode.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtCustCode.Name = "TxtCustCode";
            this.TxtCustCode.ReadOnly = true;
            this.TxtCustCode.Size = new System.Drawing.Size(145, 21);
            this.TxtCustCode.TabIndex = 19;
            this.TxtCustCode.Tag = "";
            this.TxtCustCode.Visible = false;
            this.TxtCustCode.TextChanged += new System.EventHandler(this.TxtCustCode_TextChanged);
            this.TxtCustCode.DoubleClick += new System.EventHandler(this.TxtCustCode_DoubleClick);
            this.TxtCustCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtCustCode_KeyDown);
            this.TxtCustCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtCustCode_KeyPress);
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(367, 189);
            this.label1.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(103, 15);
            this.label1.TabIndex = 18;
            this.label1.Text = "Customer Name :";
            this.label1.Visible = false;
            // 
            // lblpartno
            // 
            this.lblpartno.AutoSize = true;
            this.lblpartno.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblpartno.Location = new System.Drawing.Point(34, 191);
            this.lblpartno.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.lblpartno.Name = "lblpartno";
            this.lblpartno.Size = new System.Drawing.Size(98, 15);
            this.lblpartno.TabIndex = 17;
            this.lblpartno.Text = "Customer Code :";
            this.lblpartno.Visible = false;
            // 
            // Edit
            // 
            this.Edit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.Edit.Controls.Add(this.label8);
            this.Edit.Controls.Add(this.GrdEditCost);
            this.Edit.Controls.Add(this.Btnshowall);
            this.Edit.Controls.Add(this.Txtsearch);
            this.Edit.Location = new System.Drawing.Point(4, 22);
            this.Edit.Name = "Edit";
            this.Edit.Padding = new System.Windows.Forms.Padding(3);
            this.Edit.Size = new System.Drawing.Size(743, 406);
            this.Edit.TabIndex = 1;
            this.Edit.Text = "Edit";
            // 
            // label8
            // 
            this.label8.AutoSize = true;
            this.label8.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label8.Location = new System.Drawing.Point(135, 34);
            this.label8.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label8.Name = "label8";
            this.label8.Size = new System.Drawing.Size(79, 15);
            this.label8.TabIndex = 46;
            this.label8.Text = "Revision No :";
            // 
            // GrdEditCost
            // 
            this.GrdEditCost.BackgroundColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            dataGridViewCellStyle7.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle7.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle7.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle7.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle7.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle7.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle7.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdEditCost.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle7;
            this.GrdEditCost.ColumnHeadersHeight = 40;
            this.GrdEditCost.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdEditCost.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.Sno,
            this.dataGridViewTextBoxColumn2,
            this.Column1,
            this.Column4,
            this.Column5,
            this.Column2,
            this.Column3});
            this.GrdEditCost.GridColor = System.Drawing.Color.Black;
            this.GrdEditCost.Location = new System.Drawing.Point(7, 75);
            this.GrdEditCost.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.GrdEditCost.Name = "GrdEditCost";
            dataGridViewCellStyle10.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle10.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle10.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle10.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle10.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle10.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle10.WrapMode = System.Windows.Forms.DataGridViewTriState.False;
            this.GrdEditCost.RowHeadersDefaultCellStyle = dataGridViewCellStyle10;
            this.GrdEditCost.RowHeadersWidth = 70;
            dataGridViewCellStyle11.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrdEditCost.RowsDefaultCellStyle = dataGridViewCellStyle11;
            this.GrdEditCost.Size = new System.Drawing.Size(729, 311);
            this.GrdEditCost.TabIndex = 45;
            this.GrdEditCost.Tag = "";
            this.GrdEditCost.CellContentClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdEditCost_CellContentClick);
            // 
            // Sno
            // 
            dataGridViewCellStyle8.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleLeft;
            this.Sno.DefaultCellStyle = dataGridViewCellStyle8;
            this.Sno.HeaderText = "Revision No";
            this.Sno.Name = "Sno";
            this.Sno.ReadOnly = true;
            this.Sno.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.Sno.Width = 125;
            // 
            // dataGridViewTextBoxColumn2
            // 
            dataGridViewCellStyle9.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleLeft;
            this.dataGridViewTextBoxColumn2.DefaultCellStyle = dataGridViewCellStyle9;
            this.dataGridViewTextBoxColumn2.HeaderText = "Revision Date";
            this.dataGridViewTextBoxColumn2.Name = "dataGridViewTextBoxColumn2";
            this.dataGridViewTextBoxColumn2.ReadOnly = true;
            this.dataGridViewTextBoxColumn2.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            // 
            // Column1
            // 
            this.Column1.HeaderText = "Product No";
            this.Column1.Name = "Column1";
            this.Column1.ReadOnly = true;
            // 
            // Column4
            // 
            this.Column4.HeaderText = "Product Name";
            this.Column4.Name = "Column4";
            this.Column4.ReadOnly = true;
            this.Column4.Width = 125;
            // 
            // Column5
            // 
            this.Column5.HeaderText = "Customer Part No";
            this.Column5.Name = "Column5";
            this.Column5.ReadOnly = true;
            // 
            // Column2
            // 
            this.Column2.HeaderText = "Edit";
            this.Column2.Image = ((System.Drawing.Image)(resources.GetObject("Column2.Image")));
            this.Column2.Name = "Column2";
            // 
            // Column3
            // 
            this.Column3.HeaderText = "Delete";
            this.Column3.Image = ((System.Drawing.Image)(resources.GetObject("Column3.Image")));
            this.Column3.Name = "Column3";
            // 
            // Btnshowall
            // 
            this.Btnshowall.BackColor = System.Drawing.Color.White;
            this.Btnshowall.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("Btnshowall.BackgroundImage")));
            this.Btnshowall.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.Btnshowall.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Btnshowall.ForeColor = System.Drawing.Color.White;
            this.Btnshowall.Location = new System.Drawing.Point(487, 26);
            this.Btnshowall.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.Btnshowall.Name = "Btnshowall";
            this.Btnshowall.Size = new System.Drawing.Size(75, 30);
            this.Btnshowall.TabIndex = 44;
            this.Btnshowall.Text = "Show &All";
            this.Btnshowall.UseVisualStyleBackColor = false;
            this.Btnshowall.Click += new System.EventHandler(this.Btnshowall_Click);
            // 
            // Txtsearch
            // 
            this.Txtsearch.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.Txtsearch.Location = new System.Drawing.Point(234, 34);
            this.Txtsearch.Name = "Txtsearch";
            this.Txtsearch.Size = new System.Drawing.Size(151, 20);
            this.Txtsearch.TabIndex = 42;
            this.Txtsearch.TextChanged += new System.EventHandler(this.Txtsearch_TextChanged);
            this.Txtsearch.DoubleClick += new System.EventHandler(this.Txtsearch_DoubleClick);
            this.Txtsearch.KeyDown += new System.Windows.Forms.KeyEventHandler(this.Txtsearch_KeyDown);
            this.Txtsearch.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.Txtsearch_KeyPress);
            // 
            // Report
            // 
            this.Report.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.Report.Controls.Add(this.GrdPack);
            this.Report.Controls.Add(this.btnrefresh);
            this.Report.Controls.Add(this.btnexport);
            this.Report.Controls.Add(this.btnprocess);
            this.Report.Controls.Add(this.kl);
            this.Report.Controls.Add(this.txtrvno);
            this.Report.Controls.Add(this.label7);
            this.Report.Location = new System.Drawing.Point(4, 22);
            this.Report.Name = "Report";
            this.Report.Padding = new System.Windows.Forms.Padding(3);
            this.Report.Size = new System.Drawing.Size(743, 406);
            this.Report.TabIndex = 2;
            this.Report.Text = "Report";
            // 
            // GrdPack
            // 
            this.GrdPack.BackColor = System.Drawing.Color.White;
            this.GrdPack.ColumnInfo = resources.GetString("GrdPack.ColumnInfo");
            this.GrdPack.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrdPack.ForeColor = System.Drawing.Color.Black;
            this.GrdPack.Location = new System.Drawing.Point(25, 98);
            this.GrdPack.Name = "GrdPack";
            this.GrdPack.Rows.DefaultSize = 20;
            this.GrdPack.Size = new System.Drawing.Size(698, 277);
            this.GrdPack.StyleInfo = resources.GetString("GrdPack.StyleInfo");
            this.GrdPack.TabIndex = 77;
            // 
            // btnrefresh
            // 
            this.btnrefresh.BackColor = System.Drawing.Color.White;
            this.btnrefresh.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("btnrefresh.BackgroundImage")));
            this.btnrefresh.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.btnrefresh.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.btnrefresh.ForeColor = System.Drawing.Color.White;
            this.btnrefresh.Location = new System.Drawing.Point(620, 30);
            this.btnrefresh.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.btnrefresh.Name = "btnrefresh";
            this.btnrefresh.Size = new System.Drawing.Size(93, 34);
            this.btnrefresh.TabIndex = 76;
            this.btnrefresh.Text = "Refresh";
            this.btnrefresh.UseVisualStyleBackColor = false;
            this.btnrefresh.Click += new System.EventHandler(this.btnrefresh_Click);
            // 
            // btnexport
            // 
            this.btnexport.BackColor = System.Drawing.Color.White;
            this.btnexport.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("btnexport.BackgroundImage")));
            this.btnexport.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.btnexport.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.btnexport.ForeColor = System.Drawing.Color.White;
            this.btnexport.Location = new System.Drawing.Point(519, 30);
            this.btnexport.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.btnexport.Name = "btnexport";
            this.btnexport.Size = new System.Drawing.Size(93, 34);
            this.btnexport.TabIndex = 75;
            this.btnexport.Text = "Export";
            this.btnexport.UseVisualStyleBackColor = false;
            this.btnexport.Click += new System.EventHandler(this.btnexport_Click);
            // 
            // btnprocess
            // 
            this.btnprocess.BackColor = System.Drawing.Color.White;
            this.btnprocess.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("btnprocess.BackgroundImage")));
            this.btnprocess.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.btnprocess.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.btnprocess.ForeColor = System.Drawing.Color.White;
            this.btnprocess.Location = new System.Drawing.Point(418, 30);
            this.btnprocess.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.btnprocess.Name = "btnprocess";
            this.btnprocess.Size = new System.Drawing.Size(93, 34);
            this.btnprocess.TabIndex = 74;
            this.btnprocess.Text = "Process";
            this.btnprocess.UseVisualStyleBackColor = false;
            this.btnprocess.Click += new System.EventHandler(this.btnprocess_Click);
            // 
            // kl
            // 
            this.kl.AutoSize = true;
            this.kl.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.kl.ForeColor = System.Drawing.Color.Blue;
            this.kl.Location = new System.Drawing.Point(306, 40);
            this.kl.Name = "kl";
            this.kl.Size = new System.Drawing.Size(105, 15);
            this.kl.TabIndex = 73;
            this.kl.Text = "Press F1 For Help";
            this.kl.Visible = false;
            // 
            // txtrvno
            // 
            this.txtrvno.BackColor = System.Drawing.Color.White;
            this.txtrvno.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtrvno.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtrvno.Location = new System.Drawing.Point(81, 38);
            this.txtrvno.Name = "txtrvno";
            this.txtrvno.Size = new System.Drawing.Size(207, 21);
            this.txtrvno.TabIndex = 72;
            this.txtrvno.Tag = "";
            this.txtrvno.DoubleClick += new System.EventHandler(this.txtrvno_DoubleClick);
            this.txtrvno.Enter += new System.EventHandler(this.txtrvno_Enter);
            this.txtrvno.KeyDown += new System.Windows.Forms.KeyEventHandler(this.txtrvno_KeyDown);
            this.txtrvno.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.txtrvno_KeyPress);
            this.txtrvno.Leave += new System.EventHandler(this.txtrvno_Leave);
            // 
            // label7
            // 
            this.label7.AutoSize = true;
            this.label7.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label7.Location = new System.Drawing.Point(22, 40);
            this.label7.Name = "label7";
            this.label7.Size = new System.Drawing.Size(53, 15);
            this.label7.TabIndex = 71;
            this.label7.Text = "Rev No :";
            // 
            // FrmCostofPacking
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.ClientSize = new System.Drawing.Size(760, 431);
            this.Controls.Add(this.tabCost);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmCostofPacking";
            this.Text = "Packing Cost";
            this.Load += new System.EventHandler(this.FrmCostofPacking_Load);
            this.tabCost.ResumeLayout(false);
            this.Add.ResumeLayout(false);
            this.Add.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.Grdcost)).EndInit();
            this.Edit.ResumeLayout(false);
            this.Edit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdEditCost)).EndInit();
            this.Report.ResumeLayout(false);
            this.Report.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdPack)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.TabControl tabCost;
        private System.Windows.Forms.TabPage Add;
        private System.Windows.Forms.TabPage Edit;
        private System.Windows.Forms.Label lblpartno;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.TextBox TxtRevDate;
        private System.Windows.Forms.Label label5;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.TextBox txtProductName;
        private System.Windows.Forms.TextBox TxtProductNo;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.TextBox txtCustName;
        private System.Windows.Forms.TextBox TxtCustCode;
        private System.Windows.Forms.TextBox txtCost;
        private System.Windows.Forms.Label label6;
        private SWOT_MFG.DataGridViewEx Grdcost;
        private System.Windows.Forms.Button Btncancel;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.TextBox Txtsearch;
        private System.Windows.Forms.Button Btnshowall;
        private SWOT_MFG.DataGridViewEx GrdEditCost;
        private System.Windows.Forms.TextBox TxtRevno;
        private System.Windows.Forms.TabPage Report;
        private System.Windows.Forms.Button btnrefresh;
        private System.Windows.Forms.Button btnexport;
        private System.Windows.Forms.Button btnprocess;
        private System.Windows.Forms.Label kl;
        private System.Windows.Forms.TextBox txtrvno;
        private C1.Win.C1FlexGrid.C1FlexGrid GrdPack;
        private System.Windows.Forms.Label label8;
        private System.Windows.Forms.Label label7;
        private System.Windows.Forms.Label label9;
        private System.Windows.Forms.DataGridViewTextBoxColumn CashEntryDate;
        private System.Windows.Forms.DataGridViewTextBoxColumn AccountHead;
        private TNumEditDataGridViewColumn Qty;
        private System.Windows.Forms.DataGridViewTextBoxColumn UOM;
        private TNumEditDataGridViewColumn Rate;
        private TNumEditDataGridViewColumn Amount;
        private System.Windows.Forms.DataGridViewTextBoxColumn Sno;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn2;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column1;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column4;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column5;
        private System.Windows.Forms.DataGridViewImageColumn Column2;
        private System.Windows.Forms.DataGridViewImageColumn Column3;
    }
}