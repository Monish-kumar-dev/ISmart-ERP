namespace SWOT_MFG
{
    partial class FrmCurrency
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmCurrency));
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle1 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle2 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle3 = new System.Windows.Forms.DataGridViewCellStyle();
            this.txtCurrencyValue = new System.Windows.Forms.TextBox();
            this.label2 = new System.Windows.Forms.Label();
            this.LblMandatory = new System.Windows.Forms.Label();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.label1 = new System.Windows.Forms.Label();
            this.LblS11 = new System.Windows.Forms.Label();
            this.lblCurrencyValue = new System.Windows.Forms.Label();
            this.txtCurrencyName = new System.Windows.Forms.TextBox();
            this.lblCurrencyName = new System.Windows.Forms.Label();
            this.lblCurrencyCode = new System.Windows.Forms.Label();
            this.txtCurrencyCode = new System.Windows.Forms.TextBox();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.GrdCurrency = new System.Windows.Forms.DataGridView();
            this.Column1 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column2 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column5 = new SWOT_MFG.TNumEditDataGridViewColumn();
            this.Column3 = new System.Windows.Forms.DataGridViewImageColumn();
            this.Column4 = new System.Windows.Forms.DataGridViewImageColumn();
            this.LblHelp = new System.Windows.Forms.Label();
            this.label3 = new System.Windows.Forms.Label();
            this.txteditCurrencyCode = new System.Windows.Forms.TextBox();
            this.dataGridViewTextBoxColumn1 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn2 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.tNumEditDataGridViewColumn1 = new SWOT_MFG.TNumEditDataGridViewColumn();
            this.GrpAdd = new System.Windows.Forms.GroupBox();
            this.DTP1 = new System.Windows.Forms.DateTimePicker();
            this.TxtEffectiveDate = new System.Windows.Forms.TextBox();
            this.label4 = new System.Windows.Forms.Label();
            this.GrpEdit = new System.Windows.Forms.GroupBox();
            ((System.ComponentModel.ISupportInitialize)(this.GrdCurrency)).BeginInit();
            this.GrpAdd.SuspendLayout();
            this.GrpEdit.SuspendLayout();
            this.SuspendLayout();
            // 
            // txtCurrencyValue
            // 
            this.txtCurrencyValue.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            resources.ApplyResources(this.txtCurrencyValue, "txtCurrencyValue");
            this.txtCurrencyValue.Name = "txtCurrencyValue";
            this.txtCurrencyValue.Tag = "N Currency Value";
            this.txtCurrencyValue.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.txtCurrencyValue_KeyPress);
            // 
            // label2
            // 
            resources.ApplyResources(this.label2, "label2");
            this.label2.ForeColor = System.Drawing.Color.Blue;
            this.label2.Name = "label2";
            // 
            // LblMandatory
            // 
            resources.ApplyResources(this.LblMandatory, "LblMandatory");
            this.LblMandatory.ForeColor = System.Drawing.Color.Blue;
            this.LblMandatory.Name = "LblMandatory";
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            resources.ApplyResources(this.BtnCancel, "BtnCancel");
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.White;
            resources.ApplyResources(this.BtnSubmit, "BtnSubmit");
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // label1
            // 
            resources.ApplyResources(this.label1, "label1");
            this.label1.ForeColor = System.Drawing.Color.Blue;
            this.label1.Name = "label1";
            // 
            // LblS11
            // 
            resources.ApplyResources(this.LblS11, "LblS11");
            this.LblS11.ForeColor = System.Drawing.Color.Blue;
            this.LblS11.Name = "LblS11";
            // 
            // lblCurrencyValue
            // 
            resources.ApplyResources(this.lblCurrencyValue, "lblCurrencyValue");
            this.lblCurrencyValue.Name = "lblCurrencyValue";
            // 
            // txtCurrencyName
            // 
            this.txtCurrencyName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            resources.ApplyResources(this.txtCurrencyName, "txtCurrencyName");
            this.txtCurrencyName.Name = "txtCurrencyName";
            this.txtCurrencyName.Tag = "S Currency Name";
            this.txtCurrencyName.Validated += new System.EventHandler(this.txtCurrencyName_Validated);
            // 
            // lblCurrencyName
            // 
            resources.ApplyResources(this.lblCurrencyName, "lblCurrencyName");
            this.lblCurrencyName.Name = "lblCurrencyName";
            // 
            // lblCurrencyCode
            // 
            resources.ApplyResources(this.lblCurrencyCode, "lblCurrencyCode");
            this.lblCurrencyCode.Name = "lblCurrencyCode";
            // 
            // txtCurrencyCode
            // 
            this.txtCurrencyCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            resources.ApplyResources(this.txtCurrencyCode, "txtCurrencyCode");
            this.txtCurrencyCode.Name = "txtCurrencyCode";
            this.txtCurrencyCode.Tag = "S Currency Code";
            this.txtCurrencyCode.Validated += new System.EventHandler(this.txtCurrencyCode_Validated);
            // 
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.Color.White;
            resources.ApplyResources(this.BtnShowAll, "BtnShowAll");
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click);
            // 
            // GrdCurrency
            // 
            this.GrdCurrency.BackgroundColor = System.Drawing.Color.White;
            dataGridViewCellStyle1.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle1.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            dataGridViewCellStyle1.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle1.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle1.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle1.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdCurrency.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle1;
            resources.ApplyResources(this.GrdCurrency, "GrdCurrency");
            this.GrdCurrency.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdCurrency.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.Column1,
            this.Column2,
            this.Column5,
            this.Column3,
            this.Column4});
            this.GrdCurrency.GridColor = System.Drawing.Color.Black;
            this.GrdCurrency.Name = "GrdCurrency";
            this.GrdCurrency.RowHeadersWidthSizeMode = System.Windows.Forms.DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            this.GrdCurrency.SelectionMode = System.Windows.Forms.DataGridViewSelectionMode.FullRowSelect;
            this.GrdCurrency.CellContentClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdCurrency_CellContentClick);
            this.GrdCurrency.RowsAdded += new System.Windows.Forms.DataGridViewRowsAddedEventHandler(this.GrdCurrency_RowsAdded);
            this.GrdCurrency.RowsRemoved += new System.Windows.Forms.DataGridViewRowsRemovedEventHandler(this.GrdCurrency_RowsRemoved);
            // 
            // Column1
            // 
            resources.ApplyResources(this.Column1, "Column1");
            this.Column1.Name = "Column1";
            this.Column1.ReadOnly = true;
            this.Column1.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            // 
            // Column2
            // 
            resources.ApplyResources(this.Column2, "Column2");
            this.Column2.Name = "Column2";
            this.Column2.ReadOnly = true;
            this.Column2.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            // 
            // Column5
            // 
            this.Column5.DecimalLength = 2;
            dataGridViewCellStyle2.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleRight;
            dataGridViewCellStyle2.Format = "F2";
            this.Column5.DefaultCellStyle = dataGridViewCellStyle2;
            resources.ApplyResources(this.Column5, "Column5");
            this.Column5.Name = "Column5";
            this.Column5.ReadOnly = true;
            this.Column5.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.Column5.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            // 
            // Column3
            // 
            resources.ApplyResources(this.Column3, "Column3");
            this.Column3.Image = ((System.Drawing.Image)(resources.GetObject("Column3.Image")));
            this.Column3.Name = "Column3";
            // 
            // Column4
            // 
            resources.ApplyResources(this.Column4, "Column4");
            this.Column4.Image = ((System.Drawing.Image)(resources.GetObject("Column4.Image")));
            this.Column4.Name = "Column4";
            // 
            // LblHelp
            // 
            resources.ApplyResources(this.LblHelp, "LblHelp");
            this.LblHelp.ForeColor = System.Drawing.Color.Blue;
            this.LblHelp.Name = "LblHelp";
            // 
            // label3
            // 
            resources.ApplyResources(this.label3, "label3");
            this.label3.Name = "label3";
            // 
            // txteditCurrencyCode
            // 
            this.txteditCurrencyCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            resources.ApplyResources(this.txteditCurrencyCode, "txteditCurrencyCode");
            this.txteditCurrencyCode.Name = "txteditCurrencyCode";
            this.txteditCurrencyCode.Tag = "";
            this.txteditCurrencyCode.TextChanged += new System.EventHandler(this.txteditCurrencyCode_TextChanged);
            this.txteditCurrencyCode.DoubleClick += new System.EventHandler(this.txteditCurrencyCode_DoubleClick);
            this.txteditCurrencyCode.Enter += new System.EventHandler(this.txteditCurrencyCode_Enter);
            this.txteditCurrencyCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.txteditCurrencyCode_KeyDown);
            this.txteditCurrencyCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.txteditCurrencyCode_KeyPress);
            this.txteditCurrencyCode.Leave += new System.EventHandler(this.txteditCurrencyCode_Leave);
            // 
            // dataGridViewTextBoxColumn1
            // 
            resources.ApplyResources(this.dataGridViewTextBoxColumn1, "dataGridViewTextBoxColumn1");
            this.dataGridViewTextBoxColumn1.Name = "dataGridViewTextBoxColumn1";
            // 
            // dataGridViewTextBoxColumn2
            // 
            resources.ApplyResources(this.dataGridViewTextBoxColumn2, "dataGridViewTextBoxColumn2");
            this.dataGridViewTextBoxColumn2.Name = "dataGridViewTextBoxColumn2";
            // 
            // tNumEditDataGridViewColumn1
            // 
            this.tNumEditDataGridViewColumn1.DecimalLength = 2;
            dataGridViewCellStyle3.Format = "F2";
            this.tNumEditDataGridViewColumn1.DefaultCellStyle = dataGridViewCellStyle3;
            resources.ApplyResources(this.tNumEditDataGridViewColumn1, "tNumEditDataGridViewColumn1");
            this.tNumEditDataGridViewColumn1.Name = "tNumEditDataGridViewColumn1";
            this.tNumEditDataGridViewColumn1.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            // 
            // GrpAdd
            // 
            this.GrpAdd.Controls.Add(this.DTP1);
            this.GrpAdd.Controls.Add(this.TxtEffectiveDate);
            this.GrpAdd.Controls.Add(this.label4);
            this.GrpAdd.Controls.Add(this.txtCurrencyValue);
            this.GrpAdd.Controls.Add(this.txtCurrencyCode);
            this.GrpAdd.Controls.Add(this.label2);
            this.GrpAdd.Controls.Add(this.lblCurrencyCode);
            this.GrpAdd.Controls.Add(this.LblMandatory);
            this.GrpAdd.Controls.Add(this.lblCurrencyName);
            this.GrpAdd.Controls.Add(this.BtnCancel);
            this.GrpAdd.Controls.Add(this.txtCurrencyName);
            this.GrpAdd.Controls.Add(this.BtnSubmit);
            this.GrpAdd.Controls.Add(this.lblCurrencyValue);
            this.GrpAdd.Controls.Add(this.label1);
            this.GrpAdd.Controls.Add(this.LblS11);
            resources.ApplyResources(this.GrpAdd, "GrpAdd");
            this.GrpAdd.Name = "GrpAdd";
            this.GrpAdd.TabStop = false;
            // 
            // DTP1
            // 
            resources.ApplyResources(this.DTP1, "DTP1");
            this.DTP1.Name = "DTP1";
            this.DTP1.ValueChanged += new System.EventHandler(this.DTP1_ValueChanged);
            // 
            // TxtEffectiveDate
            // 
            this.TxtEffectiveDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            resources.ApplyResources(this.TxtEffectiveDate, "TxtEffectiveDate");
            this.TxtEffectiveDate.Name = "TxtEffectiveDate";
            this.TxtEffectiveDate.Tag = "";
            this.TxtEffectiveDate.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtEffectiveDate_KeyDown);
            this.TxtEffectiveDate.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtEffectiveDate_KeyPress);
            // 
            // label4
            // 
            resources.ApplyResources(this.label4, "label4");
            this.label4.Name = "label4";
            this.label4.Click += new System.EventHandler(this.label4_Click);
            // 
            // GrpEdit
            // 
            this.GrpEdit.Controls.Add(this.BtnShowAll);
            this.GrpEdit.Controls.Add(this.GrdCurrency);
            this.GrpEdit.Controls.Add(this.txteditCurrencyCode);
            this.GrpEdit.Controls.Add(this.LblHelp);
            this.GrpEdit.Controls.Add(this.label3);
            resources.ApplyResources(this.GrpEdit, "GrpEdit");
            this.GrpEdit.Name = "GrpEdit";
            this.GrpEdit.TabStop = false;
            // 
            // FrmCurrency
            // 
            resources.ApplyResources(this, "$this");
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.Controls.Add(this.GrpEdit);
            this.Controls.Add(this.GrpAdd);
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.KeyPreview = true;
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmCurrency";
            this.Tag = "Currency";
            this.Activated += new System.EventHandler(this.FrmCurrency_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmCurrency_FormClosing);
            this.Load += new System.EventHandler(this.FrmCurrency_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmCurrency_KeyPress);
            ((System.ComponentModel.ISupportInitialize)(this.GrdCurrency)).EndInit();
            this.GrpAdd.ResumeLayout(false);
            this.GrpAdd.PerformLayout();
            this.GrpEdit.ResumeLayout(false);
            this.GrpEdit.PerformLayout();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.Label LblS11;
        private System.Windows.Forms.Label lblCurrencyValue;
        private System.Windows.Forms.TextBox txtCurrencyName;
        private System.Windows.Forms.Label lblCurrencyName;
        private System.Windows.Forms.Label lblCurrencyCode;
        private System.Windows.Forms.TextBox txtCurrencyCode;
        private System.Windows.Forms.Label LblMandatory;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.TextBox txtCurrencyValue;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.TextBox txteditCurrencyCode;
        private System.Windows.Forms.Label LblHelp;
        private System.Windows.Forms.DataGridView GrdCurrency;
        private System.Windows.Forms.Button BtnShowAll;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn1;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn2;
        private TNumEditDataGridViewColumn tNumEditDataGridViewColumn1;
        private System.Windows.Forms.GroupBox GrpAdd;
        private System.Windows.Forms.GroupBox GrpEdit;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column1;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column2;
        private TNumEditDataGridViewColumn Column5;
        private System.Windows.Forms.DataGridViewImageColumn Column3;
        private System.Windows.Forms.DataGridViewImageColumn Column4;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.TextBox TxtEffectiveDate;
        private System.Windows.Forms.DateTimePicker DTP1;
    }
}