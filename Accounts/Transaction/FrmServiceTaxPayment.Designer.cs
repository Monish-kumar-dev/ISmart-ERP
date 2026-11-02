namespace SWOT_MFG
{
    partial class FrmServiceTaxPayment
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmServiceTaxPayment));
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle1 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle2 = new System.Windows.Forms.DataGridViewCellStyle();
            this.TpCtrlServiceTaxPayment = new System.Windows.Forms.TabControl();
            this.Add = new System.Windows.Forms.TabPage();
            this.DTP5 = new System.Windows.Forms.DateTimePicker();
            this.TxtSlDate = new System.Windows.Forms.TextBox();
            this.LblVocherDate = new System.Windows.Forms.Label();
            this.TxtAccYear = new System.Windows.Forms.TextBox();
            this.txtSINo = new System.Windows.Forms.TextBox();
            this.LblVocherNo = new System.Windows.Forms.Label();
            this.LblMandatory = new System.Windows.Forms.Label();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.TxtTotalDiff = new System.Windows.Forms.TextBox();
            this.TxtSTotal = new System.Windows.Forms.TextBox();
            this.LbllTotalDifference = new System.Windows.Forms.Label();
            this.TxtPTotal = new System.Windows.Forms.TextBox();
            this.LblSTotal = new System.Windows.Forms.Label();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.LblPTotal = new System.Windows.Forms.Label();
            this.LblS2 = new System.Windows.Forms.Label();
            this.GrpBoxSales = new System.Windows.Forms.GroupBox();
            this.TxtSShChess = new System.Windows.Forms.TextBox();
            this.LblSShChess = new System.Windows.Forms.Label();
            this.TxtSChess = new System.Windows.Forms.TextBox();
            this.LblSEd = new System.Windows.Forms.Label();
            this.LblSChess = new System.Windows.Forms.Label();
            this.TxtSED = new System.Windows.Forms.TextBox();
            this.GrpBoxPurchase = new System.Windows.Forms.GroupBox();
            this.TxtPShChess = new System.Windows.Forms.TextBox();
            this.TxtPChess = new System.Windows.Forms.TextBox();
            this.LblPShCess = new System.Windows.Forms.Label();
            this.LblPChess = new System.Windows.Forms.Label();
            this.LblPEd = new System.Windows.Forms.Label();
            this.TxtPED = new System.Windows.Forms.TextBox();
            this.LblS1 = new System.Windows.Forms.Label();
            this.LblDate = new System.Windows.Forms.Label();
            this.DTP2 = new System.Windows.Forms.DateTimePicker();
            this.DTP1 = new System.Windows.Forms.DateTimePicker();
            this.TxtTo = new System.Windows.Forms.TextBox();
            this.TxtFrom = new System.Windows.Forms.TextBox();
            this.LblTo = new System.Windows.Forms.Label();
            this.LblFrom = new System.Windows.Forms.Label();
            this.txtCodeGen = new System.Windows.Forms.TextBox();
            this.Edit = new System.Windows.Forms.TabPage();
            this.GrdServiceTax = new SWOT_MFG.DataGridViewEx();
            this.Column1 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column2 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.FromDate = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.ToDate = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.GrdEdit = new System.Windows.Forms.DataGridViewImageColumn();
            this.GrdDelete = new System.Windows.Forms.DataGridViewImageColumn();
            this.TpCtrlServiceTaxPayment.SuspendLayout();
            this.Add.SuspendLayout();
            this.GrpBoxSales.SuspendLayout();
            this.GrpBoxPurchase.SuspendLayout();
            this.Edit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdServiceTax)).BeginInit();
            this.SuspendLayout();
            // 
            // TpCtrlServiceTaxPayment
            // 
            this.TpCtrlServiceTaxPayment.Controls.Add(this.Add);
            this.TpCtrlServiceTaxPayment.Controls.Add(this.Edit);
            this.TpCtrlServiceTaxPayment.Location = new System.Drawing.Point(-4, 3);
            this.TpCtrlServiceTaxPayment.Name = "TpCtrlServiceTaxPayment";
            this.TpCtrlServiceTaxPayment.SelectedIndex = 0;
            this.TpCtrlServiceTaxPayment.Size = new System.Drawing.Size(696, 372);
            this.TpCtrlServiceTaxPayment.TabIndex = 0;
            this.TpCtrlServiceTaxPayment.SelectedIndexChanged += new System.EventHandler(this.TpCtrlServiceTaxPayment_SelectedIndexChanged);
            // 
            // Add
            // 
            this.Add.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.Add.Controls.Add(this.DTP5);
            this.Add.Controls.Add(this.TxtSlDate);
            this.Add.Controls.Add(this.LblVocherDate);
            this.Add.Controls.Add(this.TxtAccYear);
            this.Add.Controls.Add(this.txtSINo);
            this.Add.Controls.Add(this.LblVocherNo);
            this.Add.Controls.Add(this.LblMandatory);
            this.Add.Controls.Add(this.BtnSubmit);
            this.Add.Controls.Add(this.BtnCancel);
            this.Add.Controls.Add(this.TxtTotalDiff);
            this.Add.Controls.Add(this.TxtSTotal);
            this.Add.Controls.Add(this.LbllTotalDifference);
            this.Add.Controls.Add(this.TxtPTotal);
            this.Add.Controls.Add(this.LblSTotal);
            this.Add.Controls.Add(this.BtnProcess);
            this.Add.Controls.Add(this.LblPTotal);
            this.Add.Controls.Add(this.LblS2);
            this.Add.Controls.Add(this.GrpBoxSales);
            this.Add.Controls.Add(this.GrpBoxPurchase);
            this.Add.Controls.Add(this.LblS1);
            this.Add.Controls.Add(this.LblDate);
            this.Add.Controls.Add(this.DTP2);
            this.Add.Controls.Add(this.DTP1);
            this.Add.Controls.Add(this.TxtTo);
            this.Add.Controls.Add(this.TxtFrom);
            this.Add.Controls.Add(this.LblTo);
            this.Add.Controls.Add(this.LblFrom);
            this.Add.Controls.Add(this.txtCodeGen);
            this.Add.Location = new System.Drawing.Point(4, 27);
            this.Add.Name = "Add";
            this.Add.Padding = new System.Windows.Forms.Padding(3);
            this.Add.Size = new System.Drawing.Size(688, 341);
            this.Add.TabIndex = 0;
            this.Add.Text = "Add";
            // 
            // DTP5
            // 
            this.DTP5.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP5.Location = new System.Drawing.Point(426, 10);
            this.DTP5.Name = "DTP5";
            this.DTP5.Size = new System.Drawing.Size(20, 26);
            this.DTP5.TabIndex = 277;
            this.DTP5.ValueChanged += new System.EventHandler(this.DTP5_ValueChanged_1);
            // 
            // TxtSlDate
            // 
            this.TxtSlDate.BackColor = System.Drawing.Color.White;
            this.TxtSlDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSlDate.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSlDate.Location = new System.Drawing.Point(342, 10);
            this.TxtSlDate.Name = "TxtSlDate";
            this.TxtSlDate.ReadOnly = true;
            this.TxtSlDate.Size = new System.Drawing.Size(104, 26);
            this.TxtSlDate.TabIndex = 276;
            // 
            // LblVocherDate
            // 
            this.LblVocherDate.AutoSize = true;
            this.LblVocherDate.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblVocherDate.Location = new System.Drawing.Point(282, 12);
            this.LblVocherDate.Name = "LblVocherDate";
            this.LblVocherDate.Size = new System.Drawing.Size(44, 18);
            this.LblVocherDate.TabIndex = 275;
            this.LblVocherDate.Text = "Date :";
            // 
            // TxtAccYear
            // 
            this.TxtAccYear.BackColor = System.Drawing.Color.White;
            this.TxtAccYear.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtAccYear.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtAccYear.Location = new System.Drawing.Point(143, 12);
            this.TxtAccYear.Name = "TxtAccYear";
            this.TxtAccYear.ReadOnly = true;
            this.TxtAccYear.Size = new System.Drawing.Size(70, 26);
            this.TxtAccYear.TabIndex = 274;
            this.TxtAccYear.Tag = "";
            // 
            // txtSINo
            // 
            this.txtSINo.BackColor = System.Drawing.Color.White;
            this.txtSINo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtSINo.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtSINo.Location = new System.Drawing.Point(72, 12);
            this.txtSINo.Name = "txtSINo";
            this.txtSINo.ReadOnly = true;
            this.txtSINo.Size = new System.Drawing.Size(72, 26);
            this.txtSINo.TabIndex = 273;
            this.txtSINo.Tag = "";
            // 
            // LblVocherNo
            // 
            this.LblVocherNo.AutoSize = true;
            this.LblVocherNo.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblVocherNo.Location = new System.Drawing.Point(21, 15);
            this.LblVocherNo.Name = "LblVocherNo";
            this.LblVocherNo.Size = new System.Drawing.Size(47, 18);
            this.LblVocherNo.TabIndex = 21;
            this.LblVocherNo.Text = "Sl No :";
            // 
            // LblMandatory
            // 
            this.LblMandatory.AutoSize = true;
            this.LblMandatory.ForeColor = System.Drawing.Color.Blue;
            this.LblMandatory.Location = new System.Drawing.Point(559, 320);
            this.LblMandatory.Name = "LblMandatory";
            this.LblMandatory.Size = new System.Drawing.Size(126, 18);
            this.LblMandatory.TabIndex = 20;
            this.LblMandatory.Text = "* Mandatory Fields";
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.White;
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(244, 301);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(100, 34);
            this.BtnSubmit.TabIndex = 10;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(344, 301);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(100, 34);
            this.BtnCancel.TabIndex = 11;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // TxtTotalDiff
            // 
            this.TxtTotalDiff.BackColor = System.Drawing.SystemColors.Window;
            this.TxtTotalDiff.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtTotalDiff.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtTotalDiff.Location = new System.Drawing.Point(321, 260);
            this.TxtTotalDiff.MaxLength = 100;
            this.TxtTotalDiff.Name = "TxtTotalDiff";
            this.TxtTotalDiff.ReadOnly = true;
            this.TxtTotalDiff.Size = new System.Drawing.Size(125, 26);
            this.TxtTotalDiff.TabIndex = 9;
            this.TxtTotalDiff.Tag = "";
            this.TxtTotalDiff.TextAlign = System.Windows.Forms.HorizontalAlignment.Right;
            // 
            // TxtSTotal
            // 
            this.TxtSTotal.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSTotal.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSTotal.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSTotal.Location = new System.Drawing.Point(522, 218);
            this.TxtSTotal.MaxLength = 100;
            this.TxtSTotal.Name = "TxtSTotal";
            this.TxtSTotal.ReadOnly = true;
            this.TxtSTotal.Size = new System.Drawing.Size(125, 26);
            this.TxtSTotal.TabIndex = 8;
            this.TxtSTotal.Tag = "";
            this.TxtSTotal.TextAlign = System.Windows.Forms.HorizontalAlignment.Right;
            // 
            // LbllTotalDifference
            // 
            this.LbllTotalDifference.AutoSize = true;
            this.LbllTotalDifference.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LbllTotalDifference.Location = new System.Drawing.Point(245, 263);
            this.LbllTotalDifference.Name = "LbllTotalDifference";
            this.LbllTotalDifference.Size = new System.Drawing.Size(73, 18);
            this.LbllTotalDifference.TabIndex = 19;
            this.LbllTotalDifference.Text = "Total Diff. :";
            // 
            // TxtPTotal
            // 
            this.TxtPTotal.BackColor = System.Drawing.SystemColors.Window;
            this.TxtPTotal.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtPTotal.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtPTotal.Location = new System.Drawing.Point(142, 218);
            this.TxtPTotal.MaxLength = 100;
            this.TxtPTotal.Name = "TxtPTotal";
            this.TxtPTotal.ReadOnly = true;
            this.TxtPTotal.Size = new System.Drawing.Size(125, 26);
            this.TxtPTotal.TabIndex = 7;
            this.TxtPTotal.Tag = "";
            this.TxtPTotal.TextAlign = System.Windows.Forms.HorizontalAlignment.Right;
            // 
            // LblSTotal
            // 
            this.LblSTotal.AutoSize = true;
            this.LblSTotal.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSTotal.Location = new System.Drawing.Point(474, 221);
            this.LblSTotal.Name = "LblSTotal";
            this.LblSTotal.Size = new System.Drawing.Size(45, 18);
            this.LblSTotal.TabIndex = 18;
            this.LblSTotal.Text = "Total :";
            // 
            // BtnProcess
            // 
            this.BtnProcess.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnProcess.BackgroundImage")));
            this.BtnProcess.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnProcess.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnProcess.ForeColor = System.Drawing.Color.White;
            this.BtnProcess.Location = new System.Drawing.Point(564, 23);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(100, 34);
            this.BtnProcess.TabIndex = 4;
            this.BtnProcess.Text = "P&rocess";
            this.BtnProcess.UseVisualStyleBackColor = true;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // LblPTotal
            // 
            this.LblPTotal.AutoSize = true;
            this.LblPTotal.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblPTotal.Location = new System.Drawing.Point(94, 221);
            this.LblPTotal.Name = "LblPTotal";
            this.LblPTotal.Size = new System.Drawing.Size(45, 18);
            this.LblPTotal.TabIndex = 17;
            this.LblPTotal.Text = "Total :";
            // 
            // LblS2
            // 
            this.LblS2.AutoSize = true;
            this.LblS2.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS2.ForeColor = System.Drawing.Color.Blue;
            this.LblS2.Location = new System.Drawing.Point(448, 52);
            this.LblS2.Name = "LblS2";
            this.LblS2.Size = new System.Drawing.Size(15, 18);
            this.LblS2.TabIndex = 16;
            this.LblS2.Text = "*";
            // 
            // GrpBoxSales
            // 
            this.GrpBoxSales.Controls.Add(this.TxtSShChess);
            this.GrpBoxSales.Controls.Add(this.LblSShChess);
            this.GrpBoxSales.Controls.Add(this.TxtSChess);
            this.GrpBoxSales.Controls.Add(this.LblSEd);
            this.GrpBoxSales.Controls.Add(this.LblSChess);
            this.GrpBoxSales.Controls.Add(this.TxtSED);
            this.GrpBoxSales.Location = new System.Drawing.Point(395, 82);
            this.GrpBoxSales.Name = "GrpBoxSales";
            this.GrpBoxSales.Size = new System.Drawing.Size(275, 128);
            this.GrpBoxSales.TabIndex = 6;
            this.GrpBoxSales.TabStop = false;
            this.GrpBoxSales.Text = "Sales";
            // 
            // TxtSShChess
            // 
            this.TxtSShChess.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSShChess.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSShChess.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSShChess.Location = new System.Drawing.Point(127, 87);
            this.TxtSShChess.MaxLength = 100;
            this.TxtSShChess.Name = "TxtSShChess";
            this.TxtSShChess.ReadOnly = true;
            this.TxtSShChess.Size = new System.Drawing.Size(125, 26);
            this.TxtSShChess.TabIndex = 2;
            this.TxtSShChess.Tag = "";
            this.TxtSShChess.TextAlign = System.Windows.Forms.HorizontalAlignment.Right;
            // 
            // LblSShChess
            // 
            this.LblSShChess.AutoSize = true;
            this.LblSShChess.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSShChess.Location = new System.Drawing.Point(54, 90);
            this.LblSShChess.Name = "LblSShChess";
            this.LblSShChess.Size = new System.Drawing.Size(70, 18);
            this.LblSShChess.TabIndex = 5;
            this.LblSShChess.Text = "SH Chess :";
            // 
            // TxtSChess
            // 
            this.TxtSChess.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSChess.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSChess.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSChess.Location = new System.Drawing.Point(127, 56);
            this.TxtSChess.MaxLength = 100;
            this.TxtSChess.Name = "TxtSChess";
            this.TxtSChess.ReadOnly = true;
            this.TxtSChess.Size = new System.Drawing.Size(125, 26);
            this.TxtSChess.TabIndex = 1;
            this.TxtSChess.Tag = "";
            this.TxtSChess.TextAlign = System.Windows.Forms.HorizontalAlignment.Right;
            // 
            // LblSEd
            // 
            this.LblSEd.AutoSize = true;
            this.LblSEd.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSEd.Location = new System.Drawing.Point(18, 28);
            this.LblSEd.Name = "LblSEd";
            this.LblSEd.Size = new System.Drawing.Size(106, 18);
            this.LblSEd.TabIndex = 3;
            this.LblSEd.Text = "ED / Sevice Tax :";
            // 
            // LblSChess
            // 
            this.LblSChess.AutoSize = true;
            this.LblSChess.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSChess.Location = new System.Drawing.Point(73, 59);
            this.LblSChess.Name = "LblSChess";
            this.LblSChess.Size = new System.Drawing.Size(51, 18);
            this.LblSChess.TabIndex = 4;
            this.LblSChess.Text = "Chess :";
            // 
            // TxtSED
            // 
            this.TxtSED.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSED.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSED.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSED.Location = new System.Drawing.Point(127, 25);
            this.TxtSED.MaxLength = 100;
            this.TxtSED.Name = "TxtSED";
            this.TxtSED.ReadOnly = true;
            this.TxtSED.Size = new System.Drawing.Size(125, 26);
            this.TxtSED.TabIndex = 0;
            this.TxtSED.Tag = "";
            this.TxtSED.TextAlign = System.Windows.Forms.HorizontalAlignment.Right;
            // 
            // GrpBoxPurchase
            // 
            this.GrpBoxPurchase.Controls.Add(this.TxtPShChess);
            this.GrpBoxPurchase.Controls.Add(this.TxtPChess);
            this.GrpBoxPurchase.Controls.Add(this.LblPShCess);
            this.GrpBoxPurchase.Controls.Add(this.LblPChess);
            this.GrpBoxPurchase.Controls.Add(this.LblPEd);
            this.GrpBoxPurchase.Controls.Add(this.TxtPED);
            this.GrpBoxPurchase.Location = new System.Drawing.Point(17, 82);
            this.GrpBoxPurchase.Name = "GrpBoxPurchase";
            this.GrpBoxPurchase.Size = new System.Drawing.Size(275, 128);
            this.GrpBoxPurchase.TabIndex = 5;
            this.GrpBoxPurchase.TabStop = false;
            this.GrpBoxPurchase.Text = "Purchase";
            // 
            // TxtPShChess
            // 
            this.TxtPShChess.BackColor = System.Drawing.SystemColors.Window;
            this.TxtPShChess.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtPShChess.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtPShChess.Location = new System.Drawing.Point(125, 87);
            this.TxtPShChess.MaxLength = 100;
            this.TxtPShChess.Name = "TxtPShChess";
            this.TxtPShChess.ReadOnly = true;
            this.TxtPShChess.Size = new System.Drawing.Size(125, 26);
            this.TxtPShChess.TabIndex = 2;
            this.TxtPShChess.Tag = "";
            this.TxtPShChess.TextAlign = System.Windows.Forms.HorizontalAlignment.Right;
            // 
            // TxtPChess
            // 
            this.TxtPChess.BackColor = System.Drawing.SystemColors.Window;
            this.TxtPChess.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtPChess.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtPChess.Location = new System.Drawing.Point(125, 56);
            this.TxtPChess.MaxLength = 100;
            this.TxtPChess.Name = "TxtPChess";
            this.TxtPChess.ReadOnly = true;
            this.TxtPChess.Size = new System.Drawing.Size(125, 26);
            this.TxtPChess.TabIndex = 1;
            this.TxtPChess.Tag = "";
            this.TxtPChess.TextAlign = System.Windows.Forms.HorizontalAlignment.Right;
            // 
            // LblPShCess
            // 
            this.LblPShCess.AutoSize = true;
            this.LblPShCess.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblPShCess.Location = new System.Drawing.Point(52, 90);
            this.LblPShCess.Name = "LblPShCess";
            this.LblPShCess.Size = new System.Drawing.Size(70, 18);
            this.LblPShCess.TabIndex = 5;
            this.LblPShCess.Text = "SH Chess :";
            // 
            // LblPChess
            // 
            this.LblPChess.AutoSize = true;
            this.LblPChess.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblPChess.Location = new System.Drawing.Point(71, 59);
            this.LblPChess.Name = "LblPChess";
            this.LblPChess.Size = new System.Drawing.Size(51, 18);
            this.LblPChess.TabIndex = 4;
            this.LblPChess.Text = "Chess :";
            // 
            // LblPEd
            // 
            this.LblPEd.AutoSize = true;
            this.LblPEd.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblPEd.Location = new System.Drawing.Point(16, 28);
            this.LblPEd.Name = "LblPEd";
            this.LblPEd.Size = new System.Drawing.Size(106, 18);
            this.LblPEd.TabIndex = 3;
            this.LblPEd.Text = "ED / Sevice Tax :";
            // 
            // TxtPED
            // 
            this.TxtPED.BackColor = System.Drawing.SystemColors.Window;
            this.TxtPED.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtPED.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtPED.Location = new System.Drawing.Point(125, 25);
            this.TxtPED.MaxLength = 100;
            this.TxtPED.Name = "TxtPED";
            this.TxtPED.ReadOnly = true;
            this.TxtPED.Size = new System.Drawing.Size(125, 26);
            this.TxtPED.TabIndex = 0;
            this.TxtPED.Tag = "";
            this.TxtPED.TextAlign = System.Windows.Forms.HorizontalAlignment.Right;
            // 
            // LblS1
            // 
            this.LblS1.AutoSize = true;
            this.LblS1.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS1.ForeColor = System.Drawing.Color.Blue;
            this.LblS1.Location = new System.Drawing.Point(176, 50);
            this.LblS1.Name = "LblS1";
            this.LblS1.Size = new System.Drawing.Size(15, 18);
            this.LblS1.TabIndex = 13;
            this.LblS1.Text = "*";
            // 
            // LblDate
            // 
            this.LblDate.AutoSize = true;
            this.LblDate.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblDate.ForeColor = System.Drawing.Color.Blue;
            this.LblDate.Location = new System.Drawing.Point(192, 48);
            this.LblDate.Name = "LblDate";
            this.LblDate.Size = new System.Drawing.Size(98, 18);
            this.LblDate.TabIndex = 14;
            this.LblDate.Text = "(dd/MM/yyyy)";
            this.LblDate.Visible = false;
            // 
            // DTP2
            // 
            this.DTP2.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP2.Location = new System.Drawing.Point(421, 45);
            this.DTP2.Name = "DTP2";
            this.DTP2.Size = new System.Drawing.Size(20, 26);
            this.DTP2.TabIndex = 3;
            this.DTP2.ValueChanged += new System.EventHandler(this.DTP2_ValueChanged);
            // 
            // DTP1
            // 
            this.DTP1.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP1.Location = new System.Drawing.Point(150, 44);
            this.DTP1.Name = "DTP1";
            this.DTP1.Size = new System.Drawing.Size(20, 26);
            this.DTP1.TabIndex = 1;
            this.DTP1.ValueChanged += new System.EventHandler(this.DTP1_ValueChanged);
            // 
            // TxtTo
            // 
            this.TxtTo.BackColor = System.Drawing.SystemColors.Window;
            this.TxtTo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtTo.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtTo.Location = new System.Drawing.Point(342, 45);
            this.TxtTo.MaxLength = 10;
            this.TxtTo.Name = "TxtTo";
            this.TxtTo.Size = new System.Drawing.Size(100, 26);
            this.TxtTo.TabIndex = 2;
            this.TxtTo.Tag = "D To";
            this.TxtTo.TextChanged += new System.EventHandler(this.TxtTo_TextChanged);
            this.TxtTo.Enter += new System.EventHandler(this.TxtTo_Enter);
            this.TxtTo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtTo_KeyPress);
            this.TxtTo.Leave += new System.EventHandler(this.TxtTo_Leave);
            // 
            // TxtFrom
            // 
            this.TxtFrom.BackColor = System.Drawing.SystemColors.Window;
            this.TxtFrom.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtFrom.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtFrom.Location = new System.Drawing.Point(71, 44);
            this.TxtFrom.MaxLength = 10;
            this.TxtFrom.Name = "TxtFrom";
            this.TxtFrom.Size = new System.Drawing.Size(100, 26);
            this.TxtFrom.TabIndex = 0;
            this.TxtFrom.Tag = "D From";
            this.TxtFrom.TextChanged += new System.EventHandler(this.TxtFrom_TextChanged);
            this.TxtFrom.Enter += new System.EventHandler(this.TxtFrom_Enter);
            this.TxtFrom.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtFrom_KeyPress);
            this.TxtFrom.Leave += new System.EventHandler(this.TxtFrom_Leave);
            // 
            // LblTo
            // 
            this.LblTo.AutoSize = true;
            this.LblTo.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblTo.Location = new System.Drawing.Point(310, 48);
            this.LblTo.Name = "LblTo";
            this.LblTo.Size = new System.Drawing.Size(29, 18);
            this.LblTo.TabIndex = 15;
            this.LblTo.Text = "To :";
            // 
            // LblFrom
            // 
            this.LblFrom.AutoSize = true;
            this.LblFrom.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblFrom.Location = new System.Drawing.Point(21, 47);
            this.LblFrom.Name = "LblFrom";
            this.LblFrom.Size = new System.Drawing.Size(47, 18);
            this.LblFrom.TabIndex = 12;
            this.LblFrom.Text = "From :";
            // 
            // txtCodeGen
            // 
            this.txtCodeGen.BackColor = System.Drawing.Color.White;
            this.txtCodeGen.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtCodeGen.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtCodeGen.Location = new System.Drawing.Point(73, 12);
            this.txtCodeGen.Name = "txtCodeGen";
            this.txtCodeGen.ReadOnly = true;
            this.txtCodeGen.Size = new System.Drawing.Size(70, 26);
            this.txtCodeGen.TabIndex = 278;
            this.txtCodeGen.Tag = "";
            // 
            // Edit
            // 
            this.Edit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.Edit.Controls.Add(this.GrdServiceTax);
            this.Edit.Location = new System.Drawing.Point(4, 27);
            this.Edit.Name = "Edit";
            this.Edit.Padding = new System.Windows.Forms.Padding(3);
            this.Edit.Size = new System.Drawing.Size(688, 341);
            this.Edit.TabIndex = 1;
            this.Edit.Text = "Edit";
            // 
            // GrdServiceTax
            // 
            this.GrdServiceTax.BackgroundColor = System.Drawing.Color.White;
            dataGridViewCellStyle1.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle1.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle1.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold);
            dataGridViewCellStyle1.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle1.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle1.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle1.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdServiceTax.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle1;
            this.GrdServiceTax.ColumnHeadersHeight = 40;
            this.GrdServiceTax.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdServiceTax.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.Column1,
            this.Column2,
            this.FromDate,
            this.ToDate,
            this.GrdEdit,
            this.GrdDelete});
            this.GrdServiceTax.GridColor = System.Drawing.Color.Black;
            this.GrdServiceTax.Location = new System.Drawing.Point(30, 12);
            this.GrdServiceTax.Name = "GrdServiceTax";
            dataGridViewCellStyle2.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle2.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle2.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold);
            dataGridViewCellStyle2.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle2.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle2.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle2.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdServiceTax.RowHeadersDefaultCellStyle = dataGridViewCellStyle2;
            this.GrdServiceTax.RowHeadersWidth = 70;
            this.GrdServiceTax.RowHeadersWidthSizeMode = System.Windows.Forms.DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            this.GrdServiceTax.SelectionMode = System.Windows.Forms.DataGridViewSelectionMode.FullRowSelect;
            this.GrdServiceTax.Size = new System.Drawing.Size(628, 329);
            this.GrdServiceTax.TabIndex = 0;
            this.GrdServiceTax.CellContentClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdServiceTax_CellContentClick);
            this.GrdServiceTax.RowsAdded += new System.Windows.Forms.DataGridViewRowsAddedEventHandler(this.GrdServiceTax_RowsAdded);
            this.GrdServiceTax.RowsRemoved += new System.Windows.Forms.DataGridViewRowsRemovedEventHandler(this.GrdServiceTax_RowsRemoved);
            // 
            // Column1
            // 
            this.Column1.HeaderText = "SINO";
            this.Column1.Name = "Column1";
            // 
            // Column2
            // 
            this.Column2.HeaderText = "SIDATE";
            this.Column2.Name = "Column2";
            // 
            // FromDate
            // 
            this.FromDate.HeaderText = "From Date";
            this.FromDate.Name = "FromDate";
            this.FromDate.ReadOnly = true;
            this.FromDate.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.FromDate.Width = 125;
            // 
            // ToDate
            // 
            this.ToDate.HeaderText = "To Date";
            this.ToDate.Name = "ToDate";
            this.ToDate.ReadOnly = true;
            this.ToDate.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.ToDate.Width = 125;
            // 
            // GrdEdit
            // 
            this.GrdEdit.HeaderText = "Edit";
            this.GrdEdit.Image = ((System.Drawing.Image)(resources.GetObject("GrdEdit.Image")));
            this.GrdEdit.Name = "GrdEdit";
            this.GrdEdit.Width = 50;
            // 
            // GrdDelete
            // 
            this.GrdDelete.HeaderText = "Delete";
            this.GrdDelete.Image = ((System.Drawing.Image)(resources.GetObject("GrdDelete.Image")));
            this.GrdDelete.Name = "GrdDelete";
            this.GrdDelete.Width = 50;
            // 
            // FrmServiceTaxPayment
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(8F, 18F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.ClientSize = new System.Drawing.Size(689, 372);
            this.Controls.Add(this.TpCtrlServiceTaxPayment);
            this.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold);
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.KeyPreview = true;
            this.Margin = new System.Windows.Forms.Padding(4);
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmServiceTaxPayment";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterParent;
            this.Text = "Service Tax Payment";
            this.Activated += new System.EventHandler(this.FrmServiceTaxPayment_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmServiceTaxPayment_FormClosing);
            this.Load += new System.EventHandler(this.FrmServiceTaxPayment_Load_1);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmServiceTaxPayment_KeyPress);
            this.TpCtrlServiceTaxPayment.ResumeLayout(false);
            this.Add.ResumeLayout(false);
            this.Add.PerformLayout();
            this.GrpBoxSales.ResumeLayout(false);
            this.GrpBoxSales.PerformLayout();
            this.GrpBoxPurchase.ResumeLayout(false);
            this.GrpBoxPurchase.PerformLayout();
            this.Edit.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.GrdServiceTax)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.TabControl TpCtrlServiceTaxPayment;
        private System.Windows.Forms.TabPage Add;
        private System.Windows.Forms.TabPage Edit;
        private System.Windows.Forms.Label LblTo;
        private System.Windows.Forms.Label LblFrom;
        private System.Windows.Forms.Label LblDate;
        private System.Windows.Forms.DateTimePicker DTP2;
        private System.Windows.Forms.DateTimePicker DTP1;
        private System.Windows.Forms.TextBox TxtTo;
        private System.Windows.Forms.TextBox TxtFrom;
        private System.Windows.Forms.Label LblS1;
        private System.Windows.Forms.GroupBox GrpBoxSales;
        private System.Windows.Forms.GroupBox GrpBoxPurchase;
        private System.Windows.Forms.Label LblS2;
        private System.Windows.Forms.Label LblPShCess;
        private System.Windows.Forms.Label LblPChess;
        private System.Windows.Forms.Label LblPEd;
        private System.Windows.Forms.Label LblSShChess;
        private System.Windows.Forms.Label LblSEd;
        private System.Windows.Forms.Label LblSChess;
        private System.Windows.Forms.TextBox TxtSShChess;
        private System.Windows.Forms.TextBox TxtSChess;
        private System.Windows.Forms.TextBox TxtSED;
        private System.Windows.Forms.TextBox TxtPShChess;
        private System.Windows.Forms.TextBox TxtPChess;
        private System.Windows.Forms.TextBox TxtPED;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.TextBox TxtSTotal;
        private System.Windows.Forms.TextBox TxtPTotal;
        private System.Windows.Forms.Label LblSTotal;
        private System.Windows.Forms.Label LblPTotal;
        private System.Windows.Forms.TextBox TxtTotalDiff;
        private System.Windows.Forms.Label LbllTotalDifference;
        private DataGridViewEx GrdServiceTax;
        private System.Windows.Forms.Label LblMandatory;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Label LblVocherNo;
        private System.Windows.Forms.TextBox txtSINo;
        private System.Windows.Forms.TextBox TxtAccYear;
        private System.Windows.Forms.Label LblVocherDate;
        private System.Windows.Forms.DateTimePicker DTP5;
        private System.Windows.Forms.TextBox TxtSlDate;
        private System.Windows.Forms.TextBox txtCodeGen;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column1;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column2;
        private System.Windows.Forms.DataGridViewTextBoxColumn FromDate;
        private System.Windows.Forms.DataGridViewTextBoxColumn ToDate;
        private System.Windows.Forms.DataGridViewImageColumn GrdEdit;
        private System.Windows.Forms.DataGridViewImageColumn GrdDelete;
    }
}