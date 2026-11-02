namespace SWOT_MFG
{
    partial class FrmOTEstimation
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmOTEstimation));
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle1 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle2 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle3 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle4 = new System.Windows.Forms.DataGridViewCellStyle();
            this.tbCntrlStax = new System.Windows.Forms.TabControl();
            this.Add = new System.Windows.Forms.TabPage();
            this.TxtDepartmentCode = new System.Windows.Forms.TextBox();
            this.TxtShiftCode = new System.Windows.Forms.TextBox();
            this.label7 = new System.Windows.Forms.Label();
            this.Lblhp2 = new System.Windows.Forms.Label();
            this.LblHp1 = new System.Windows.Forms.Label();
            this.label3 = new System.Windows.Forms.Label();
            this.Lblhp = new System.Windows.Forms.Label();
            this.label1 = new System.Windows.Forms.Label();
            this.LblHelp = new System.Windows.Forms.Label();
            this.TxtTotal = new System.Windows.Forms.TextBox();
            this.LblTotal = new System.Windows.Forms.Label();
            this.TxtEnd = new System.Windows.Forms.TextBox();
            this.LblEnd = new System.Windows.Forms.Label();
            this.TxtStart = new System.Windows.Forms.TextBox();
            this.LblStart = new System.Windows.Forms.Label();
            this.TxtShift = new System.Windows.Forms.TextBox();
            this.LblShift = new System.Windows.Forms.Label();
            this.TxtDepart = new System.Windows.Forms.TextBox();
            this.LblDepart = new System.Windows.Forms.Label();
            this.TxtCostCenter = new System.Windows.Forms.TextBox();
            this.LblZone = new System.Windows.Forms.Label();
            this.label6 = new System.Windows.Forms.Label();
            this.label5 = new System.Windows.Forms.Label();
            this.lblrow = new System.Windows.Forms.Label();
            this.LblRowInsert = new System.Windows.Forms.Label();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.GrdTDSEstimation = new System.Windows.Forms.DataGridView();
            this.Column1 = new SWOT_MFG.DataGridViewEx.DataGridViewUpperCaseTextBoxColumn();
            this.Column2 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column4 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column5 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column6 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column8 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column3 = new SWOT_MFG.TimeFormat.TimeFormatColumn();
            this.dateTimePicker1 = new System.Windows.Forms.DateTimePicker();
            this.TxtTDate = new System.Windows.Forms.TextBox();
            this.LblDate = new System.Windows.Forms.Label();
            this.TxtTransNo = new System.Windows.Forms.TextBox();
            this.LblTranNo = new System.Windows.Forms.Label();
            this.Edit = new System.Windows.Forms.TabPage();
            this.FlxSOTEstimation = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.button1 = new System.Windows.Forms.Button();
            this.label4 = new System.Windows.Forms.Label();
            this.LblEditF1 = new System.Windows.Forms.Label();
            this.TxtSTranNo = new System.Windows.Forms.TextBox();
            this.GrdType = new SWOT_MFG.DataGridViewEx();
            this.dataGridViewTextBoxColumn1 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column7 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column9 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column10 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.GrdEdit = new System.Windows.Forms.DataGridViewImageColumn();
            this.GrdDelete = new System.Windows.Forms.DataGridViewImageColumn();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.dataGridViewImageColumn1 = new System.Windows.Forms.DataGridViewImageColumn();
            this.dataGridViewImageColumn2 = new System.Windows.Forms.DataGridViewImageColumn();
            this.tbCntrlStax.SuspendLayout();
            this.Add.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdTDSEstimation)).BeginInit();
            this.Edit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxSOTEstimation)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.GrdType)).BeginInit();
            this.SuspendLayout();
            // 
            // tbCntrlStax
            // 
            this.tbCntrlStax.Controls.Add(this.Add);
            this.tbCntrlStax.Controls.Add(this.Edit);
            this.tbCntrlStax.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.tbCntrlStax.Location = new System.Drawing.Point(2, 1);
            this.tbCntrlStax.Margin = new System.Windows.Forms.Padding(3, 4, 3, 4);
            this.tbCntrlStax.Name = "tbCntrlStax";
            this.tbCntrlStax.SelectedIndex = 0;
            this.tbCntrlStax.Size = new System.Drawing.Size(978, 509);
            this.tbCntrlStax.TabIndex = 0;
            this.tbCntrlStax.SelectedIndexChanged += new System.EventHandler(this.tbCntrlStax_SelectedIndexChanged);
            // 
            // Add
            // 
            this.Add.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.Add.Controls.Add(this.TxtDepartmentCode);
            this.Add.Controls.Add(this.TxtShiftCode);
            this.Add.Controls.Add(this.label7);
            this.Add.Controls.Add(this.Lblhp2);
            this.Add.Controls.Add(this.LblHp1);
            this.Add.Controls.Add(this.label3);
            this.Add.Controls.Add(this.Lblhp);
            this.Add.Controls.Add(this.label1);
            this.Add.Controls.Add(this.LblHelp);
            this.Add.Controls.Add(this.TxtTotal);
            this.Add.Controls.Add(this.LblTotal);
            this.Add.Controls.Add(this.TxtEnd);
            this.Add.Controls.Add(this.LblEnd);
            this.Add.Controls.Add(this.TxtStart);
            this.Add.Controls.Add(this.LblStart);
            this.Add.Controls.Add(this.TxtShift);
            this.Add.Controls.Add(this.LblShift);
            this.Add.Controls.Add(this.TxtDepart);
            this.Add.Controls.Add(this.LblDepart);
            this.Add.Controls.Add(this.TxtCostCenter);
            this.Add.Controls.Add(this.LblZone);
            this.Add.Controls.Add(this.label6);
            this.Add.Controls.Add(this.label5);
            this.Add.Controls.Add(this.lblrow);
            this.Add.Controls.Add(this.LblRowInsert);
            this.Add.Controls.Add(this.BtnSubmit);
            this.Add.Controls.Add(this.BtnCancel);
            this.Add.Controls.Add(this.GrdTDSEstimation);
            this.Add.Controls.Add(this.dateTimePicker1);
            this.Add.Controls.Add(this.TxtTDate);
            this.Add.Controls.Add(this.LblDate);
            this.Add.Controls.Add(this.TxtTransNo);
            this.Add.Controls.Add(this.LblTranNo);
            this.Add.ForeColor = System.Drawing.SystemColors.ControlText;
            this.Add.Location = new System.Drawing.Point(4, 24);
            this.Add.Margin = new System.Windows.Forms.Padding(3, 4, 3, 4);
            this.Add.Name = "Add";
            this.Add.Padding = new System.Windows.Forms.Padding(3, 4, 3, 4);
            this.Add.Size = new System.Drawing.Size(970, 481);
            this.Add.TabIndex = 0;
            this.Add.Text = "Add";
            this.Add.Click += new System.EventHandler(this.Add_Click);
            // 
            // TxtDepartmentCode
            // 
            this.TxtDepartmentCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtDepartmentCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtDepartmentCode.Location = new System.Drawing.Point(282, 57);
            this.TxtDepartmentCode.Name = "TxtDepartmentCode";
            this.TxtDepartmentCode.Size = new System.Drawing.Size(167, 21);
            this.TxtDepartmentCode.TabIndex = 101;
            this.TxtDepartmentCode.Tag = "";
            this.TxtDepartmentCode.Visible = false;
            // 
            // TxtShiftCode
            // 
            this.TxtShiftCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtShiftCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtShiftCode.Location = new System.Drawing.Point(109, 57);
            this.TxtShiftCode.Name = "TxtShiftCode";
            this.TxtShiftCode.Size = new System.Drawing.Size(167, 21);
            this.TxtShiftCode.TabIndex = 100;
            this.TxtShiftCode.Tag = "";
            this.TxtShiftCode.Visible = false;
            // 
            // label7
            // 
            this.label7.AutoSize = true;
            this.label7.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label7.ForeColor = System.Drawing.Color.Blue;
            this.label7.Location = new System.Drawing.Point(691, 39);
            this.label7.Name = "label7";
            this.label7.Size = new System.Drawing.Size(12, 15);
            this.label7.TabIndex = 99;
            this.label7.Text = "*";
            // 
            // Lblhp2
            // 
            this.Lblhp2.AutoSize = true;
            this.Lblhp2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Lblhp2.ForeColor = System.Drawing.Color.Blue;
            this.Lblhp2.Location = new System.Drawing.Point(510, 63);
            this.Lblhp2.Name = "Lblhp2";
            this.Lblhp2.Size = new System.Drawing.Size(105, 15);
            this.Lblhp2.TabIndex = 98;
            this.Lblhp2.Text = "Press F1 For Help";
            this.Lblhp2.Visible = false;
            // 
            // LblHp1
            // 
            this.LblHp1.AutoSize = true;
            this.LblHp1.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHp1.ForeColor = System.Drawing.Color.Blue;
            this.LblHp1.Location = new System.Drawing.Point(115, 67);
            this.LblHp1.Name = "LblHp1";
            this.LblHp1.Size = new System.Drawing.Size(113, 18);
            this.LblHp1.TabIndex = 97;
            this.LblHp1.Text = "Press F1 For Help";
            this.LblHp1.Visible = false;
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.ForeColor = System.Drawing.Color.Blue;
            this.label3.Location = new System.Drawing.Point(279, 37);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(12, 15);
            this.label3.TabIndex = 96;
            this.label3.Text = "*";
            this.label3.Visible = false;
            // 
            // Lblhp
            // 
            this.Lblhp.AutoSize = true;
            this.Lblhp.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Lblhp.ForeColor = System.Drawing.Color.Blue;
            this.Lblhp.Location = new System.Drawing.Point(298, 37);
            this.Lblhp.Name = "Lblhp";
            this.Lblhp.Size = new System.Drawing.Size(105, 15);
            this.Lblhp.TabIndex = 95;
            this.Lblhp.Text = "Press F1 For Help";
            this.Lblhp.Visible = false;
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.Color.Blue;
            this.label1.Location = new System.Drawing.Point(345, 422);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(12, 15);
            this.label1.TabIndex = 94;
            this.label1.Text = "*";
            this.label1.Visible = false;
            // 
            // LblHelp
            // 
            this.LblHelp.AutoSize = true;
            this.LblHelp.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHelp.ForeColor = System.Drawing.Color.Blue;
            this.LblHelp.Location = new System.Drawing.Point(364, 421);
            this.LblHelp.Name = "LblHelp";
            this.LblHelp.Size = new System.Drawing.Size(105, 15);
            this.LblHelp.TabIndex = 93;
            this.LblHelp.Text = "Press F1 For Help";
            this.LblHelp.Visible = false;
            // 
            // TxtTotal
            // 
            this.TxtTotal.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtTotal.Enabled = false;
            this.TxtTotal.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtTotal.Location = new System.Drawing.Point(648, 419);
            this.TxtTotal.Name = "TxtTotal";
            this.TxtTotal.Size = new System.Drawing.Size(88, 21);
            this.TxtTotal.TabIndex = 92;
            this.TxtTotal.Tag = "";
            this.TxtTotal.Text = "0.00";
            this.TxtTotal.TextAlign = System.Windows.Forms.HorizontalAlignment.Right;
            this.TxtTotal.Visible = false;
            // 
            // LblTotal
            // 
            this.LblTotal.AutoSize = true;
            this.LblTotal.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblTotal.Location = new System.Drawing.Point(582, 422);
            this.LblTotal.Name = "LblTotal";
            this.LblTotal.Size = new System.Drawing.Size(62, 15);
            this.LblTotal.TabIndex = 91;
            this.LblTotal.Text = "Total Hrs :";
            this.LblTotal.Visible = false;
            // 
            // TxtEnd
            // 
            this.TxtEnd.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEnd.Enabled = false;
            this.TxtEnd.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtEnd.Location = new System.Drawing.Point(508, 87);
            this.TxtEnd.Name = "TxtEnd";
            this.TxtEnd.Size = new System.Drawing.Size(114, 21);
            this.TxtEnd.TabIndex = 90;
            this.TxtEnd.Tag = "";
            this.TxtEnd.Visible = false;
            // 
            // LblEnd
            // 
            this.LblEnd.AutoSize = true;
            this.LblEnd.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblEnd.Location = new System.Drawing.Point(412, 89);
            this.LblEnd.Name = "LblEnd";
            this.LblEnd.Size = new System.Drawing.Size(93, 15);
            this.LblEnd.TabIndex = 89;
            this.LblEnd.Text = "Shift End Time :";
            this.LblEnd.Visible = false;
            // 
            // TxtStart
            // 
            this.TxtStart.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtStart.Enabled = false;
            this.TxtStart.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtStart.Location = new System.Drawing.Point(109, 86);
            this.TxtStart.Name = "TxtStart";
            this.TxtStart.Size = new System.Drawing.Size(110, 21);
            this.TxtStart.TabIndex = 88;
            this.TxtStart.Tag = "";
            this.TxtStart.Visible = false;
            // 
            // LblStart
            // 
            this.LblStart.AutoSize = true;
            this.LblStart.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblStart.Location = new System.Drawing.Point(10, 89);
            this.LblStart.Name = "LblStart";
            this.LblStart.Size = new System.Drawing.Size(96, 15);
            this.LblStart.TabIndex = 87;
            this.LblStart.Text = "Shift Start Time :";
            this.LblStart.Visible = false;
            // 
            // TxtShift
            // 
            this.TxtShift.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtShift.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtShift.Location = new System.Drawing.Point(109, 34);
            this.TxtShift.Name = "TxtShift";
            this.TxtShift.Size = new System.Drawing.Size(167, 21);
            this.TxtShift.TabIndex = 86;
            this.TxtShift.Tag = "";
            this.TxtShift.Visible = false;
            this.TxtShift.DoubleClick += new System.EventHandler(this.TxtShift_DoubleClick);
            this.TxtShift.Enter += new System.EventHandler(this.TxtShift_Enter);
            this.TxtShift.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtShift_KeyDown);
            this.TxtShift.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtShift_KeyPress);
            this.TxtShift.Leave += new System.EventHandler(this.TxtShift_Leave);
            // 
            // LblShift
            // 
            this.LblShift.AutoSize = true;
            this.LblShift.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblShift.Location = new System.Drawing.Point(69, 36);
            this.LblShift.Name = "LblShift";
            this.LblShift.Size = new System.Drawing.Size(37, 15);
            this.LblShift.TabIndex = 85;
            this.LblShift.Text = "Shift :";
            this.LblShift.Visible = false;
            // 
            // TxtDepart
            // 
            this.TxtDepart.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtDepart.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtDepart.Location = new System.Drawing.Point(508, 36);
            this.TxtDepart.Name = "TxtDepart";
            this.TxtDepart.Size = new System.Drawing.Size(180, 21);
            this.TxtDepart.TabIndex = 84;
            this.TxtDepart.Tag = "";
            this.TxtDepart.DoubleClick += new System.EventHandler(this.TxtDepart_DoubleClick);
            this.TxtDepart.Enter += new System.EventHandler(this.TxtDepart_Enter);
            this.TxtDepart.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtDepart_KeyDown);
            this.TxtDepart.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtDepart_KeyPress);
            this.TxtDepart.Leave += new System.EventHandler(this.TxtDepart_Leave);
            // 
            // LblDepart
            // 
            this.LblDepart.AutoSize = true;
            this.LblDepart.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblDepart.Location = new System.Drawing.Point(427, 39);
            this.LblDepart.Name = "LblDepart";
            this.LblDepart.Size = new System.Drawing.Size(78, 15);
            this.LblDepart.TabIndex = 83;
            this.LblDepart.Text = "Department :";
            // 
            // TxtCostCenter
            // 
            this.TxtCostCenter.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtCostCenter.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtCostCenter.Location = new System.Drawing.Point(175, 419);
            this.TxtCostCenter.Name = "TxtCostCenter";
            this.TxtCostCenter.Size = new System.Drawing.Size(167, 21);
            this.TxtCostCenter.TabIndex = 82;
            this.TxtCostCenter.Tag = "";
            this.TxtCostCenter.Visible = false;
            this.TxtCostCenter.DoubleClick += new System.EventHandler(this.TxtCostCenter_DoubleClick);
            this.TxtCostCenter.Enter += new System.EventHandler(this.TxtCostCenter_Enter);
            this.TxtCostCenter.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtCostCenter_KeyDown);
            this.TxtCostCenter.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtCostCenter_KeyPress);
            this.TxtCostCenter.Leave += new System.EventHandler(this.TxtCostCenter_Leave);
            // 
            // LblZone
            // 
            this.LblZone.AutoSize = true;
            this.LblZone.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblZone.Location = new System.Drawing.Point(132, 422);
            this.LblZone.Name = "LblZone";
            this.LblZone.Size = new System.Drawing.Size(41, 15);
            this.LblZone.TabIndex = 81;
            this.LblZone.Text = "Zone :";
            this.LblZone.Visible = false;
            // 
            // label6
            // 
            this.label6.AutoSize = true;
            this.label6.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label6.ForeColor = System.Drawing.Color.Blue;
            this.label6.Location = new System.Drawing.Point(626, 10);
            this.label6.Name = "label6";
            this.label6.Size = new System.Drawing.Size(12, 15);
            this.label6.TabIndex = 80;
            this.label6.Text = "*";
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label5.ForeColor = System.Drawing.Color.Blue;
            this.label5.Location = new System.Drawing.Point(280, 11);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(12, 15);
            this.label5.TabIndex = 79;
            this.label5.Text = "*";
            // 
            // lblrow
            // 
            this.lblrow.AutoSize = true;
            this.lblrow.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblrow.ForeColor = System.Drawing.Color.Blue;
            this.lblrow.Location = new System.Drawing.Point(593, 69);
            this.lblrow.Name = "lblrow";
            this.lblrow.Size = new System.Drawing.Size(150, 18);
            this.lblrow.TabIndex = 78;
            this.lblrow.Text = "Press F2 To Delete Row";
            this.lblrow.Visible = false;
            // 
            // LblRowInsert
            // 
            this.LblRowInsert.AutoSize = true;
            this.LblRowInsert.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblRowInsert.ForeColor = System.Drawing.Color.Blue;
            this.LblRowInsert.Location = new System.Drawing.Point(349, 68);
            this.LblRowInsert.Name = "LblRowInsert";
            this.LblRowInsert.Size = new System.Drawing.Size(144, 18);
            this.LblRowInsert.TabIndex = 77;
            this.LblRowInsert.Text = "Press F3 To Insert Row";
            this.LblRowInsert.Visible = false;
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.White;
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(367, 440);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(100, 34);
            this.BtnSubmit.TabIndex = 10;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click_1);
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(468, 440);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(100, 34);
            this.BtnCancel.TabIndex = 11;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // GrdTDSEstimation
            // 
            this.GrdTDSEstimation.BackgroundColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            dataGridViewCellStyle1.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle1.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle1.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle1.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle1.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle1.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdTDSEstimation.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle1;
            this.GrdTDSEstimation.ColumnHeadersHeight = 40;
            this.GrdTDSEstimation.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.Column1,
            this.Column2,
            this.Column4,
            this.Column5,
            this.Column6,
            this.Column8,
            this.Column3});
            this.GrdTDSEstimation.Location = new System.Drawing.Point(20, 88);
            this.GrdTDSEstimation.Name = "GrdTDSEstimation";
            this.GrdTDSEstimation.RowHeadersWidth = 70;
            this.GrdTDSEstimation.Size = new System.Drawing.Size(939, 325);
            this.GrdTDSEstimation.TabIndex = 9;
            this.GrdTDSEstimation.Tag = "SSSOOOO";
            this.GrdTDSEstimation.CellClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdTDSEstimation_CellClick);
            this.GrdTDSEstimation.CellContentClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdTDSEstimation_CellContentClick);
            this.GrdTDSEstimation.CellDoubleClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdTDSEstimation_CellDoubleClick);
            this.GrdTDSEstimation.CellEnter += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdTDSEstimation_CellEnter);
            this.GrdTDSEstimation.CellLeave += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdTDSEstimation_CellLeave);
            this.GrdTDSEstimation.CellMouseDoubleClick += new System.Windows.Forms.DataGridViewCellMouseEventHandler(this.GrdTDSEstimation_CellMouseDoubleClick);
            this.GrdTDSEstimation.CellValidated += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdTDSEstimation_CellValidated);
            this.GrdTDSEstimation.RowsAdded += new System.Windows.Forms.DataGridViewRowsAddedEventHandler(this.GrdTDSEstimation_RowsAdded);
            this.GrdTDSEstimation.RowsRemoved += new System.Windows.Forms.DataGridViewRowsRemovedEventHandler(this.GrdTDSEstimation_RowsRemoved);
            this.GrdTDSEstimation.KeyDown += new System.Windows.Forms.KeyEventHandler(this.GrdTDSEstimation_KeyDown);
            this.GrdTDSEstimation.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.GrdTDSEstimation_KeyPress);
            // 
            // Column1
            // 
            this.Column1.DividerWidth = 2;
            this.Column1.HeaderText = "Employee Code";
            this.Column1.Name = "Column1";
            this.Column1.ReadOnly = true;
            this.Column1.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.Column1.Width = 110;
            // 
            // Column2
            // 
            this.Column2.HeaderText = "Employee Name";
            this.Column2.Name = "Column2";
            this.Column2.ReadOnly = true;
            this.Column2.Width = 250;
            // 
            // Column4
            // 
            this.Column4.HeaderText = "Shift Code";
            this.Column4.Name = "Column4";
            this.Column4.ReadOnly = true;
            this.Column4.Visible = false;
            // 
            // Column5
            // 
            this.Column5.HeaderText = "Shift Name";
            this.Column5.Name = "Column5";
            this.Column5.ReadOnly = true;
            this.Column5.Width = 120;
            // 
            // Column6
            // 
            this.Column6.HeaderText = "Start Time";
            this.Column6.Name = "Column6";
            this.Column6.ReadOnly = true;
            // 
            // Column8
            // 
            this.Column8.HeaderText = "End Time";
            this.Column8.Name = "Column8";
            this.Column8.ReadOnly = true;
            // 
            // Column3
            // 
            dataGridViewCellStyle2.Format = "F2";
            this.Column3.DefaultCellStyle = dataGridViewCellStyle2;
            this.Column3.HeaderText = "Estimation Hrs";
            this.Column3.Name = "Column3";
            this.Column3.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.Column3.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.Automatic;
            this.Column3.Width = 125;
            // 
            // dateTimePicker1
            // 
            this.dateTimePicker1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.dateTimePicker1.Location = new System.Drawing.Point(582, 7);
            this.dateTimePicker1.Name = "dateTimePicker1";
            this.dateTimePicker1.Size = new System.Drawing.Size(20, 21);
            this.dateTimePicker1.TabIndex = 8;
            this.dateTimePicker1.ValueChanged += new System.EventHandler(this.dateTimePicker1_ValueChanged);
            this.dateTimePicker1.Validated += new System.EventHandler(this.dateTimePicker1_Validated);
            // 
            // TxtTDate
            // 
            this.TxtTDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtTDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtTDate.Location = new System.Drawing.Point(510, 7);
            this.TxtTDate.Name = "TxtTDate";
            this.TxtTDate.Size = new System.Drawing.Size(92, 21);
            this.TxtTDate.TabIndex = 7;
            this.TxtTDate.Tag = "D Date";
            this.TxtTDate.TextChanged += new System.EventHandler(this.TxtTDate_TextChanged);
            this.TxtTDate.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtTDate_KeyPress);
            // 
            // LblDate
            // 
            this.LblDate.AutoSize = true;
            this.LblDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblDate.Location = new System.Drawing.Point(466, 10);
            this.LblDate.Name = "LblDate";
            this.LblDate.Size = new System.Drawing.Size(39, 15);
            this.LblDate.TabIndex = 6;
            this.LblDate.Text = "Date :";
            // 
            // TxtTransNo
            // 
            this.TxtTransNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtTransNo.Enabled = false;
            this.TxtTransNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtTransNo.Location = new System.Drawing.Point(109, 7);
            this.TxtTransNo.Name = "TxtTransNo";
            this.TxtTransNo.Size = new System.Drawing.Size(167, 21);
            this.TxtTransNo.TabIndex = 5;
            this.TxtTransNo.Tag = "S Transaction No";
            this.TxtTransNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtTransNo_KeyDown);
            this.TxtTransNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtTransNo_KeyPress);
            // 
            // LblTranNo
            // 
            this.LblTranNo.AutoSize = true;
            this.LblTranNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblTranNo.Location = new System.Drawing.Point(12, 10);
            this.LblTranNo.Name = "LblTranNo";
            this.LblTranNo.Size = new System.Drawing.Size(96, 15);
            this.LblTranNo.TabIndex = 4;
            this.LblTranNo.Text = "Transaction No :";
            // 
            // Edit
            // 
            this.Edit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.Edit.Controls.Add(this.FlxSOTEstimation);
            this.Edit.Controls.Add(this.button1);
            this.Edit.Controls.Add(this.label4);
            this.Edit.Controls.Add(this.LblEditF1);
            this.Edit.Controls.Add(this.TxtSTranNo);
            this.Edit.Controls.Add(this.GrdType);
            this.Edit.Controls.Add(this.BtnShowAll);
            this.Edit.ForeColor = System.Drawing.SystemColors.ControlText;
            this.Edit.Location = new System.Drawing.Point(4, 24);
            this.Edit.Margin = new System.Windows.Forms.Padding(3, 4, 3, 4);
            this.Edit.Name = "Edit";
            this.Edit.Padding = new System.Windows.Forms.Padding(3, 4, 3, 4);
            this.Edit.Size = new System.Drawing.Size(970, 481);
            this.Edit.TabIndex = 1;
            this.Edit.Text = "Edit";
            // 
            // FlxSOTEstimation
            // 
            this.FlxSOTEstimation.AllowDragging = C1.Win.C1FlexGrid.AllowDraggingEnum.None;
            this.FlxSOTEstimation.AllowEditing = false;
            this.FlxSOTEstimation.AllowFiltering = true;
            this.FlxSOTEstimation.AllowSorting = C1.Win.C1FlexGrid.AllowSortingEnum.MultiColumn;
            this.FlxSOTEstimation.ColumnInfo = resources.GetString("FlxSOTEstimation.ColumnInfo");
            this.FlxSOTEstimation.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FlxSOTEstimation.HighLight = C1.Win.C1FlexGrid.HighLightEnum.Never;
            this.FlxSOTEstimation.IgnoreDiacritics = true;
            this.FlxSOTEstimation.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.None;
            this.FlxSOTEstimation.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlxSOTEstimation.Location = new System.Drawing.Point(99, 43);
            this.FlxSOTEstimation.Name = "FlxSOTEstimation";
            this.FlxSOTEstimation.Rows.Count = 2;
            this.FlxSOTEstimation.Rows.DefaultSize = 20;
            this.FlxSOTEstimation.Size = new System.Drawing.Size(777, 419);
            this.FlxSOTEstimation.SubtotalPosition = C1.Win.C1FlexGrid.SubtotalPositionEnum.BelowData;
            this.FlxSOTEstimation.TabIndex = 95;
            this.FlxSOTEstimation.Tag = "";
            this.FlxSOTEstimation.MouseClick += new System.Windows.Forms.MouseEventHandler(this.FlxSOTEstimation_MouseClick);
            // 
            // button1
            // 
            this.button1.BackColor = System.Drawing.Color.White;
            this.button1.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("button1.BackgroundImage")));
            this.button1.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.button1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.button1.ForeColor = System.Drawing.Color.White;
            this.button1.Location = new System.Drawing.Point(627, 2);
            this.button1.Name = "button1";
            this.button1.Size = new System.Drawing.Size(100, 34);
            this.button1.TabIndex = 62;
            this.button1.Text = "&Refresh";
            this.button1.UseVisualStyleBackColor = false;
            this.button1.Click += new System.EventHandler(this.button1_Click);
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.ForeColor = System.Drawing.SystemColors.ControlText;
            this.label4.Location = new System.Drawing.Point(109, 13);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(96, 15);
            this.label4.TabIndex = 61;
            this.label4.Text = "Transaction No :";
            this.label4.Visible = false;
            // 
            // LblEditF1
            // 
            this.LblEditF1.AutoSize = true;
            this.LblEditF1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblEditF1.ForeColor = System.Drawing.Color.Blue;
            this.LblEditF1.Location = new System.Drawing.Point(328, 14);
            this.LblEditF1.Name = "LblEditF1";
            this.LblEditF1.Size = new System.Drawing.Size(105, 15);
            this.LblEditF1.TabIndex = 60;
            this.LblEditF1.Text = "Press F1 For Help";
            this.LblEditF1.Visible = false;
            // 
            // TxtSTranNo
            // 
            this.TxtSTranNo.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSTranNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSTranNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSTranNo.Location = new System.Drawing.Point(208, 10);
            this.TxtSTranNo.MaxLength = 100;
            this.TxtSTranNo.Name = "TxtSTranNo";
            this.TxtSTranNo.ReadOnly = true;
            this.TxtSTranNo.Size = new System.Drawing.Size(117, 21);
            this.TxtSTranNo.TabIndex = 59;
            this.TxtSTranNo.Tag = "";
            this.TxtSTranNo.Visible = false;
            this.TxtSTranNo.TextChanged += new System.EventHandler(this.TxtSTranNo_TextChanged);
            this.TxtSTranNo.DoubleClick += new System.EventHandler(this.TxtSTranNo_DoubleClick);
            this.TxtSTranNo.Enter += new System.EventHandler(this.TxtSTranNo_Enter);
            this.TxtSTranNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSTranNo_KeyDown);
            this.TxtSTranNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSTranNo_KeyPress);
            this.TxtSTranNo.Leave += new System.EventHandler(this.TxtSTranNo_Leave);
            // 
            // GrdType
            // 
            this.GrdType.BackgroundColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            dataGridViewCellStyle3.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle3.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle3.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle3.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle3.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle3.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdType.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle3;
            this.GrdType.ColumnHeadersHeight = 40;
            this.GrdType.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdType.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.dataGridViewTextBoxColumn1,
            this.Column7,
            this.Column9,
            this.Column10,
            this.GrdEdit,
            this.GrdDelete});
            this.GrdType.GridColor = System.Drawing.Color.Black;
            this.GrdType.Location = new System.Drawing.Point(821, 65);
            this.GrdType.Name = "GrdType";
            this.GrdType.RowHeadersWidth = 70;
            this.GrdType.RowHeadersWidthSizeMode = System.Windows.Forms.DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            this.GrdType.SelectionMode = System.Windows.Forms.DataGridViewSelectionMode.FullRowSelect;
            this.GrdType.Size = new System.Drawing.Size(41, 32);
            this.GrdType.TabIndex = 57;
            this.GrdType.Visible = false;
            this.GrdType.CellContentClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdType_CellContentClick);
            this.GrdType.RowsAdded += new System.Windows.Forms.DataGridViewRowsAddedEventHandler(this.GrdType_RowsAdded);
            this.GrdType.RowsRemoved += new System.Windows.Forms.DataGridViewRowsRemovedEventHandler(this.GrdType_RowsRemoved);
            // 
            // dataGridViewTextBoxColumn1
            // 
            this.dataGridViewTextBoxColumn1.HeaderText = "Transaction No";
            this.dataGridViewTextBoxColumn1.Name = "dataGridViewTextBoxColumn1";
            this.dataGridViewTextBoxColumn1.ReadOnly = true;
            this.dataGridViewTextBoxColumn1.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.dataGridViewTextBoxColumn1.Width = 150;
            // 
            // Column7
            // 
            dataGridViewCellStyle4.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleRight;
            dataGridViewCellStyle4.Format = "F2";
            this.Column7.DefaultCellStyle = dataGridViewCellStyle4;
            this.Column7.HeaderText = "Transaction Date";
            this.Column7.Name = "Column7";
            this.Column7.ReadOnly = true;
            this.Column7.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.Column7.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.Column7.Width = 150;
            // 
            // Column9
            // 
            this.Column9.HeaderText = "Department Code";
            this.Column9.Name = "Column9";
            this.Column9.ReadOnly = true;
            this.Column9.Visible = false;
            // 
            // Column10
            // 
            this.Column10.HeaderText = "Department Name";
            this.Column10.Name = "Column10";
            this.Column10.ReadOnly = true;
            this.Column10.Width = 200;
            // 
            // GrdEdit
            // 
            this.GrdEdit.HeaderText = "Edit";
            this.GrdEdit.Image = ((System.Drawing.Image)(resources.GetObject("GrdEdit.Image")));
            this.GrdEdit.Name = "GrdEdit";
            this.GrdEdit.Width = 60;
            // 
            // GrdDelete
            // 
            this.GrdDelete.HeaderText = "Delete";
            this.GrdDelete.Image = ((System.Drawing.Image)(resources.GetObject("GrdDelete.Image")));
            this.GrdDelete.Name = "GrdDelete";
            this.GrdDelete.Width = 60;
            // 
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.Color.White;
            this.BtnShowAll.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShowAll.BackgroundImage")));
            this.BtnShowAll.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShowAll.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.Location = new System.Drawing.Point(521, 3);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(100, 34);
            this.BtnShowAll.TabIndex = 58;
            this.BtnShowAll.Text = "Show &All";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click);
            // 
            // dataGridViewImageColumn1
            // 
            this.dataGridViewImageColumn1.HeaderText = "Edit";
            this.dataGridViewImageColumn1.Image = ((System.Drawing.Image)(resources.GetObject("dataGridViewImageColumn1.Image")));
            this.dataGridViewImageColumn1.Name = "dataGridViewImageColumn1";
            this.dataGridViewImageColumn1.Width = 60;
            // 
            // dataGridViewImageColumn2
            // 
            this.dataGridViewImageColumn2.HeaderText = "Delete";
            this.dataGridViewImageColumn2.Image = ((System.Drawing.Image)(resources.GetObject("dataGridViewImageColumn2.Image")));
            this.dataGridViewImageColumn2.Name = "dataGridViewImageColumn2";
            this.dataGridViewImageColumn2.Width = 60;
            // 
            // FrmOTEstimation
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(984, 514);
            this.Controls.Add(this.tbCntrlStax);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.Margin = new System.Windows.Forms.Padding(3, 4, 3, 4);
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmOTEstimation";
            this.Text = "OT Estimation";
            this.Activated += new System.EventHandler(this.FrmOTEstimation_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmOTEstimation_FormClosing);
            this.Load += new System.EventHandler(this.FrmOTEstimation_Load);
            this.tbCntrlStax.ResumeLayout(false);
            this.Add.ResumeLayout(false);
            this.Add.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdTDSEstimation)).EndInit();
            this.Edit.ResumeLayout(false);
            this.Edit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxSOTEstimation)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.GrdType)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.TabControl tbCntrlStax;
        private System.Windows.Forms.TabPage Add;
        private System.Windows.Forms.TabPage Edit;
        private System.Windows.Forms.DataGridView GrdTDSEstimation;
        private System.Windows.Forms.DateTimePicker dateTimePicker1;
        private System.Windows.Forms.TextBox TxtTDate;
        private System.Windows.Forms.Label LblDate;
        private System.Windows.Forms.TextBox TxtTransNo;
        private System.Windows.Forms.Label LblTranNo;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.Label LblEditF1;
        private System.Windows.Forms.TextBox TxtSTranNo;
        private System.Windows.Forms.Button BtnShowAll;
        private DataGridViewEx GrdType;
        private System.Windows.Forms.Label lblrow;
        private System.Windows.Forms.Label LblRowInsert;
        private System.Windows.Forms.Label label6;
        private System.Windows.Forms.Label label5;
        private System.Windows.Forms.TextBox TxtCostCenter;
        private System.Windows.Forms.Label LblZone;
        private System.Windows.Forms.DataGridViewImageColumn dataGridViewImageColumn1;
        private System.Windows.Forms.DataGridViewImageColumn dataGridViewImageColumn2;
        private System.Windows.Forms.TextBox TxtDepart;
        private System.Windows.Forms.Label LblDepart;
        private System.Windows.Forms.TextBox TxtShift;
        private System.Windows.Forms.Label LblShift;
        private System.Windows.Forms.TextBox TxtEnd;
        private System.Windows.Forms.Label LblEnd;
        private System.Windows.Forms.TextBox TxtStart;
        private System.Windows.Forms.Label LblStart;
        private System.Windows.Forms.Label LblTotal;
        private System.Windows.Forms.TextBox TxtTotal;
        private System.Windows.Forms.Label LblHp1;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.Label Lblhp;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.Label LblHelp;
        private System.Windows.Forms.Label label7;
        private System.Windows.Forms.Label Lblhp2;
        private System.Windows.Forms.TextBox TxtShiftCode;
        private System.Windows.Forms.TextBox TxtDepartmentCode;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn1;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column7;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column9;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column10;
        private System.Windows.Forms.DataGridViewImageColumn GrdEdit;
        private System.Windows.Forms.DataGridViewImageColumn GrdDelete;
        private DataGridViewEx.DataGridViewUpperCaseTextBoxColumn Column1;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column2;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column4;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column5;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column6;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column8;
        private TimeFormat.TimeFormatColumn Column3;
        private System.Windows.Forms.Button button1;
        private C1.Win.C1FlexGrid.C1FlexGrid FlxSOTEstimation;
    }
}