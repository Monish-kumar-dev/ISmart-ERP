namespace SWOT_MFG
{
    partial class FrmFlowProcessApproval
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmFlowProcessApproval));
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle1 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle10 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle2 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle3 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle4 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle5 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle6 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle7 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle8 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle9 = new System.Windows.Forms.DataGridViewCellStyle();
            this.ChkAppItem = new System.Windows.Forms.CheckBox();
            this.LblMand = new System.Windows.Forms.Label();
            this.GrpBox2 = new System.Windows.Forms.GroupBox();
            this.BtnRefresh = new System.Windows.Forms.Button();
            this.LblHp3 = new System.Windows.Forms.Label();
            this.LblHlp = new System.Windows.Forms.Label();
            this.Lblhp1 = new System.Windows.Forms.Label();
            this.TxtSubGrpName = new System.Windows.Forms.TextBox();
            this.TxtSubGrpCode = new System.Windows.Forms.TextBox();
            this.LblSubGroup = new System.Windows.Forms.Label();
            this.TxtMainGrpName = new System.Windows.Forms.TextBox();
            this.TxtMainGrpCode = new System.Windows.Forms.TextBox();
            this.LblMainGroup = new System.Windows.Forms.Label();
            this.TxtItemName = new System.Windows.Forms.TextBox();
            this.TxtItemCode = new System.Windows.Forms.TextBox();
            this.LblItem = new System.Windows.Forms.Label();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.ChkSlAccQty = new System.Windows.Forms.CheckBox();
            this.GrdFlowProApproval = new SWOT_MFG.DataGridViewEx();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.Column3 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.CustomerPartNo = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.EmployeeName = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.IndentNo = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column2 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.IndentDate = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column1 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Description = new System.Windows.Forms.DataGridViewButtonColumn();
            this.Column6 = new System.Windows.Forms.DataGridViewButtonColumn();
            this.AppUnApp = new System.Windows.Forms.DataGridViewCheckBoxColumn();
            this.Column4 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column5 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Remarks = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.GrpBox2.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdFlowProApproval)).BeginInit();
            this.SuspendLayout();
            // 
            // ChkAppItem
            // 
            this.ChkAppItem.AutoSize = true;
            this.ChkAppItem.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.ChkAppItem.Location = new System.Drawing.Point(1020, 55);
            this.ChkAppItem.Name = "ChkAppItem";
            this.ChkAppItem.Size = new System.Drawing.Size(206, 19);
            this.ChkAppItem.TabIndex = 0;
            this.ChkAppItem.Text = "Approved Flow Process Item";
            this.ChkAppItem.UseVisualStyleBackColor = false;
            this.ChkAppItem.CheckedChanged += new System.EventHandler(this.ChkAppInd_CheckedChanged);
            // 
            // LblMand
            // 
            this.LblMand.AutoSize = true;
            this.LblMand.Font = new System.Drawing.Font("Arial", 9.75F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblMand.ForeColor = System.Drawing.Color.Blue;
            this.LblMand.Location = new System.Drawing.Point(844, 291);
            this.LblMand.Margin = new System.Windows.Forms.Padding(5, 0, 5, 0);
            this.LblMand.Name = "LblMand";
            this.LblMand.Size = new System.Drawing.Size(121, 16);
            this.LblMand.TabIndex = 46;
            this.LblMand.Text = " Mandatory Fields";
            this.LblMand.Visible = false;
            // 
            // GrpBox2
            // 
            this.GrpBox2.Controls.Add(this.BtnRefresh);
            this.GrpBox2.Controls.Add(this.LblHp3);
            this.GrpBox2.Controls.Add(this.LblHlp);
            this.GrpBox2.Controls.Add(this.Lblhp1);
            this.GrpBox2.Controls.Add(this.TxtSubGrpName);
            this.GrpBox2.Controls.Add(this.TxtSubGrpCode);
            this.GrpBox2.Controls.Add(this.LblSubGroup);
            this.GrpBox2.Controls.Add(this.TxtMainGrpName);
            this.GrpBox2.Controls.Add(this.TxtMainGrpCode);
            this.GrpBox2.Controls.Add(this.LblMainGroup);
            this.GrpBox2.Controls.Add(this.TxtItemName);
            this.GrpBox2.Controls.Add(this.TxtItemCode);
            this.GrpBox2.Controls.Add(this.LblItem);
            this.GrpBox2.Controls.Add(this.BtnProcess);
            this.GrpBox2.Controls.Add(this.BtnSubmit);
            this.GrpBox2.Controls.Add(this.ChkSlAccQty);
            this.GrpBox2.Controls.Add(this.GrdFlowProApproval);
            this.GrpBox2.Controls.Add(this.BtnCancel);
            this.GrpBox2.Controls.Add(this.ChkAppItem);
            this.GrpBox2.Location = new System.Drawing.Point(4, -3);
            this.GrpBox2.Name = "GrpBox2";
            this.GrpBox2.Size = new System.Drawing.Size(1273, 552);
            this.GrpBox2.TabIndex = 48;
            this.GrpBox2.TabStop = false;
            this.GrpBox2.Enter += new System.EventHandler(this.GrpBox2_Enter);
            // 
            // BtnRefresh
            // 
            this.BtnRefresh.BackColor = System.Drawing.Color.White;
            this.BtnRefresh.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnRefresh.BackgroundImage")));
            this.BtnRefresh.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnRefresh.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnRefresh.ForeColor = System.Drawing.Color.White;
            this.BtnRefresh.Location = new System.Drawing.Point(705, 41);
            this.BtnRefresh.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.BtnRefresh.Name = "BtnRefresh";
            this.BtnRefresh.Size = new System.Drawing.Size(90, 32);
            this.BtnRefresh.TabIndex = 442;
            this.BtnRefresh.Text = "&Refresh";
            this.BtnRefresh.UseVisualStyleBackColor = false;
            this.BtnRefresh.Click += new System.EventHandler(this.BtnRefresh_Click);
            // 
            // LblHp3
            // 
            this.LblHp3.AutoSize = true;
            this.LblHp3.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.LblHp3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHp3.ForeColor = System.Drawing.Color.Blue;
            this.LblHp3.Location = new System.Drawing.Point(861, 17);
            this.LblHp3.Name = "LblHp3";
            this.LblHp3.Size = new System.Drawing.Size(105, 15);
            this.LblHp3.TabIndex = 441;
            this.LblHp3.Text = "Press F1 For Help";
            // 
            // LblHlp
            // 
            this.LblHlp.AutoSize = true;
            this.LblHlp.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.LblHlp.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHlp.ForeColor = System.Drawing.Color.Blue;
            this.LblHlp.Location = new System.Drawing.Point(382, 43);
            this.LblHlp.Name = "LblHlp";
            this.LblHlp.Size = new System.Drawing.Size(105, 15);
            this.LblHlp.TabIndex = 440;
            this.LblHlp.Text = "Press F1 For Help";
            // 
            // Lblhp1
            // 
            this.Lblhp1.AutoSize = true;
            this.Lblhp1.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.Lblhp1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Lblhp1.ForeColor = System.Drawing.Color.Blue;
            this.Lblhp1.Location = new System.Drawing.Point(382, 17);
            this.Lblhp1.Name = "Lblhp1";
            this.Lblhp1.Size = new System.Drawing.Size(105, 15);
            this.Lblhp1.TabIndex = 439;
            this.Lblhp1.Text = "Press F1 For Help";
            this.Lblhp1.Visible = false;
            // 
            // TxtSubGrpName
            // 
            this.TxtSubGrpName.BackColor = System.Drawing.Color.White;
            this.TxtSubGrpName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSubGrpName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSubGrpName.Location = new System.Drawing.Point(680, 14);
            this.TxtSubGrpName.Name = "TxtSubGrpName";
            this.TxtSubGrpName.ReadOnly = true;
            this.TxtSubGrpName.Size = new System.Drawing.Size(175, 21);
            this.TxtSubGrpName.TabIndex = 437;
            // 
            // TxtSubGrpCode
            // 
            this.TxtSubGrpCode.BackColor = System.Drawing.Color.White;
            this.TxtSubGrpCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSubGrpCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSubGrpCode.Location = new System.Drawing.Point(598, 14);
            this.TxtSubGrpCode.Name = "TxtSubGrpCode";
            this.TxtSubGrpCode.ReadOnly = true;
            this.TxtSubGrpCode.Size = new System.Drawing.Size(83, 21);
            this.TxtSubGrpCode.TabIndex = 436;
            this.TxtSubGrpCode.Tag = "";
            this.TxtSubGrpCode.DoubleClick += new System.EventHandler(this.TxtSubGrpCode_DoubleClick);
            this.TxtSubGrpCode.Enter += new System.EventHandler(this.TxtSubGrpCode_Enter);
            this.TxtSubGrpCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSubGrpCode_KeyDown);
            this.TxtSubGrpCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSubGrpCode_KeyPress);
            this.TxtSubGrpCode.Leave += new System.EventHandler(this.TxtSubGrpCode_Leave);
            // 
            // LblSubGroup
            // 
            this.LblSubGroup.AutoSize = true;
            this.LblSubGroup.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSubGroup.Location = new System.Drawing.Point(491, 16);
            this.LblSubGroup.Name = "LblSubGroup";
            this.LblSubGroup.Size = new System.Drawing.Size(104, 15);
            this.LblSubGroup.TabIndex = 438;
            this.LblSubGroup.Text = "Sub Group Code :";
            // 
            // TxtMainGrpName
            // 
            this.TxtMainGrpName.BackColor = System.Drawing.Color.White;
            this.TxtMainGrpName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtMainGrpName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtMainGrpName.Location = new System.Drawing.Point(201, 41);
            this.TxtMainGrpName.Name = "TxtMainGrpName";
            this.TxtMainGrpName.ReadOnly = true;
            this.TxtMainGrpName.Size = new System.Drawing.Size(175, 21);
            this.TxtMainGrpName.TabIndex = 434;
            // 
            // TxtMainGrpCode
            // 
            this.TxtMainGrpCode.BackColor = System.Drawing.Color.White;
            this.TxtMainGrpCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtMainGrpCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtMainGrpCode.Location = new System.Drawing.Point(119, 41);
            this.TxtMainGrpCode.Name = "TxtMainGrpCode";
            this.TxtMainGrpCode.ReadOnly = true;
            this.TxtMainGrpCode.Size = new System.Drawing.Size(83, 21);
            this.TxtMainGrpCode.TabIndex = 433;
            this.TxtMainGrpCode.Tag = "";
            this.TxtMainGrpCode.DoubleClick += new System.EventHandler(this.TxtMainGrpCode_DoubleClick);
            this.TxtMainGrpCode.Enter += new System.EventHandler(this.TxtMainGrpCode_Enter);
            this.TxtMainGrpCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtMainGrpCode_KeyDown);
            this.TxtMainGrpCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtMainGrpCode_KeyPress);
            this.TxtMainGrpCode.Leave += new System.EventHandler(this.TxtMainGrpCode_Leave);
            // 
            // LblMainGroup
            // 
            this.LblMainGroup.AutoSize = true;
            this.LblMainGroup.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblMainGroup.Location = new System.Drawing.Point(6, 43);
            this.LblMainGroup.Name = "LblMainGroup";
            this.LblMainGroup.Size = new System.Drawing.Size(110, 15);
            this.LblMainGroup.TabIndex = 435;
            this.LblMainGroup.Text = "Main Group Code :";
            // 
            // TxtItemName
            // 
            this.TxtItemName.BackColor = System.Drawing.Color.White;
            this.TxtItemName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtItemName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtItemName.Location = new System.Drawing.Point(201, 14);
            this.TxtItemName.Name = "TxtItemName";
            this.TxtItemName.ReadOnly = true;
            this.TxtItemName.Size = new System.Drawing.Size(175, 21);
            this.TxtItemName.TabIndex = 431;
            // 
            // TxtItemCode
            // 
            this.TxtItemCode.BackColor = System.Drawing.Color.White;
            this.TxtItemCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtItemCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtItemCode.Location = new System.Drawing.Point(119, 14);
            this.TxtItemCode.Name = "TxtItemCode";
            this.TxtItemCode.ReadOnly = true;
            this.TxtItemCode.Size = new System.Drawing.Size(83, 21);
            this.TxtItemCode.TabIndex = 430;
            this.TxtItemCode.Tag = "";
            this.TxtItemCode.DoubleClick += new System.EventHandler(this.TxtItemCode_DoubleClick);
            this.TxtItemCode.Enter += new System.EventHandler(this.TxtItemCode_Enter);
            this.TxtItemCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtItemCode_KeyDown);
            this.TxtItemCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtItemCode_KeyPress);
            this.TxtItemCode.Leave += new System.EventHandler(this.TxtItemCode_Leave);
            // 
            // LblItem
            // 
            this.LblItem.AutoSize = true;
            this.LblItem.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblItem.Location = new System.Drawing.Point(47, 16);
            this.LblItem.Name = "LblItem";
            this.LblItem.Size = new System.Drawing.Size(69, 15);
            this.LblItem.TabIndex = 432;
            this.LblItem.Text = "Item Code :";
            // 
            // BtnProcess
            // 
            this.BtnProcess.BackColor = System.Drawing.Color.White;
            this.BtnProcess.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnProcess.BackgroundImage")));
            this.BtnProcess.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnProcess.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnProcess.ForeColor = System.Drawing.Color.White;
            this.BtnProcess.Location = new System.Drawing.Point(607, 41);
            this.BtnProcess.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(90, 32);
            this.BtnProcess.TabIndex = 372;
            this.BtnProcess.Text = "&Process";
            this.BtnProcess.UseVisualStyleBackColor = false;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.White;
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(534, 519);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(100, 34);
            this.BtnSubmit.TabIndex = 365;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click_1);
            // 
            // ChkSlAccQty
            // 
            this.ChkSlAccQty.AutoSize = true;
            this.ChkSlAccQty.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.ChkSlAccQty.ForeColor = System.Drawing.Color.Black;
            this.ChkSlAccQty.Location = new System.Drawing.Point(915, 55);
            this.ChkSlAccQty.Name = "ChkSlAccQty";
            this.ChkSlAccQty.Size = new System.Drawing.Size(86, 19);
            this.ChkSlAccQty.TabIndex = 364;
            this.ChkSlAccQty.Text = "Select All";
            this.ChkSlAccQty.UseVisualStyleBackColor = true;
            this.ChkSlAccQty.CheckedChanged += new System.EventHandler(this.ChkSlAccQty_CheckedChanged);
            // 
            // GrdFlowProApproval
            // 
            this.GrdFlowProApproval.BackgroundColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            dataGridViewCellStyle1.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle1.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle1.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle1.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle1.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle1.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdFlowProApproval.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle1;
            this.GrdFlowProApproval.ColumnHeadersHeight = 40;
            this.GrdFlowProApproval.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdFlowProApproval.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.Column3,
            this.CustomerPartNo,
            this.EmployeeName,
            this.IndentNo,
            this.Column2,
            this.IndentDate,
            this.Column1,
            this.Description,
            this.Column6,
            this.AppUnApp,
            this.Column4,
            this.Column5,
            this.Remarks});
            this.GrdFlowProApproval.GridColor = System.Drawing.Color.Black;
            this.GrdFlowProApproval.Location = new System.Drawing.Point(9, 80);
            this.GrdFlowProApproval.Name = "GrdFlowProApproval";
            dataGridViewCellStyle10.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle10.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle10.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle10.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle10.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle10.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle10.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdFlowProApproval.RowHeadersDefaultCellStyle = dataGridViewCellStyle10;
            this.GrdFlowProApproval.RowHeadersWidth = 70;
            this.GrdFlowProApproval.Size = new System.Drawing.Size(1254, 433);
            this.GrdFlowProApproval.TabIndex = 1;
            this.GrdFlowProApproval.Tag = "";
            this.GrdFlowProApproval.CellContentClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdFlowProApproval_CellContentClick);
            this.GrdFlowProApproval.RowsAdded += new System.Windows.Forms.DataGridViewRowsAddedEventHandler(this.GrdFlowProApproval_RowsAdded);
            this.GrdFlowProApproval.RowsRemoved += new System.Windows.Forms.DataGridViewRowsRemovedEventHandler(this.GrdFlowProApproval_RowsRemoved);
            this.GrdFlowProApproval.KeyDown += new System.Windows.Forms.KeyEventHandler(this.GrdFlowProApproval_KeyDown);
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(636, 519);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(100, 34);
            this.BtnCancel.TabIndex = 3;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // Column3
            // 
            dataGridViewCellStyle2.BackColor = System.Drawing.Color.LightGray;
            this.Column3.DefaultCellStyle = dataGridViewCellStyle2;
            this.Column3.HeaderText = "Item Code";
            this.Column3.Name = "Column3";
            this.Column3.ReadOnly = true;
            this.Column3.Width = 150;
            // 
            // CustomerPartNo
            // 
            this.CustomerPartNo.HeaderText = "Customer PartNo";
            this.CustomerPartNo.Name = "CustomerPartNo";
            this.CustomerPartNo.Width = 150;
            // 
            // EmployeeName
            // 
            dataGridViewCellStyle3.BackColor = System.Drawing.Color.LightGray;
            this.EmployeeName.DefaultCellStyle = dataGridViewCellStyle3;
            this.EmployeeName.HeaderText = "Item Name";
            this.EmployeeName.Name = "EmployeeName";
            this.EmployeeName.ReadOnly = true;
            this.EmployeeName.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.EmployeeName.Width = 350;
            // 
            // IndentNo
            // 
            dataGridViewCellStyle4.BackColor = System.Drawing.Color.LightGray;
            this.IndentNo.DefaultCellStyle = dataGridViewCellStyle4;
            this.IndentNo.HeaderText = "MainGroup Code";
            this.IndentNo.Name = "IndentNo";
            this.IndentNo.ReadOnly = true;
            this.IndentNo.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.IndentNo.Visible = false;
            this.IndentNo.Width = 150;
            // 
            // Column2
            // 
            dataGridViewCellStyle5.BackColor = System.Drawing.Color.LightGray;
            this.Column2.DefaultCellStyle = dataGridViewCellStyle5;
            this.Column2.HeaderText = "MainGroup";
            this.Column2.Name = "Column2";
            this.Column2.ReadOnly = true;
            this.Column2.Width = 150;
            // 
            // IndentDate
            // 
            this.IndentDate.HeaderText = "SubGroupCode";
            this.IndentDate.Name = "IndentDate";
            this.IndentDate.ReadOnly = true;
            this.IndentDate.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.IndentDate.Visible = false;
            // 
            // Column1
            // 
            dataGridViewCellStyle6.BackColor = System.Drawing.Color.LightGray;
            this.Column1.DefaultCellStyle = dataGridViewCellStyle6;
            this.Column1.HeaderText = "SubGroup";
            this.Column1.Name = "Column1";
            this.Column1.ReadOnly = true;
            this.Column1.Width = 150;
            // 
            // Description
            // 
            dataGridViewCellStyle7.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle7.NullValue = "Report";
            this.Description.DefaultCellStyle = dataGridViewCellStyle7;
            this.Description.HeaderText = "Description";
            this.Description.Name = "Description";
            this.Description.Text = "Report";
            this.Description.Visible = false;
            this.Description.Width = 80;
            // 
            // Column6
            // 
            this.Column6.HeaderText = "View";
            this.Column6.Name = "Column6";
            this.Column6.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.Column6.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.Automatic;
            this.Column6.Text = "Click";
            this.Column6.UseColumnTextForButtonValue = true;
            // 
            // AppUnApp
            // 
            this.AppUnApp.HeaderText = "Approval";
            this.AppUnApp.Name = "AppUnApp";
            this.AppUnApp.Width = 80;
            // 
            // Column4
            // 
            dataGridViewCellStyle8.BackColor = System.Drawing.Color.LightGray;
            this.Column4.DefaultCellStyle = dataGridViewCellStyle8;
            this.Column4.HeaderText = "Revision No";
            this.Column4.Name = "Column4";
            this.Column4.ReadOnly = true;
            this.Column4.Width = 75;
            // 
            // Column5
            // 
            dataGridViewCellStyle9.BackColor = System.Drawing.Color.LightGray;
            this.Column5.DefaultCellStyle = dataGridViewCellStyle9;
            this.Column5.HeaderText = "Reason";
            this.Column5.Name = "Column5";
            this.Column5.ReadOnly = true;
            this.Column5.Width = 200;
            // 
            // Remarks
            // 
            this.Remarks.HeaderText = "Remarks";
            this.Remarks.MaxInputLength = 200;
            this.Remarks.Name = "Remarks";
            this.Remarks.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.Remarks.Width = 200;
            // 
            // FrmFlowProcessApproval
            // 
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.None;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.ClientSize = new System.Drawing.Size(1279, 553);
            this.Controls.Add(this.GrpBox2);
            this.Controls.Add(this.LblMand);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.Margin = new System.Windows.Forms.Padding(4);
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmFlowProcessApproval";
            this.SizeGripStyle = System.Windows.Forms.SizeGripStyle.Show;
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
            this.Text = "Flow Process Approval";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmBOMApproval_FormClosing);
            this.Load += new System.EventHandler(this.FrmBOMApproval_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmBOMApproval_KeyPress);
            this.GrpBox2.ResumeLayout(false);
            this.GrpBox2.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdFlowProApproval)).EndInit();
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        private DataGridViewEx GrdFlowProApproval;
        private System.Windows.Forms.CheckBox ChkAppItem;
        private System.Windows.Forms.Label LblMand;
        private System.Windows.Forms.GroupBox GrpBox2;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.CheckBox ChkSlAccQty;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.TextBox TxtItemName;
        private System.Windows.Forms.TextBox TxtItemCode;
        private System.Windows.Forms.Label LblItem;
        private System.Windows.Forms.TextBox TxtMainGrpName;
        private System.Windows.Forms.TextBox TxtMainGrpCode;
        private System.Windows.Forms.Label LblMainGroup;
        private System.Windows.Forms.TextBox TxtSubGrpName;
        private System.Windows.Forms.TextBox TxtSubGrpCode;
        private System.Windows.Forms.Label LblSubGroup;
        private System.Windows.Forms.Label Lblhp1;
        private System.Windows.Forms.Label LblHlp;
        private System.Windows.Forms.Label LblHp3;
        private System.Windows.Forms.Button BtnRefresh;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column3;
        private System.Windows.Forms.DataGridViewTextBoxColumn CustomerPartNo;
        private System.Windows.Forms.DataGridViewTextBoxColumn EmployeeName;
        private System.Windows.Forms.DataGridViewTextBoxColumn IndentNo;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column2;
        private System.Windows.Forms.DataGridViewTextBoxColumn IndentDate;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column1;
        private System.Windows.Forms.DataGridViewButtonColumn Description;
        private System.Windows.Forms.DataGridViewButtonColumn Column6;
        private System.Windows.Forms.DataGridViewCheckBoxColumn AppUnApp;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column4;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column5;
        private System.Windows.Forms.DataGridViewTextBoxColumn Remarks;
    }
}