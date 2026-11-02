namespace SWOT_MFG
{
    partial class FrmProcessCostStdTransport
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
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle1 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle11 = new System.Windows.Forms.DataGridViewCellStyle();
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmProcessCostStdTransport));
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle12 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle13 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle2 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle3 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle4 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle5 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle6 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle7 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle8 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle9 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle10 = new System.Windows.Forms.DataGridViewCellStyle();
            this.tbCntrlStax = new System.Windows.Forms.TabControl();
            this.Add = new System.Windows.Forms.TabPage();
            this.LblGrdHlp = new System.Windows.Forms.Label();
            this.LblInsRow = new System.Windows.Forms.Label();
            this.label8 = new System.Windows.Forms.Label();
            this.label7 = new System.Windows.Forms.Label();
            this.TxtCustname = new System.Windows.Forms.TextBox();
            this.label5 = new System.Windows.Forms.Label();
            this.TxtCustCode = new System.Windows.Forms.TextBox();
            this.label3 = new System.Windows.Forms.Label();
            this.TxtRevNo = new System.Windows.Forms.TextBox();
            this.label2 = new System.Windows.Forms.Label();
            this.GrdTransport = new SWOT_MFG.DataGridViewEx();
            this.TxtRevDate = new System.Windows.Forms.TextBox();
            this.label1 = new System.Windows.Forms.Label();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.Edit = new System.Windows.Forms.TabPage();
            this.label6 = new System.Windows.Forms.Label();
            this.label4 = new System.Windows.Forms.Label();
            this.TxtSTranNo = new System.Windows.Forms.TextBox();
            this.GrdType = new SWOT_MFG.DataGridViewEx();
            this.RevN = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.RevDate = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.CustCode = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.CustName = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.GrdEdit = new System.Windows.Forms.DataGridViewImageColumn();
            this.GrdDelete = new System.Windows.Forms.DataGridViewImageColumn();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.Report = new System.Windows.Forms.TabPage();
            this.GrdRTranCost = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.BtnExport = new System.Windows.Forms.Button();
            this.BtnRefresh = new System.Windows.Forms.Button();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.label9 = new System.Windows.Forms.Label();
            this.label10 = new System.Windows.Forms.Label();
            this.txtRevisionNo = new System.Windows.Forms.TextBox();
            this.dataGridViewImageColumn1 = new System.Windows.Forms.DataGridViewImageColumn();
            this.dataGridViewImageColumn2 = new System.Windows.Forms.DataGridViewImageColumn();
            this.dataGridViewImageColumn3 = new System.Windows.Forms.DataGridViewImageColumn();
            this.dataGridViewImageColumn4 = new System.Windows.Forms.DataGridViewImageColumn();
            this.ProductCode = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.ProductName = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.VehicleType = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.FrightOnwards = new SWOT_MFG.TNumEditDataGridViewColumn();
            this.FrightReturns = new SWOT_MFG.TNumEditDataGridViewColumn();
            this.NoOfCom = new SWOT_MFG.TNumEditDataGridViewColumn();
            this.TranscostOnwards = new SWOT_MFG.TNumEditDataGridViewColumn();
            this.TransCostReturns = new SWOT_MFG.TNumEditDataGridViewColumn();
            this.TranCostTotal = new SWOT_MFG.TNumEditDataGridViewColumn();
            this.HeadingCost = new SWOT_MFG.TNumEditDataGridViewColumn();
            this.TransportCost = new SWOT_MFG.TNumEditDataGridViewColumn();
            this.tbCntrlStax.SuspendLayout();
            this.Add.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdTransport)).BeginInit();
            this.Edit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdType)).BeginInit();
            this.Report.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdRTranCost)).BeginInit();
            this.SuspendLayout();
            // 
            // tbCntrlStax
            // 
            this.tbCntrlStax.Controls.Add(this.Add);
            this.tbCntrlStax.Controls.Add(this.Edit);
            this.tbCntrlStax.Controls.Add(this.Report);
            this.tbCntrlStax.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.tbCntrlStax.Location = new System.Drawing.Point(-2, 1);
            this.tbCntrlStax.Margin = new System.Windows.Forms.Padding(3, 4, 3, 4);
            this.tbCntrlStax.Name = "tbCntrlStax";
            this.tbCntrlStax.SelectedIndex = 0;
            this.tbCntrlStax.Size = new System.Drawing.Size(1058, 357);
            this.tbCntrlStax.TabIndex = 1;
            this.tbCntrlStax.SelectedIndexChanged += new System.EventHandler(this.tbCntrlStax_SelectedIndexChanged);
            // 
            // Add
            // 
            this.Add.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.Add.Controls.Add(this.LblGrdHlp);
            this.Add.Controls.Add(this.LblInsRow);
            this.Add.Controls.Add(this.label8);
            this.Add.Controls.Add(this.label7);
            this.Add.Controls.Add(this.TxtCustname);
            this.Add.Controls.Add(this.label5);
            this.Add.Controls.Add(this.TxtCustCode);
            this.Add.Controls.Add(this.label3);
            this.Add.Controls.Add(this.TxtRevNo);
            this.Add.Controls.Add(this.label2);
            this.Add.Controls.Add(this.GrdTransport);
            this.Add.Controls.Add(this.TxtRevDate);
            this.Add.Controls.Add(this.label1);
            this.Add.Controls.Add(this.BtnSubmit);
            this.Add.Controls.Add(this.BtnCancel);
            this.Add.ForeColor = System.Drawing.SystemColors.ControlText;
            this.Add.Location = new System.Drawing.Point(4, 24);
            this.Add.Margin = new System.Windows.Forms.Padding(3, 4, 3, 4);
            this.Add.Name = "Add";
            this.Add.Padding = new System.Windows.Forms.Padding(3, 4, 3, 4);
            this.Add.Size = new System.Drawing.Size(1050, 329);
            this.Add.TabIndex = 0;
            this.Add.Text = "Add";
            this.Add.Click += new System.EventHandler(this.Add_Click);
            // 
            // LblGrdHlp
            // 
            this.LblGrdHlp.AutoSize = true;
            this.LblGrdHlp.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblGrdHlp.ForeColor = System.Drawing.Color.Blue;
            this.LblGrdHlp.Location = new System.Drawing.Point(449, 66);
            this.LblGrdHlp.Name = "LblGrdHlp";
            this.LblGrdHlp.Size = new System.Drawing.Size(125, 15);
            this.LblGrdHlp.TabIndex = 391;
            this.LblGrdHlp.Text = "Press F2 Delete  Row";
            this.LblGrdHlp.Visible = false;
            // 
            // LblInsRow
            // 
            this.LblInsRow.AutoSize = true;
            this.LblInsRow.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblInsRow.ForeColor = System.Drawing.Color.Blue;
            this.LblInsRow.Location = new System.Drawing.Point(820, 67);
            this.LblInsRow.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblInsRow.Name = "LblInsRow";
            this.LblInsRow.Size = new System.Drawing.Size(133, 15);
            this.LblInsRow.TabIndex = 390;
            this.LblInsRow.Text = "Press F3 To Insert Row";
            this.LblInsRow.Visible = false;
            // 
            // label8
            // 
            this.label8.AutoSize = true;
            this.label8.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label8.ForeColor = System.Drawing.Color.Blue;
            this.label8.Location = new System.Drawing.Point(84, 65);
            this.label8.Name = "label8";
            this.label8.Size = new System.Drawing.Size(105, 15);
            this.label8.TabIndex = 389;
            this.label8.Text = "Press F1 For Help";
            this.label8.Visible = false;
            // 
            // label7
            // 
            this.label7.AutoSize = true;
            this.label7.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label7.ForeColor = System.Drawing.Color.Blue;
            this.label7.Location = new System.Drawing.Point(251, 42);
            this.label7.Name = "label7";
            this.label7.Size = new System.Drawing.Size(105, 15);
            this.label7.TabIndex = 388;
            this.label7.Text = "Press F1 For Help";
            this.label7.Visible = false;
            // 
            // TxtCustname
            // 
            this.TxtCustname.BackColor = System.Drawing.Color.LightGray;
            this.TxtCustname.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtCustname.Enabled = false;
            this.TxtCustname.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtCustname.Location = new System.Drawing.Point(482, 42);
            this.TxtCustname.Name = "TxtCustname";
            this.TxtCustname.ReadOnly = true;
            this.TxtCustname.Size = new System.Drawing.Size(253, 21);
            this.TxtCustname.TabIndex = 387;
            this.TxtCustname.Tag = "";
            this.TxtCustname.TextChanged += new System.EventHandler(this.textBox2_TextChanged);
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label5.Location = new System.Drawing.Point(374, 44);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(103, 15);
            this.label5.TabIndex = 386;
            this.label5.Text = "Customer Name :";
            // 
            // TxtCustCode
            // 
            this.TxtCustCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtCustCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtCustCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtCustCode.Location = new System.Drawing.Point(122, 38);
            this.TxtCustCode.Name = "TxtCustCode";
            this.TxtCustCode.ReadOnly = true;
            this.TxtCustCode.Size = new System.Drawing.Size(123, 21);
            this.TxtCustCode.TabIndex = 385;
            this.TxtCustCode.Tag = "";
            this.TxtCustCode.DoubleClick += new System.EventHandler(this.TxtCustCode_DoubleClick);
            this.TxtCustCode.Enter += new System.EventHandler(this.TxtCustCode_Enter);
            this.TxtCustCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtCustCode_KeyDown);
            this.TxtCustCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtCustCode_KeyPress);
            this.TxtCustCode.Leave += new System.EventHandler(this.TxtCustCode_Leave);
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.Location = new System.Drawing.Point(19, 40);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(98, 15);
            this.label3.TabIndex = 384;
            this.label3.Text = "Customer Code :";
            // 
            // TxtRevNo
            // 
            this.TxtRevNo.BackColor = System.Drawing.Color.LightGray;
            this.TxtRevNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtRevNo.Enabled = false;
            this.TxtRevNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtRevNo.Location = new System.Drawing.Point(122, 10);
            this.TxtRevNo.Name = "TxtRevNo";
            this.TxtRevNo.ReadOnly = true;
            this.TxtRevNo.Size = new System.Drawing.Size(67, 21);
            this.TxtRevNo.TabIndex = 382;
            this.TxtRevNo.Tag = "S RevNo ";
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.Location = new System.Drawing.Point(63, 13);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(53, 15);
            this.label2.TabIndex = 383;
            this.label2.Text = "Rev No :";
            // 
            // GrdTransport
            // 
            this.GrdTransport.BackgroundColor = System.Drawing.Color.White;
            dataGridViewCellStyle1.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle1.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle1.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle1.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle1.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle1.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdTransport.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle1;
            this.GrdTransport.ColumnHeadersHeight = 40;
            this.GrdTransport.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdTransport.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.ProductCode,
            this.ProductName,
            this.VehicleType,
            this.FrightOnwards,
            this.FrightReturns,
            this.NoOfCom,
            this.TranscostOnwards,
            this.TransCostReturns,
            this.TranCostTotal,
            this.HeadingCost,
            this.TransportCost});
            this.GrdTransport.GridColor = System.Drawing.Color.Black;
            this.GrdTransport.Location = new System.Drawing.Point(7, 96);
            this.GrdTransport.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrdTransport.Name = "GrdTransport";
            dataGridViewCellStyle11.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle11.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle11.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle11.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle11.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle11.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle11.WrapMode = System.Windows.Forms.DataGridViewTriState.False;
            this.GrdTransport.RowHeadersDefaultCellStyle = dataGridViewCellStyle11;
            this.GrdTransport.RowHeadersWidth = 70;
            this.GrdTransport.RowHeadersWidthSizeMode = System.Windows.Forms.DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            this.GrdTransport.Size = new System.Drawing.Size(1037, 188);
            this.GrdTransport.TabIndex = 22;
            this.GrdTransport.Tag = "SSSNNNNNNNN";
            this.GrdTransport.CellContentClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdLocation_CellContentClick);
            this.GrdTransport.CellDoubleClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdTransport_CellDoubleClick);
            this.GrdTransport.CellEndEdit += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdTransport_CellEndEdit);
            this.GrdTransport.CellEnter += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdTransport_CellEnter);
            this.GrdTransport.CellLeave += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdTransport_CellLeave);
            this.GrdTransport.RowsAdded += new System.Windows.Forms.DataGridViewRowsAddedEventHandler(this.GrdTransport_RowsAdded);
            this.GrdTransport.RowsRemoved += new System.Windows.Forms.DataGridViewRowsRemovedEventHandler(this.GrdTransport_RowsRemoved);
            this.GrdTransport.KeyDown += new System.Windows.Forms.KeyEventHandler(this.GrdTransport_KeyDown);
            this.GrdTransport.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.GrdTransport_KeyPress);
            // 
            // TxtRevDate
            // 
            this.TxtRevDate.BackColor = System.Drawing.Color.LightGray;
            this.TxtRevDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtRevDate.Enabled = false;
            this.TxtRevDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtRevDate.Location = new System.Drawing.Point(482, 13);
            this.TxtRevDate.Name = "TxtRevDate";
            this.TxtRevDate.ReadOnly = true;
            this.TxtRevDate.Size = new System.Drawing.Size(92, 21);
            this.TxtRevDate.TabIndex = 1;
            this.TxtRevDate.Tag = "";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(414, 16);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(63, 15);
            this.label1.TabIndex = 368;
            this.label1.Text = "Rev Date :";
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.White;
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(449, 289);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(75, 30);
            this.BtnSubmit.TabIndex = 23;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(526, 289);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(75, 30);
            this.BtnCancel.TabIndex = 24;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // Edit
            // 
            this.Edit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.Edit.Controls.Add(this.label6);
            this.Edit.Controls.Add(this.label4);
            this.Edit.Controls.Add(this.TxtSTranNo);
            this.Edit.Controls.Add(this.GrdType);
            this.Edit.Controls.Add(this.BtnShowAll);
            this.Edit.ForeColor = System.Drawing.SystemColors.ControlText;
            this.Edit.Location = new System.Drawing.Point(4, 24);
            this.Edit.Margin = new System.Windows.Forms.Padding(3, 4, 3, 4);
            this.Edit.Name = "Edit";
            this.Edit.Padding = new System.Windows.Forms.Padding(3, 4, 3, 4);
            this.Edit.Size = new System.Drawing.Size(1050, 329);
            this.Edit.TabIndex = 1;
            this.Edit.Text = "Edit";
            // 
            // label6
            // 
            this.label6.AutoSize = true;
            this.label6.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label6.ForeColor = System.Drawing.Color.Blue;
            this.label6.Location = new System.Drawing.Point(426, 22);
            this.label6.Name = "label6";
            this.label6.Size = new System.Drawing.Size(105, 15);
            this.label6.TabIndex = 389;
            this.label6.Text = "Press F1 For Help";
            this.label6.Visible = false;
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.ForeColor = System.Drawing.SystemColors.ControlText;
            this.label4.Location = new System.Drawing.Point(194, 21);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(53, 15);
            this.label4.TabIndex = 61;
            this.label4.Text = "Rev No :";
            // 
            // TxtSTranNo
            // 
            this.TxtSTranNo.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSTranNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSTranNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSTranNo.Location = new System.Drawing.Point(252, 20);
            this.TxtSTranNo.MaxLength = 100;
            this.TxtSTranNo.Name = "TxtSTranNo";
            this.TxtSTranNo.ReadOnly = true;
            this.TxtSTranNo.Size = new System.Drawing.Size(157, 21);
            this.TxtSTranNo.TabIndex = 59;
            this.TxtSTranNo.Tag = "";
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
            dataGridViewCellStyle12.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle12.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle12.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle12.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle12.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle12.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle12.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdType.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle12;
            this.GrdType.ColumnHeadersHeight = 40;
            this.GrdType.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdType.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.RevN,
            this.RevDate,
            this.CustCode,
            this.CustName,
            this.GrdEdit,
            this.GrdDelete});
            this.GrdType.GridColor = System.Drawing.Color.Black;
            this.GrdType.Location = new System.Drawing.Point(129, 56);
            this.GrdType.Name = "GrdType";
            this.GrdType.RowHeadersWidth = 70;
            this.GrdType.RowHeadersWidthSizeMode = System.Windows.Forms.DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            this.GrdType.SelectionMode = System.Windows.Forms.DataGridViewSelectionMode.FullRowSelect;
            this.GrdType.Size = new System.Drawing.Size(725, 240);
            this.GrdType.TabIndex = 57;
            this.GrdType.CellContentClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdType_CellContentClick);
            // 
            // RevN
            // 
            this.RevN.DataPropertyName = "RevNo";
            this.RevN.HeaderText = "Rev No";
            this.RevN.Name = "RevN";
            this.RevN.ReadOnly = true;
            this.RevN.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            // 
            // RevDate
            // 
            this.RevDate.DataPropertyName = "RevDate";
            dataGridViewCellStyle13.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleRight;
            dataGridViewCellStyle13.Format = "F2";
            this.RevDate.DefaultCellStyle = dataGridViewCellStyle13;
            this.RevDate.HeaderText = "Rev Date";
            this.RevDate.Name = "RevDate";
            this.RevDate.ReadOnly = true;
            this.RevDate.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.RevDate.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            // 
            // CustCode
            // 
            this.CustCode.DataPropertyName = "CustCode";
            this.CustCode.HeaderText = "Customer Code";
            this.CustCode.Name = "CustCode";
            this.CustCode.Width = 150;
            // 
            // CustName
            // 
            this.CustName.DataPropertyName = "CustName";
            this.CustName.HeaderText = "Customer Name";
            this.CustName.Name = "CustName";
            this.CustName.Width = 180;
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
            this.BtnShowAll.Location = new System.Drawing.Point(560, 16);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(75, 30);
            this.BtnShowAll.TabIndex = 58;
            this.BtnShowAll.Text = "Sho&w All";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click);
            // 
            // Report
            // 
            this.Report.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.Report.Controls.Add(this.GrdRTranCost);
            this.Report.Controls.Add(this.BtnExport);
            this.Report.Controls.Add(this.BtnRefresh);
            this.Report.Controls.Add(this.BtnProcess);
            this.Report.Controls.Add(this.label9);
            this.Report.Controls.Add(this.label10);
            this.Report.Controls.Add(this.txtRevisionNo);
            this.Report.Location = new System.Drawing.Point(4, 24);
            this.Report.Name = "Report";
            this.Report.Padding = new System.Windows.Forms.Padding(3);
            this.Report.Size = new System.Drawing.Size(1050, 329);
            this.Report.TabIndex = 2;
            this.Report.Text = "Report";
            // 
            // GrdRTranCost
            // 
            this.GrdRTranCost.BackColor = System.Drawing.Color.White;
            this.GrdRTranCost.ColumnInfo = resources.GetString("GrdRTranCost.ColumnInfo");
            this.GrdRTranCost.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrdRTranCost.ForeColor = System.Drawing.Color.Black;
            this.GrdRTranCost.Location = new System.Drawing.Point(9, 65);
            this.GrdRTranCost.Name = "GrdRTranCost";
            this.GrdRTranCost.Rows.Count = 1;
            this.GrdRTranCost.Rows.DefaultSize = 20;
            this.GrdRTranCost.Size = new System.Drawing.Size(1035, 243);
            this.GrdRTranCost.StyleInfo = resources.GetString("GrdRTranCost.StyleInfo");
            this.GrdRTranCost.TabIndex = 269;
            // 
            // BtnExport
            // 
            this.BtnExport.BackColor = System.Drawing.Color.WhiteSmoke;
            this.BtnExport.BackgroundImageLayout = System.Windows.Forms.ImageLayout.None;
            this.BtnExport.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.BtnExport.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnExport.ForeColor = System.Drawing.Color.Black;
            this.BtnExport.Location = new System.Drawing.Point(630, 18);
            this.BtnExport.Margin = new System.Windows.Forms.Padding(4);
            this.BtnExport.Name = "BtnExport";
            this.BtnExport.Size = new System.Drawing.Size(80, 27);
            this.BtnExport.TabIndex = 268;
            this.BtnExport.Text = "&Export";
            this.BtnExport.UseVisualStyleBackColor = false;
            this.BtnExport.Click += new System.EventHandler(this.BtnExport_Click);
            // 
            // BtnRefresh
            // 
            this.BtnRefresh.BackColor = System.Drawing.Color.WhiteSmoke;
            this.BtnRefresh.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnRefresh.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.BtnRefresh.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnRefresh.ForeColor = System.Drawing.Color.Black;
            this.BtnRefresh.Location = new System.Drawing.Point(718, 18);
            this.BtnRefresh.Margin = new System.Windows.Forms.Padding(4);
            this.BtnRefresh.Name = "BtnRefresh";
            this.BtnRefresh.Size = new System.Drawing.Size(80, 27);
            this.BtnRefresh.TabIndex = 267;
            this.BtnRefresh.Text = "&Refresh";
            this.BtnRefresh.UseVisualStyleBackColor = false;
            this.BtnRefresh.Click += new System.EventHandler(this.BtnRefresh_Click);
            // 
            // BtnProcess
            // 
            this.BtnProcess.BackColor = System.Drawing.SystemColors.Control;
            this.BtnProcess.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnProcess.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.BtnProcess.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnProcess.ForeColor = System.Drawing.Color.Black;
            this.BtnProcess.Location = new System.Drawing.Point(538, 18);
            this.BtnProcess.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(85, 27);
            this.BtnProcess.TabIndex = 266;
            this.BtnProcess.Text = "&Process";
            this.BtnProcess.UseVisualStyleBackColor = false;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // label9
            // 
            this.label9.AutoSize = true;
            this.label9.BackColor = System.Drawing.Color.Transparent;
            this.label9.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label9.ForeColor = System.Drawing.Color.Blue;
            this.label9.Location = new System.Drawing.Point(420, 23);
            this.label9.Name = "label9";
            this.label9.Size = new System.Drawing.Size(54, 14);
            this.label9.TabIndex = 265;
            this.label9.Text = "Press F1 ";
            // 
            // label10
            // 
            this.label10.AutoSize = true;
            this.label10.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label10.ForeColor = System.Drawing.SystemColors.ControlText;
            this.label10.Location = new System.Drawing.Point(150, 22);
            this.label10.Name = "label10";
            this.label10.Size = new System.Drawing.Size(78, 14);
            this.label10.TabIndex = 263;
            this.label10.Text = "Revision No :";
            // 
            // txtRevisionNo
            // 
            this.txtRevisionNo.BackColor = System.Drawing.Color.White;
            this.txtRevisionNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtRevisionNo.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtRevisionNo.Location = new System.Drawing.Point(243, 18);
            this.txtRevisionNo.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.txtRevisionNo.MaxLength = 50;
            this.txtRevisionNo.Name = "txtRevisionNo";
            this.txtRevisionNo.Size = new System.Drawing.Size(160, 22);
            this.txtRevisionNo.TabIndex = 264;
            this.txtRevisionNo.DoubleClick += new System.EventHandler(this.txtRevisionNo_DoubleClick);
            this.txtRevisionNo.Enter += new System.EventHandler(this.txtRevisionNo_Enter);
            this.txtRevisionNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.txtRevisionNo_KeyDown);
            this.txtRevisionNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.txtRevisionNo_KeyPress);
            this.txtRevisionNo.Leave += new System.EventHandler(this.txtRevisionNo_Leave);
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
            // dataGridViewImageColumn3
            // 
            this.dataGridViewImageColumn3.HeaderText = "Edit";
            this.dataGridViewImageColumn3.Image = ((System.Drawing.Image)(resources.GetObject("dataGridViewImageColumn3.Image")));
            this.dataGridViewImageColumn3.Name = "dataGridViewImageColumn3";
            this.dataGridViewImageColumn3.Width = 60;
            // 
            // dataGridViewImageColumn4
            // 
            this.dataGridViewImageColumn4.HeaderText = "Delete";
            this.dataGridViewImageColumn4.Image = ((System.Drawing.Image)(resources.GetObject("dataGridViewImageColumn4.Image")));
            this.dataGridViewImageColumn4.Name = "dataGridViewImageColumn4";
            this.dataGridViewImageColumn4.Width = 60;
            // 
            // ProductCode
            // 
            this.ProductCode.HeaderText = "Product No";
            this.ProductCode.Name = "ProductCode";
            // 
            // ProductName
            // 
            dataGridViewCellStyle2.BackColor = System.Drawing.Color.LightGray;
            this.ProductName.DefaultCellStyle = dataGridViewCellStyle2;
            this.ProductName.HeaderText = "Product Name";
            this.ProductName.Name = "ProductName";
            this.ProductName.ReadOnly = true;
            this.ProductName.Width = 150;
            // 
            // VehicleType
            // 
            this.VehicleType.HeaderText = "Vehicle Type";
            this.VehicleType.Name = "VehicleType";
            this.VehicleType.Width = 115;
            // 
            // FrightOnwards
            // 
            this.FrightOnwards.AllowNegative = false;
            this.FrightOnwards.DecimalLength = 2;
            dataGridViewCellStyle3.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleRight;
            dataGridViewCellStyle3.Format = "F2";
            this.FrightOnwards.DefaultCellStyle = dataGridViewCellStyle3;
            this.FrightOnwards.HeaderText = "Freight/TripOnWards";
            this.FrightOnwards.Name = "FrightOnwards";
            this.FrightOnwards.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.FrightOnwards.Width = 150;
            // 
            // FrightReturns
            // 
            this.FrightReturns.AllowNegative = false;
            this.FrightReturns.DecimalLength = 2;
            dataGridViewCellStyle4.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleRight;
            dataGridViewCellStyle4.Format = "F2";
            this.FrightReturns.DefaultCellStyle = dataGridViewCellStyle4;
            this.FrightReturns.HeaderText = "Freight/TripReturns";
            this.FrightReturns.Name = "FrightReturns";
            this.FrightReturns.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.FrightReturns.Width = 150;
            // 
            // NoOfCom
            // 
            this.NoOfCom.AllowNegative = false;
            dataGridViewCellStyle5.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleRight;
            this.NoOfCom.DefaultCellStyle = dataGridViewCellStyle5;
            this.NoOfCom.HeaderText = "NoOfComponent(OnWards)";
            this.NoOfCom.Name = "NoOfCom";
            this.NoOfCom.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.NoOfCom.Width = 200;
            // 
            // TranscostOnwards
            // 
            this.TranscostOnwards.AllowNegative = false;
            this.TranscostOnwards.DecimalLength = 2;
            dataGridViewCellStyle6.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleRight;
            dataGridViewCellStyle6.Format = "F2";
            this.TranscostOnwards.DefaultCellStyle = dataGridViewCellStyle6;
            this.TranscostOnwards.HeaderText = "TransportCost/ComponentOnWards";
            this.TranscostOnwards.Name = "TranscostOnwards";
            this.TranscostOnwards.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.TranscostOnwards.Width = 250;
            // 
            // TransCostReturns
            // 
            this.TransCostReturns.AllowNegative = false;
            this.TransCostReturns.DecimalLength = 2;
            dataGridViewCellStyle7.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleRight;
            dataGridViewCellStyle7.Format = "F2";
            this.TransCostReturns.DefaultCellStyle = dataGridViewCellStyle7;
            this.TransCostReturns.HeaderText = "TransportCost/ComponentReturns";
            this.TransCostReturns.Name = "TransCostReturns";
            this.TransCostReturns.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.TransCostReturns.Width = 250;
            // 
            // TranCostTotal
            // 
            this.TranCostTotal.AllowNegative = false;
            this.TranCostTotal.DecimalLength = 2;
            dataGridViewCellStyle8.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleRight;
            dataGridViewCellStyle8.BackColor = System.Drawing.Color.LightGray;
            dataGridViewCellStyle8.Format = "F2";
            this.TranCostTotal.DefaultCellStyle = dataGridViewCellStyle8;
            this.TranCostTotal.HeaderText = "TransportCost/ComponentTotal";
            this.TranCostTotal.Name = "TranCostTotal";
            this.TranCostTotal.ReadOnly = true;
            this.TranCostTotal.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.TranCostTotal.Width = 250;
            // 
            // HeadingCost
            // 
            this.HeadingCost.AllowNegative = false;
            this.HeadingCost.DecimalLength = 2;
            dataGridViewCellStyle9.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleRight;
            dataGridViewCellStyle9.Format = "F2";
            this.HeadingCost.DefaultCellStyle = dataGridViewCellStyle9;
            this.HeadingCost.HeaderText = "HeadingCost/Comp";
            this.HeadingCost.Name = "HeadingCost";
            this.HeadingCost.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.HeadingCost.Width = 150;
            // 
            // TransportCost
            // 
            this.TransportCost.AllowNegative = false;
            this.TransportCost.DecimalLength = 2;
            dataGridViewCellStyle10.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleRight;
            dataGridViewCellStyle10.BackColor = System.Drawing.Color.LightGray;
            dataGridViewCellStyle10.Format = "F2";
            this.TransportCost.DefaultCellStyle = dataGridViewCellStyle10;
            this.TransportCost.HeaderText = "TransportCost";
            this.TransportCost.Name = "TransportCost";
            this.TransportCost.ReadOnly = true;
            this.TransportCost.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.TransportCost.Width = 110;
            // 
            // FrmProcessCostStdTransport
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.ClientSize = new System.Drawing.Size(1064, 357);
            this.Controls.Add(this.tbCntrlStax);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmProcessCostStdTransport";
            this.Text = "Transport Cost";
            this.Load += new System.EventHandler(this.Process_Cost_Std_Transport_Load);
            this.tbCntrlStax.ResumeLayout(false);
            this.Add.ResumeLayout(false);
            this.Add.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdTransport)).EndInit();
            this.Edit.ResumeLayout(false);
            this.Edit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdType)).EndInit();
            this.Report.ResumeLayout(false);
            this.Report.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdRTranCost)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.DataGridViewImageColumn dataGridViewImageColumn1;
        private System.Windows.Forms.DataGridViewImageColumn dataGridViewImageColumn2;
        private System.Windows.Forms.DataGridViewImageColumn dataGridViewImageColumn3;
        private System.Windows.Forms.DataGridViewImageColumn dataGridViewImageColumn4;
        private System.Windows.Forms.TabControl tbCntrlStax;
        private System.Windows.Forms.TabPage Add;
        private System.Windows.Forms.TextBox TxtRevNo;
        private System.Windows.Forms.Label label2;
        private SWOT_MFG.DataGridViewEx GrdTransport;
        private System.Windows.Forms.TextBox TxtRevDate;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.TabPage Edit;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.TextBox TxtSTranNo;
        private SWOT_MFG.DataGridViewEx GrdType;
        private System.Windows.Forms.Button BtnShowAll;
        private System.Windows.Forms.TextBox TxtCustCode;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.TextBox TxtCustname;
        private System.Windows.Forms.Label label5;
        private System.Windows.Forms.Label label7;
        private System.Windows.Forms.Label label6;
        private System.Windows.Forms.Label label8;
        private System.Windows.Forms.Label LblGrdHlp;
        private System.Windows.Forms.Label LblInsRow;
        private System.Windows.Forms.DataGridViewTextBoxColumn RevN;
        private System.Windows.Forms.DataGridViewTextBoxColumn RevDate;
        private System.Windows.Forms.DataGridViewTextBoxColumn CustCode;
        private System.Windows.Forms.DataGridViewTextBoxColumn CustName;
        private System.Windows.Forms.DataGridViewImageColumn GrdEdit;
        private System.Windows.Forms.DataGridViewImageColumn GrdDelete;
        private System.Windows.Forms.TabPage Report;
        private System.Windows.Forms.Button BtnExport;
        private System.Windows.Forms.Button BtnRefresh;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.Label label9;
        private System.Windows.Forms.Label label10;
        private System.Windows.Forms.TextBox txtRevisionNo;
        private C1.Win.C1FlexGrid.C1FlexGrid GrdRTranCost;
        private System.Windows.Forms.DataGridViewTextBoxColumn ProductCode;
        private System.Windows.Forms.DataGridViewTextBoxColumn ProductName;
        private System.Windows.Forms.DataGridViewTextBoxColumn VehicleType;
        private TNumEditDataGridViewColumn FrightOnwards;
        private TNumEditDataGridViewColumn FrightReturns;
        private TNumEditDataGridViewColumn NoOfCom;
        private TNumEditDataGridViewColumn TranscostOnwards;
        private TNumEditDataGridViewColumn TransCostReturns;
        private TNumEditDataGridViewColumn TranCostTotal;
        private TNumEditDataGridViewColumn HeadingCost;
        private TNumEditDataGridViewColumn TransportCost;
    }
}