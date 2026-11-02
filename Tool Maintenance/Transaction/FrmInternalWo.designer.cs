namespace SWOT_MFG
{
    partial class FrmInternalWo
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmInternalWo));
            this.TblInternalWo = new System.Windows.Forms.TabControl();
            this.Add = new System.Windows.Forms.TabPage();
            this.btCancel = new System.Windows.Forms.Button();
            this.label13 = new System.Windows.Forms.Label();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.label12 = new System.Windows.Forms.Label();
            this.label11 = new System.Windows.Forms.Label();
            this.label10 = new System.Windows.Forms.Label();
            this.label9 = new System.Windows.Forms.Label();
            this.label8 = new System.Windows.Forms.Label();
            this.label7 = new System.Windows.Forms.Label();
            this.label6 = new System.Windows.Forms.Label();
            this.label5 = new System.Windows.Forms.Label();
            this.label4 = new System.Windows.Forms.Label();
            this.label3 = new System.Windows.Forms.Label();
            this.label2 = new System.Windows.Forms.Label();
            this.TxtUom = new System.Windows.Forms.TextBox();
            this.TxtQty = new System.Windows.Forms.TextBox();
            this.TxtItemName = new System.Windows.Forms.TextBox();
            this.txtItemcode = new System.Windows.Forms.TextBox();
            this.TxtCustName = new System.Windows.Forms.TextBox();
            this.txtCustCode = new System.Windows.Forms.TextBox();
            this.TxtCustDate = new System.Windows.Forms.TextBox();
            this.TxtAccyear = new System.Windows.Forms.TextBox();
            this.TxtWoDate = new System.Windows.Forms.TextBox();
            this.TxtWoNo = new System.Windows.Forms.TextBox();
            this.TxtInternalWoDate = new System.Windows.Forms.TextBox();
            this.TxtInternalWoNo = new System.Windows.Forms.TextBox();
            this.TxtLocationName = new System.Windows.Forms.TextBox();
            this.TxtLocationCode = new System.Windows.Forms.TextBox();
            this.TxtCustOrderNo = new System.Windows.Forms.TextBox();
            this.label1 = new System.Windows.Forms.Label();
            this.Edit = new System.Windows.Forms.TabPage();
            this.button1 = new System.Windows.Forms.Button();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.TxtELocationName = new System.Windows.Forms.TextBox();
            this.TxtELocationCode = new System.Windows.Forms.TextBox();
            this.label15 = new System.Windows.Forms.Label();
            this.GrdServiceMaster = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.TxtSinternalWono = new System.Windows.Forms.TextBox();
            this.label14 = new System.Windows.Forms.Label();
            this.TblInternalWo.SuspendLayout();
            this.Add.SuspendLayout();
            this.Edit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdServiceMaster)).BeginInit();
            this.SuspendLayout();
            // 
            // TblInternalWo
            // 
            this.TblInternalWo.Controls.Add(this.Add);
            this.TblInternalWo.Controls.Add(this.Edit);
            this.TblInternalWo.Location = new System.Drawing.Point(1, 2);
            this.TblInternalWo.Name = "TblInternalWo";
            this.TblInternalWo.SelectedIndex = 0;
            this.TblInternalWo.Size = new System.Drawing.Size(782, 354);
            this.TblInternalWo.TabIndex = 0;
            this.TblInternalWo.SelectedIndexChanged += new System.EventHandler(this.TblInternalWo_SelectedIndexChanged);
            // 
            // Add
            // 
            this.Add.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.Add.Controls.Add(this.btCancel);
            this.Add.Controls.Add(this.label13);
            this.Add.Controls.Add(this.BtnSubmit);
            this.Add.Controls.Add(this.label12);
            this.Add.Controls.Add(this.label11);
            this.Add.Controls.Add(this.label10);
            this.Add.Controls.Add(this.label9);
            this.Add.Controls.Add(this.label8);
            this.Add.Controls.Add(this.label7);
            this.Add.Controls.Add(this.label6);
            this.Add.Controls.Add(this.label5);
            this.Add.Controls.Add(this.label4);
            this.Add.Controls.Add(this.label3);
            this.Add.Controls.Add(this.label2);
            this.Add.Controls.Add(this.TxtUom);
            this.Add.Controls.Add(this.TxtQty);
            this.Add.Controls.Add(this.TxtItemName);
            this.Add.Controls.Add(this.txtItemcode);
            this.Add.Controls.Add(this.TxtCustName);
            this.Add.Controls.Add(this.txtCustCode);
            this.Add.Controls.Add(this.TxtCustDate);
            this.Add.Controls.Add(this.TxtAccyear);
            this.Add.Controls.Add(this.TxtWoDate);
            this.Add.Controls.Add(this.TxtWoNo);
            this.Add.Controls.Add(this.TxtInternalWoDate);
            this.Add.Controls.Add(this.TxtInternalWoNo);
            this.Add.Controls.Add(this.TxtLocationName);
            this.Add.Controls.Add(this.TxtLocationCode);
            this.Add.Controls.Add(this.TxtCustOrderNo);
            this.Add.Controls.Add(this.label1);
            this.Add.Location = new System.Drawing.Point(4, 22);
            this.Add.Name = "Add";
            this.Add.Padding = new System.Windows.Forms.Padding(3);
            this.Add.Size = new System.Drawing.Size(774, 328);
            this.Add.TabIndex = 0;
            this.Add.Text = "Add";
            // 
            // btCancel
            // 
            this.btCancel.BackColor = System.Drawing.Color.White;
            this.btCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("btCancel.BackgroundImage")));
            this.btCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.btCancel.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.btCancel.ForeColor = System.Drawing.Color.White;
            this.btCancel.Location = new System.Drawing.Point(375, 251);
            this.btCancel.Name = "btCancel";
            this.btCancel.Size = new System.Drawing.Size(100, 34);
            this.btCancel.TabIndex = 3;
            this.btCancel.Text = "&Cancel";
            this.btCancel.UseVisualStyleBackColor = false;
            this.btCancel.Click += new System.EventHandler(this.btCancel_Click);
            // 
            // label13
            // 
            this.label13.AutoSize = true;
            this.label13.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label13.Location = new System.Drawing.Point(463, 220);
            this.label13.Name = "label13";
            this.label13.Size = new System.Drawing.Size(41, 15);
            this.label13.TabIndex = 50;
            this.label13.Text = "UOM :";
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.White;
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(273, 250);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(100, 34);
            this.BtnSubmit.TabIndex = 2;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // label12
            // 
            this.label12.AutoSize = true;
            this.label12.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label12.Location = new System.Drawing.Point(444, 167);
            this.label12.Name = "label12";
            this.label12.Size = new System.Drawing.Size(71, 15);
            this.label12.TabIndex = 49;
            this.label12.Text = "Item Name :";
            // 
            // label11
            // 
            this.label11.AutoSize = true;
            this.label11.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label11.Location = new System.Drawing.Point(416, 138);
            this.label11.Name = "label11";
            this.label11.Size = new System.Drawing.Size(99, 15);
            this.label11.TabIndex = 48;
            this.label11.Text = "Customer Name :";
            // 
            // label10
            // 
            this.label10.AutoSize = true;
            this.label10.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label10.Location = new System.Drawing.Point(384, 111);
            this.label10.Name = "label10";
            this.label10.Size = new System.Drawing.Size(131, 15);
            this.label10.TabIndex = 47;
            this.label10.Text = "Customer Order Date  :";
            // 
            // label9
            // 
            this.label9.AutoSize = true;
            this.label9.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label9.Location = new System.Drawing.Point(410, 80);
            this.label9.Name = "label9";
            this.label9.Size = new System.Drawing.Size(105, 15);
            this.label9.TabIndex = 46;
            this.label9.Text = "Work Order Date :";
            // 
            // label8
            // 
            this.label8.AutoSize = true;
            this.label8.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label8.Location = new System.Drawing.Point(409, 52);
            this.label8.Name = "label8";
            this.label8.Size = new System.Drawing.Size(106, 15);
            this.label8.TabIndex = 45;
            this.label8.Text = "Internal Wo Date :";
            // 
            // label7
            // 
            this.label7.AutoSize = true;
            this.label7.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label7.Location = new System.Drawing.Point(62, 196);
            this.label7.Name = "label7";
            this.label7.Size = new System.Drawing.Size(60, 15);
            this.label7.TabIndex = 44;
            this.label7.Text = "Quantity :";
            // 
            // label6
            // 
            this.label6.AutoSize = true;
            this.label6.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label6.Location = new System.Drawing.Point(55, 168);
            this.label6.Name = "label6";
            this.label6.Size = new System.Drawing.Size(67, 15);
            this.label6.TabIndex = 43;
            this.label6.Text = "Item Code :";
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label5.Location = new System.Drawing.Point(27, 138);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(95, 15);
            this.label5.TabIndex = 42;
            this.label5.Text = "Customer Code :";
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.Location = new System.Drawing.Point(4, 111);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(118, 15);
            this.label4.TabIndex = 41;
            this.label4.Text = "Customer Order No :";
            this.label4.Click += new System.EventHandler(this.label4_Click);
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.Location = new System.Drawing.Point(27, 80);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(95, 15);
            this.label3.TabIndex = 40;
            this.label3.Text = "Work Order No :";
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.Location = new System.Drawing.Point(26, 49);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(96, 15);
            this.label2.TabIndex = 39;
            this.label2.Text = "Internal Wo No :";
            // 
            // TxtUom
            // 
            this.TxtUom.BackColor = System.Drawing.Color.LightGray;
            this.TxtUom.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtUom.Enabled = false;
            this.TxtUom.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtUom.Location = new System.Drawing.Point(508, 218);
            this.TxtUom.Name = "TxtUom";
            this.TxtUom.ReadOnly = true;
            this.TxtUom.Size = new System.Drawing.Size(112, 23);
            this.TxtUom.TabIndex = 38;
            this.TxtUom.Tag = "";
            // 
            // TxtQty
            // 
            this.TxtQty.BackColor = System.Drawing.Color.White;
            this.TxtQty.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtQty.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtQty.Location = new System.Drawing.Point(128, 194);
            this.TxtQty.Name = "TxtQty";
            this.TxtQty.ReadOnly = true;
            this.TxtQty.Size = new System.Drawing.Size(112, 23);
            this.TxtQty.TabIndex = 37;
            this.TxtQty.Tag = "";
            // 
            // TxtItemName
            // 
            this.TxtItemName.BackColor = System.Drawing.Color.LightGray;
            this.TxtItemName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtItemName.Enabled = false;
            this.TxtItemName.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtItemName.Location = new System.Drawing.Point(519, 165);
            this.TxtItemName.Multiline = true;
            this.TxtItemName.Name = "TxtItemName";
            this.TxtItemName.ReadOnly = true;
            this.TxtItemName.Size = new System.Drawing.Size(246, 46);
            this.TxtItemName.TabIndex = 36;
            this.TxtItemName.Tag = "";
            // 
            // txtItemcode
            // 
            this.txtItemcode.BackColor = System.Drawing.Color.White;
            this.txtItemcode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtItemcode.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtItemcode.Location = new System.Drawing.Point(128, 165);
            this.txtItemcode.Name = "txtItemcode";
            this.txtItemcode.ReadOnly = true;
            this.txtItemcode.Size = new System.Drawing.Size(112, 23);
            this.txtItemcode.TabIndex = 35;
            this.txtItemcode.Tag = "";
            this.txtItemcode.DoubleClick += new System.EventHandler(this.txtItemcode_DoubleClick);
            this.txtItemcode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.txtItemcode_KeyDown);
            this.txtItemcode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.txtItemcode_KeyPress);
            // 
            // TxtCustName
            // 
            this.TxtCustName.BackColor = System.Drawing.Color.LightGray;
            this.TxtCustName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtCustName.Enabled = false;
            this.TxtCustName.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtCustName.Location = new System.Drawing.Point(519, 136);
            this.TxtCustName.Name = "TxtCustName";
            this.TxtCustName.ReadOnly = true;
            this.TxtCustName.Size = new System.Drawing.Size(246, 23);
            this.TxtCustName.TabIndex = 34;
            this.TxtCustName.Tag = "";
            // 
            // txtCustCode
            // 
            this.txtCustCode.BackColor = System.Drawing.Color.LightGray;
            this.txtCustCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtCustCode.Enabled = false;
            this.txtCustCode.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtCustCode.Location = new System.Drawing.Point(128, 136);
            this.txtCustCode.Name = "txtCustCode";
            this.txtCustCode.ReadOnly = true;
            this.txtCustCode.Size = new System.Drawing.Size(112, 23);
            this.txtCustCode.TabIndex = 33;
            this.txtCustCode.Tag = "";
            // 
            // TxtCustDate
            // 
            this.TxtCustDate.BackColor = System.Drawing.Color.LightGray;
            this.TxtCustDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtCustDate.Enabled = false;
            this.TxtCustDate.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtCustDate.Location = new System.Drawing.Point(519, 107);
            this.TxtCustDate.Name = "TxtCustDate";
            this.TxtCustDate.ReadOnly = true;
            this.TxtCustDate.Size = new System.Drawing.Size(101, 23);
            this.TxtCustDate.TabIndex = 32;
            this.TxtCustDate.Tag = "";
            // 
            // TxtAccyear
            // 
            this.TxtAccyear.BackColor = System.Drawing.Color.LightGray;
            this.TxtAccyear.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtAccyear.Enabled = false;
            this.TxtAccyear.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtAccyear.Location = new System.Drawing.Point(226, 49);
            this.TxtAccyear.Name = "TxtAccyear";
            this.TxtAccyear.ReadOnly = true;
            this.TxtAccyear.Size = new System.Drawing.Size(106, 23);
            this.TxtAccyear.TabIndex = 31;
            this.TxtAccyear.Tag = "";
            // 
            // TxtWoDate
            // 
            this.TxtWoDate.BackColor = System.Drawing.Color.LightGray;
            this.TxtWoDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtWoDate.Enabled = false;
            this.TxtWoDate.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtWoDate.Location = new System.Drawing.Point(519, 78);
            this.TxtWoDate.Name = "TxtWoDate";
            this.TxtWoDate.ReadOnly = true;
            this.TxtWoDate.Size = new System.Drawing.Size(101, 23);
            this.TxtWoDate.TabIndex = 30;
            this.TxtWoDate.Tag = "";
            // 
            // TxtWoNo
            // 
            this.TxtWoNo.BackColor = System.Drawing.Color.White;
            this.TxtWoNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtWoNo.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtWoNo.Location = new System.Drawing.Point(128, 78);
            this.TxtWoNo.Name = "TxtWoNo";
            this.TxtWoNo.ReadOnly = true;
            this.TxtWoNo.Size = new System.Drawing.Size(204, 23);
            this.TxtWoNo.TabIndex = 29;
            this.TxtWoNo.Tag = "";
            this.TxtWoNo.DoubleClick += new System.EventHandler(this.TxtWoNo_DoubleClick);
            this.TxtWoNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtWoNo_KeyDown);
            this.TxtWoNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtWoNo_KeyPress);
            // 
            // TxtInternalWoDate
            // 
            this.TxtInternalWoDate.BackColor = System.Drawing.Color.LightGray;
            this.TxtInternalWoDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtInternalWoDate.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtInternalWoDate.Location = new System.Drawing.Point(519, 48);
            this.TxtInternalWoDate.Name = "TxtInternalWoDate";
            this.TxtInternalWoDate.ReadOnly = true;
            this.TxtInternalWoDate.Size = new System.Drawing.Size(101, 23);
            this.TxtInternalWoDate.TabIndex = 28;
            this.TxtInternalWoDate.Tag = "";
            // 
            // TxtInternalWoNo
            // 
            this.TxtInternalWoNo.BackColor = System.Drawing.Color.White;
            this.TxtInternalWoNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtInternalWoNo.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtInternalWoNo.Location = new System.Drawing.Point(128, 49);
            this.TxtInternalWoNo.Name = "TxtInternalWoNo";
            this.TxtInternalWoNo.ReadOnly = true;
            this.TxtInternalWoNo.Size = new System.Drawing.Size(101, 23);
            this.TxtInternalWoNo.TabIndex = 27;
            this.TxtInternalWoNo.Tag = "";
            // 
            // TxtLocationName
            // 
            this.TxtLocationName.BackColor = System.Drawing.Color.LightGray;
            this.TxtLocationName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationName.Enabled = false;
            this.TxtLocationName.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocationName.Location = new System.Drawing.Point(226, 19);
            this.TxtLocationName.Name = "TxtLocationName";
            this.TxtLocationName.ReadOnly = true;
            this.TxtLocationName.Size = new System.Drawing.Size(173, 23);
            this.TxtLocationName.TabIndex = 26;
            this.TxtLocationName.Tag = "";
            // 
            // TxtLocationCode
            // 
            this.TxtLocationCode.BackColor = System.Drawing.Color.White;
            this.TxtLocationCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationCode.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocationCode.Location = new System.Drawing.Point(128, 19);
            this.TxtLocationCode.Name = "TxtLocationCode";
            this.TxtLocationCode.ReadOnly = true;
            this.TxtLocationCode.Size = new System.Drawing.Size(101, 23);
            this.TxtLocationCode.TabIndex = 25;
            this.TxtLocationCode.Tag = "";
            this.TxtLocationCode.DoubleClick += new System.EventHandler(this.TxtTempNo_DoubleClick);
            this.TxtLocationCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtTempNo_KeyDown);
            this.TxtLocationCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtTempNo_KeyPress);
            // 
            // TxtCustOrderNo
            // 
            this.TxtCustOrderNo.BackColor = System.Drawing.Color.LightGray;
            this.TxtCustOrderNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtCustOrderNo.Enabled = false;
            this.TxtCustOrderNo.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtCustOrderNo.Location = new System.Drawing.Point(128, 107);
            this.TxtCustOrderNo.Name = "TxtCustOrderNo";
            this.TxtCustOrderNo.ReadOnly = true;
            this.TxtCustOrderNo.Size = new System.Drawing.Size(204, 23);
            this.TxtCustOrderNo.TabIndex = 23;
            this.TxtCustOrderNo.Tag = "";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(63, 21);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(59, 15);
            this.label1.TabIndex = 24;
            this.label1.Text = "Location :";
            // 
            // Edit
            // 
            this.Edit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.Edit.Controls.Add(this.button1);
            this.Edit.Controls.Add(this.BtnShowAll);
            this.Edit.Controls.Add(this.TxtELocationName);
            this.Edit.Controls.Add(this.TxtELocationCode);
            this.Edit.Controls.Add(this.label15);
            this.Edit.Controls.Add(this.GrdServiceMaster);
            this.Edit.Controls.Add(this.TxtSinternalWono);
            this.Edit.Controls.Add(this.label14);
            this.Edit.Location = new System.Drawing.Point(4, 22);
            this.Edit.Name = "Edit";
            this.Edit.Padding = new System.Windows.Forms.Padding(3);
            this.Edit.Size = new System.Drawing.Size(774, 328);
            this.Edit.TabIndex = 1;
            this.Edit.Text = "Edit";
            // 
            // button1
            // 
            this.button1.BackColor = System.Drawing.Color.White;
            this.button1.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("button1.BackgroundImage")));
            this.button1.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.button1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.button1.ForeColor = System.Drawing.Color.White;
            this.button1.Location = new System.Drawing.Point(537, 51);
            this.button1.Name = "button1";
            this.button1.Size = new System.Drawing.Size(75, 30);
            this.button1.TabIndex = 11118;
            this.button1.Text = "&Get";
            this.button1.UseVisualStyleBackColor = false;
            this.button1.Click += new System.EventHandler(this.button1_Click);
            // 
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.Color.White;
            this.BtnShowAll.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShowAll.BackgroundImage")));
            this.BtnShowAll.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShowAll.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.Location = new System.Drawing.Point(618, 51);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(75, 30);
            this.BtnShowAll.TabIndex = 11117;
            this.BtnShowAll.Text = "Show &All";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click_1);
            // 
            // TxtELocationName
            // 
            this.TxtELocationName.BackColor = System.Drawing.Color.White;
            this.TxtELocationName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtELocationName.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtELocationName.Location = new System.Drawing.Point(280, 15);
            this.TxtELocationName.Name = "TxtELocationName";
            this.TxtELocationName.ReadOnly = true;
            this.TxtELocationName.Size = new System.Drawing.Size(211, 23);
            this.TxtELocationName.TabIndex = 11115;
            this.TxtELocationName.Tag = "";
            // 
            // TxtELocationCode
            // 
            this.TxtELocationCode.BackColor = System.Drawing.Color.White;
            this.TxtELocationCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtELocationCode.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtELocationCode.Location = new System.Drawing.Point(141, 15);
            this.TxtELocationCode.Name = "TxtELocationCode";
            this.TxtELocationCode.ReadOnly = true;
            this.TxtELocationCode.Size = new System.Drawing.Size(143, 23);
            this.TxtELocationCode.TabIndex = 11114;
            this.TxtELocationCode.Tag = "";
            this.TxtELocationCode.DoubleClick += new System.EventHandler(this.TxtELocationCode_DoubleClick);
            this.TxtELocationCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtELocationCode_KeyDown);
            this.TxtELocationCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtELocationCode_KeyPress);
            // 
            // label15
            // 
            this.label15.AutoSize = true;
            this.label15.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label15.Location = new System.Drawing.Point(46, 17);
            this.label15.Name = "label15";
            this.label15.Size = new System.Drawing.Size(89, 15);
            this.label15.TabIndex = 11113;
            this.label15.Text = "Location Code :";
            // 
            // GrdServiceMaster
            // 
            this.GrdServiceMaster.AllowResizing = C1.Win.C1FlexGrid.AllowResizingEnum.None;
            this.GrdServiceMaster.ColumnInfo = resources.GetString("GrdServiceMaster.ColumnInfo");
            this.GrdServiceMaster.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.GrdServiceMaster.HighLight = C1.Win.C1FlexGrid.HighLightEnum.Never;
            this.GrdServiceMaster.Location = new System.Drawing.Point(49, 87);
            this.GrdServiceMaster.MinimumSize = new System.Drawing.Size(400, 50);
            this.GrdServiceMaster.Name = "GrdServiceMaster";
            this.GrdServiceMaster.Rows.Count = 2;
            this.GrdServiceMaster.Rows.DefaultSize = 20;
            this.GrdServiceMaster.ScrollOptions = C1.Win.C1FlexGrid.ScrollFlags.ScrollByRowColumn;
            this.GrdServiceMaster.ShowCursor = true;
            this.GrdServiceMaster.Size = new System.Drawing.Size(644, 218);
            this.GrdServiceMaster.StyleInfo = resources.GetString("GrdServiceMaster.StyleInfo");
            this.GrdServiceMaster.TabIndex = 11112;
            this.GrdServiceMaster.TabStop = false;
            this.GrdServiceMaster.Click += new System.EventHandler(this.GrdServiceMaster_Click);
            // 
            // TxtSinternalWono
            // 
            this.TxtSinternalWono.BackColor = System.Drawing.Color.White;
            this.TxtSinternalWono.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSinternalWono.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSinternalWono.Location = new System.Drawing.Point(141, 47);
            this.TxtSinternalWono.Name = "TxtSinternalWono";
            this.TxtSinternalWono.ReadOnly = true;
            this.TxtSinternalWono.Size = new System.Drawing.Size(181, 23);
            this.TxtSinternalWono.TabIndex = 41;
            this.TxtSinternalWono.Tag = "";
            this.TxtSinternalWono.TextChanged += new System.EventHandler(this.TxtSinternalWono_TextChanged);
            this.TxtSinternalWono.DragDrop += new System.Windows.Forms.DragEventHandler(this.TxtSinternalWono_DragDrop);
            this.TxtSinternalWono.DoubleClick += new System.EventHandler(this.TxtSinternalWono_DoubleClick);
            this.TxtSinternalWono.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSinternalWono_KeyDown);
            this.TxtSinternalWono.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSinternalWono_KeyPress);
            // 
            // label14
            // 
            this.label14.AutoSize = true;
            this.label14.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label14.Location = new System.Drawing.Point(39, 49);
            this.label14.Name = "label14";
            this.label14.Size = new System.Drawing.Size(96, 15);
            this.label14.TabIndex = 40;
            this.label14.Text = "Internal Wo No :";
            // 
            // FrmInternalWo
            // 
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.None;
            this.ClientSize = new System.Drawing.Size(784, 355);
            this.Controls.Add(this.TblInternalWo);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.Name = "FrmInternalWo";
            this.Text = "Internal Work Order";
            this.Load += new System.EventHandler(this.FrmInternalWo_Load);
            this.TblInternalWo.ResumeLayout(false);
            this.Add.ResumeLayout(false);
            this.Add.PerformLayout();
            this.Edit.ResumeLayout(false);
            this.Edit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdServiceMaster)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.TabControl TblInternalWo;
        private System.Windows.Forms.TabPage Add;
        private System.Windows.Forms.TabPage Edit;
        private System.Windows.Forms.TextBox TxtCustOrderNo;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.TextBox TxtUom;
        private System.Windows.Forms.TextBox TxtQty;
        private System.Windows.Forms.TextBox TxtItemName;
        private System.Windows.Forms.TextBox txtItemcode;
        private System.Windows.Forms.TextBox TxtCustName;
        private System.Windows.Forms.TextBox txtCustCode;
        private System.Windows.Forms.TextBox TxtCustDate;
        private System.Windows.Forms.TextBox TxtAccyear;
        private System.Windows.Forms.TextBox TxtWoDate;
        private System.Windows.Forms.TextBox TxtWoNo;
        private System.Windows.Forms.TextBox TxtInternalWoDate;
        private System.Windows.Forms.TextBox TxtInternalWoNo;
        private System.Windows.Forms.TextBox TxtLocationName;
        private System.Windows.Forms.TextBox TxtLocationCode;
        private System.Windows.Forms.Label label13;
        private System.Windows.Forms.Label label12;
        private System.Windows.Forms.Label label11;
        private System.Windows.Forms.Label label10;
        private System.Windows.Forms.Label label9;
        private System.Windows.Forms.Label label8;
        private System.Windows.Forms.Label label7;
        private System.Windows.Forms.Label label6;
        private System.Windows.Forms.Label label5;
        private System.Windows.Forms.Button btCancel;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.TextBox TxtSinternalWono;
        private System.Windows.Forms.Label label14;
        private C1.Win.C1FlexGrid.C1FlexGrid GrdServiceMaster;
        private System.Windows.Forms.TextBox TxtELocationCode;
        private System.Windows.Forms.Label label15;
        private System.Windows.Forms.TextBox TxtELocationName;
        private System.Windows.Forms.Button BtnShowAll;
        private System.Windows.Forms.Button button1;
    }
}