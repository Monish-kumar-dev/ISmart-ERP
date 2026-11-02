namespace SWOT_MFG
{
    partial class FrmGraphicalreport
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmGraphicalreport));
            System.Windows.Forms.DataVisualization.Charting.ChartArea chartArea1 = new System.Windows.Forms.DataVisualization.Charting.ChartArea();
            System.Windows.Forms.DataVisualization.Charting.Legend legend1 = new System.Windows.Forms.DataVisualization.Charting.Legend();
            System.Windows.Forms.DataVisualization.Charting.Series series1 = new System.Windows.Forms.DataVisualization.Charting.Series();
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            this.Chk3D = new System.Windows.Forms.CheckBox();
            this.label1 = new System.Windows.Forms.Label();
            this.CmbChartType = new System.Windows.Forms.ComboBox();
            this.label9 = new System.Windows.Forms.Label();
            this.CmbType = new System.Windows.Forms.ComboBox();
            this.button1 = new System.Windows.Forms.Button();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.chart1 = new System.Windows.Forms.DataVisualization.Charting.Chart();
            this.GrdSummary = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.groupBox2.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.chart1)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.GrdSummary)).BeginInit();
            this.SuspendLayout();
            // 
            // groupBox2
            // 
            this.groupBox2.BackColor = System.Drawing.Color.White;
            this.groupBox2.Controls.Add(this.Chk3D);
            this.groupBox2.Controls.Add(this.label1);
            this.groupBox2.Controls.Add(this.CmbChartType);
            this.groupBox2.Controls.Add(this.label9);
            this.groupBox2.Controls.Add(this.CmbType);
            this.groupBox2.Controls.Add(this.button1);
            this.groupBox2.Controls.Add(this.BtnSubmit);
            this.groupBox2.Location = new System.Drawing.Point(1, -5);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(873, 52);
            this.groupBox2.TabIndex = 442;
            this.groupBox2.TabStop = false;
            // 
            // Chk3D
            // 
            this.Chk3D.AutoSize = true;
            this.Chk3D.Location = new System.Drawing.Point(710, 20);
            this.Chk3D.Name = "Chk3D";
            this.Chk3D.Size = new System.Drawing.Size(43, 17);
            this.Chk3D.TabIndex = 6790;
            this.Chk3D.Text = "3D ";
            this.Chk3D.UseVisualStyleBackColor = true;
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.BackColor = System.Drawing.Color.White;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(89, 20);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(71, 15);
            this.label1.TabIndex = 6789;
            this.label1.Text = "Chart Type :";
            // 
            // CmbChartType
            // 
            this.CmbChartType.FormattingEnabled = true;
            this.CmbChartType.Items.AddRange(new object[] {
            "Bar",
            "Column",
            "Line",
            "Pie"});
            this.CmbChartType.Location = new System.Drawing.Point(166, 17);
            this.CmbChartType.Name = "CmbChartType";
            this.CmbChartType.Size = new System.Drawing.Size(132, 21);
            this.CmbChartType.TabIndex = 6788;
            // 
            // label9
            // 
            this.label9.AutoSize = true;
            this.label9.BackColor = System.Drawing.Color.White;
            this.label9.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label9.Location = new System.Drawing.Point(304, 19);
            this.label9.Name = "label9";
            this.label9.Size = new System.Drawing.Size(39, 15);
            this.label9.TabIndex = 6787;
            this.label9.Text = "Type :";
            // 
            // CmbType
            // 
            this.CmbType.FormattingEnabled = true;
            this.CmbType.Items.AddRange(new object[] {
            "Schedule Summary",
            "Schedule Vs Invoice"});
            this.CmbType.Location = new System.Drawing.Point(349, 17);
            this.CmbType.Name = "CmbType";
            this.CmbType.Size = new System.Drawing.Size(132, 21);
            this.CmbType.TabIndex = 6786;
            // 
            // button1
            // 
            this.button1.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.button1.Image = ((System.Drawing.Image)(resources.GetObject("button1.Image")));
            this.button1.ImageAlign = System.Drawing.ContentAlignment.MiddleLeft;
            this.button1.Location = new System.Drawing.Point(590, 14);
            this.button1.Name = "button1";
            this.button1.Size = new System.Drawing.Size(90, 27);
            this.button1.TabIndex = 449;
            this.button1.Text = "&Refresh";
            this.button1.UseVisualStyleBackColor = true;
            this.button1.Click += new System.EventHandler(this.button1_Click);
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnSubmit.Image = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.Image")));
            this.BtnSubmit.ImageAlign = System.Drawing.ContentAlignment.MiddleLeft;
            this.BtnSubmit.Location = new System.Drawing.Point(489, 14);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(90, 27);
            this.BtnSubmit.TabIndex = 446;
            this.BtnSubmit.Text = "&Process";
            this.BtnSubmit.UseVisualStyleBackColor = true;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // chart1
            // 
            this.chart1.BackImageTransparentColor = System.Drawing.Color.Blue;
            chartArea1.AxisX.Title = "Status";
            chartArea1.AxisY.Title = "Employees";
            chartArea1.Name = "ChartArea1";
            this.chart1.ChartAreas.Add(chartArea1);
            legend1.Name = "Legend1";
            this.chart1.Legends.Add(legend1);
            this.chart1.Location = new System.Drawing.Point(11, 53);
            this.chart1.Name = "chart1";
            series1.ChartArea = "ChartArea1";
            series1.Legend = "Legend1";
            series1.Name = "Series1";
            this.chart1.Series.Add(series1);
            this.chart1.Size = new System.Drawing.Size(852, 309);
            this.chart1.TabIndex = 444;
            this.chart1.Text = "chart1";
            // 
            // GrdSummary
            // 
            this.GrdSummary.AllowEditing = false;
            this.GrdSummary.BackColor = System.Drawing.Color.White;
            this.GrdSummary.ColumnInfo = resources.GetString("GrdSummary.ColumnInfo");
            this.GrdSummary.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.GrdSummary.Location = new System.Drawing.Point(8, 368);
            this.GrdSummary.Name = "GrdSummary";
            this.GrdSummary.Rows.Count = 1;
            this.GrdSummary.Rows.DefaultSize = 20;
            this.GrdSummary.Size = new System.Drawing.Size(856, 147);
            this.GrdSummary.StyleInfo = resources.GetString("GrdSummary.StyleInfo");
            this.GrdSummary.SubtotalPosition = C1.Win.C1FlexGrid.SubtotalPositionEnum.BelowData;
            this.GrdSummary.TabIndex = 445;
            // 
            // FrmGraphicalreport
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.White;
            this.ClientSize = new System.Drawing.Size(1159, 520);
            this.Controls.Add(this.groupBox2);
            this.Controls.Add(this.GrdSummary);
            this.Controls.Add(this.chart1);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmGraphicalreport";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
            this.Text = "Graphical ";
            this.Load += new System.EventHandler(this.FrmScheduleSummary_Load);
            this.groupBox2.ResumeLayout(false);
            this.groupBox2.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.chart1)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.GrdSummary)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.GroupBox groupBox2;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Button button1;
        private System.Windows.Forms.Label label9;
        private System.Windows.Forms.ComboBox CmbType;
        private System.Windows.Forms.DataVisualization.Charting.Chart chart1;
        private C1.Win.C1FlexGrid.C1FlexGrid GrdSummary;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.ComboBox CmbChartType;
        private System.Windows.Forms.CheckBox Chk3D;

    }
}