using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;
using System.IO;
using C1.Win.C1FlexGrid;
using System.Drawing.Printing;

namespace SWOT_MFG
{
    public partial class FrmSkillMatrixReport : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult, StrTmpInc, ErrorResult;
        int _intIncNo;
        public FrmSkillMatrixReport()
        {
            InitializeComponent();
        }

        private void FrmSkillMatrixReport_Load(object sender, EventArgs e)
        {

        }
        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "SkillDepartments":
                        SW.SWComSearch("TrainingCallSearch", "SkillDepartments", "SkillDepartments", TxtOpName.Text, TxtSkillCategory.Text, "", "", "", "", "", "", "");
                        break;
                    case "OperationGroupSkill":
                        SW.SWComSearch("TrainingCallSearch", "OperationSkillReport", "OperationGroupSkill", "", "", "", "", "", "", "", "", "");
                        break;
                    case "SkillRpt":
                        SW.SWComSearch("TrainingCallSearch", "SkillRpt", "SkillRpt", TxtOpName.Text, "", "", "", "", "", "", "", "");
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                    case "SkillDepartments":
                        TxtdeptCode.Text = FrmViewNew.listvar;
                        TxtDepartment.Text = FrmViewNew.ListSubVar;
                        break;
                    case "OperationGroupSkill":
                        TxtOperationCode.Text = FrmViewNew.listvar;
                        TxtOpName.Text = FrmViewNew.listvar;
                        //TxtSkillCategory.Text = FrmViewNew.ListSubVar1;
                        break;
                    case "SkillRpt":
                        TxtSkillCategory.Text = FrmViewNew.listvar;
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDepartment_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SkillDepartments");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SkillMatrixRpt");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDepartment_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("SkillDepartments");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SkillMatrixRpt");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDepartment_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("SkillDepartments");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SkillMatrixRpt");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDepartment_Enter(object sender, EventArgs e)
        {
            lbldept.Visible = true;
        }

        private void TxtDepartment_Leave(object sender, EventArgs e)
        {
            lbldept.Visible = false;
        }
        private Image GetImageFromByteArray(byte[] picData)
        {
            if (picData == null)
            {
                return null;
            }
            // is this is an embedded object?  
            int bmData = (picData[0] == 0x15 && picData[1] == 0x1c) ? 78 : 0;
            // load the picture  
            Image img = null;

            try
            {
                System.IO.MemoryStream ms = new System.IO.MemoryStream(picData, bmData, picData.Length - bmData);
                img = Image.FromStream(ms);
            }
            catch
            {
            }
            // return what we got  
            return img;
        }

        private void button2_Click(object sender, EventArgs e)
        {
            if (TxtOpName.Text != "")
            {
                if (CmbMonth.Text != "" && TxtYear.Text != "")
                {
                    DataTable dt = new DataTable();
                    dt = BL.SelectSkillMatrixRpt("Process", TxtOperationCode.Text, TxtSkillCategory.Text, Convert.ToString(CmbMonth.SelectedIndex + 1), TxtYear.Text);
                    //FlexProcess.Rows = 1;
                    //FlexProcess.Rows = 1;
                    //FlexProcess.FixedRows = 1;
                    //FlexProcess.Cols = 1;
                    //FlexProcess.Cols = 3;
                    //FlexProcess.FixedCols = 2;
                    //FlexProcess[0, 0] = "Employee Code";
                    //FlexProcess[0, 1] = "Employee Name";
                    //FlexProcess[0, 2] = "PHOTO";
                    FlexProcess.Rows = 1;
                    FlexProcess.Rows = 2;
                    FlexProcess.FixedRows = 2;
                    FlexProcess.Cols = 1;
                    FlexProcess.Cols = 4;
                    FlexProcess.FixedCols = 2;
                    FlexProcess[0, 0] = "Employee Code";
                    FlexProcess[1, 0] = "Employee Code";
                    FlexProcess[0, 1] = "Employee Name";
                    FlexProcess[1, 1] = "Employee Name";
                    FlexProcess[0, 2] = "EXPERIENCE";
                    FlexProcess[1, 2] = "EXPERIENCE";
                    FlexProcess[0, 3] = "PHOTO";
                    FlexProcess[1, 3] = "PHOTO";


                    FlexProcess.set_ColWidth(0, 100);
                    FlexProcess.set_ColWidth(1, 225);
                    FlexProcess.set_ColWidth(2, 150);
                    FlexProcess.set_ColWidth(3, 65);
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {
                            FlexProcess.Rows += 1;
                            FlexProcess[FlexProcess.Rows - 1, 0] = Convert.ToString(dt.Rows[i]["EmployeeCode"]);
                            FlexProcess[FlexProcess.Rows - 1, 1] = Convert.ToString(dt.Rows[i]["EmployeeName"]);
                            FlexProcess[FlexProcess.Rows - 1, 2] = Convert.ToString(dt.Rows[i]["diffYears"]);

                            if (Convert.ToString(dt.Rows[i]["ImagePath"]) != "")
                            {
                                string ImageLocation = Path.GetDirectoryName(Application.ExecutablePath) + "\\Photos\\" + Convert.ToString(dt.Rows[i]["ImagePath"]);
                                if (File.Exists(ImageLocation))
                                {
                                    this.FlexProcess.SetCellImage(FlexProcess.Rows - 1, 3, Image.FromFile(ImageLocation));
                                    this.FlexProcess.Styles.Normal.ImageAlign = C1.Win.C1FlexGrid.ImageAlignEnum.CenterTop;
                                    this.FlexProcess.Styles.Normal.ImageAlign = C1.Win.C1FlexGrid.ImageAlignEnum.Stretch;
                                }

                            }
                            // FlexProcess.AutoSizeCols();
                        }
                    }
                    DataTable dtSkills = new DataTable();
                    dtSkills = BL.SelectSkillMatrixRpt("Skills", TxtOperationCode.Text, TxtSkillCategory.Text, Convert.ToString(CmbMonth.SelectedIndex + 1), TxtYear.Text);
                    if (dtSkills.Rows.Count > 0)
                    {
                        for (int i = 0; i < dtSkills.Rows.Count; i++)
                        {
                            FlexProcess.Cols += 1;
                            FlexProcess.set_ColWidth(FlexProcess.Cols - 1, 100);
                            FlexProcess[0, FlexProcess.Cols - 1] = Convert.ToString(dtSkills.Rows[i]["SkillCategory"]);
                            FlexProcess[1, FlexProcess.Cols - 1] = Convert.ToString(dtSkills.Rows[i]["Skills"]);
                        }
                        FlexProcess.AllowMerging = AllowMergingEnum.FixedOnly;
                        FlexProcess.AllowEditing = true;
                        FlexProcess.ColumnCollection[0].AllowEditing = false;
                        FlexProcess.ColumnCollection[1].AllowEditing = false;
                        FlexProcess.set_MergeRow(0, true);
                        FlexProcess.set_MergeRow(1, true);
                        FlexProcess.set_MergeCol(0, true);
                        FlexProcess.set_MergeCol(1, true);
                        FlexProcess.set_MergeCol(2, true);
                        FlexProcess.set_MergeCol(3, true);
                        //FlexProcess.AutoSizeCols();
                    }
                    DataTable Filldt = new DataTable();
                    Filldt = BL.SelectSkillMatrixRpt("Employee", TxtOperationCode.Text, TxtSkillCategory.Text, Convert.ToString(CmbMonth.SelectedIndex + 1), TxtYear.Text);
                    if (Filldt.Rows.Count > 0)
                    {
                        for (int j = 2; j < FlexProcess.Rows; j++)
                        {
                            for (int k = 4; k < FlexProcess.Cols; k++)
                            {

                                var Results = from row in Filldt.AsEnumerable()
                                              where ((row.Field<String>("Employee") == Convert.ToString(FlexProcess[j, 0])) &&
                                              (row.Field<string>("Category") == Convert.ToString(FlexProcess[0, k]))
                                                  && (row.Field<String>("Skill") == Convert.ToString(FlexProcess[1, k])))
                                              select row;
                                DataTable found = new DataTable();
                                if (Results.Any())
                                {
                                    found = Results.CopyToDataTable();
                                }
                                if (found.Rows.Count > 0)
                                {
                                    if (Convert.ToString(found.Rows[0]["Rating"]) == "1")
                                    {
                                        string ImageLocation = Path.GetDirectoryName(Application.ExecutablePath) + "\\Skill\\" + Convert.ToString(4) + ".png";
                                        this.FlexProcess.SetCellImage(j, k, Image.FromFile(ImageLocation));
                                        this.FlexProcess.Styles.Normal.ImageAlign = C1.Win.C1FlexGrid.ImageAlignEnum.CenterTop;
                                        this.FlexProcess.Styles.Normal.ImageAlign = C1.Win.C1FlexGrid.ImageAlignEnum.Stretch;
                                    }
                                    else if (Convert.ToString(found.Rows[0]["Rating"]) == "2")
                                    {
                                        string ImageLocation = Path.GetDirectoryName(Application.ExecutablePath) + "\\Skill\\" + Convert.ToString(3) + ".png";
                                        this.FlexProcess.SetCellImage(j, k, Image.FromFile(ImageLocation));
                                        this.FlexProcess.Styles.Normal.ImageAlign = C1.Win.C1FlexGrid.ImageAlignEnum.CenterTop;
                                        this.FlexProcess.Styles.Normal.ImageAlign = C1.Win.C1FlexGrid.ImageAlignEnum.Stretch;
                                    }
                                    else if (Convert.ToString(found.Rows[0]["Rating"]) == "3")
                                    {
                                        string ImageLocation = Path.GetDirectoryName(Application.ExecutablePath) + "\\Skill\\" + Convert.ToString(2) + ".png";
                                        this.FlexProcess.SetCellImage(j, k, Image.FromFile(ImageLocation));
                                        this.FlexProcess.Styles.Normal.ImageAlign = C1.Win.C1FlexGrid.ImageAlignEnum.CenterTop;
                                        this.FlexProcess.Styles.Normal.ImageAlign = C1.Win.C1FlexGrid.ImageAlignEnum.Stretch;
                                    }
                                    else if (Convert.ToString(found.Rows[0]["Rating"]) == "4")
                                    {
                                        string ImageLocation = Path.GetDirectoryName(Application.ExecutablePath) + "\\Skill\\" + Convert.ToString(1) + ".png";
                                        this.FlexProcess.SetCellImage(j, k, Image.FromFile(ImageLocation));
                                        this.FlexProcess.Styles.Normal.ImageAlign = C1.Win.C1FlexGrid.ImageAlignEnum.CenterTop;
                                        this.FlexProcess.Styles.Normal.ImageAlign = C1.Win.C1FlexGrid.ImageAlignEnum.Stretch;
                                    }
                                    else
                                    {
                                        string ImageLocation = Path.GetDirectoryName(Application.ExecutablePath) + "\\Skill\\" + Convert.ToString(5) + ".png";
                                        this.FlexProcess.SetCellImage(j, k, Image.FromFile(ImageLocation));
                                        this.FlexProcess.Styles.Normal.ImageAlign = C1.Win.C1FlexGrid.ImageAlignEnum.CenterTop;
                                        this.FlexProcess.Styles.Normal.ImageAlign = C1.Win.C1FlexGrid.ImageAlignEnum.Stretch;
                                    }
                                    //FlexProcess[j, k] = Convert.ToString(found.Rows[0]["Rating"]);
                                }
                            }
                        }
                    }
                    FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 0, 2, FlexProcess.Rows - 1, 2, true);
                }
                else
                {
                    MessageBox.Show("Month and Year should not be empty", SW.strCompanyName);
                    CmbMonth.Focus();
                }
            }
            else
            {
                MessageBox.Show("Operation should not be empty", SW.strCompanyName);
                TxtOpName.Focus();
            }
        }
                            

        private void BtnExcelExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xlsx)|*.xlsx";
            if (sfd.ShowDialog() == DialogResult.OK)
            {
                FlexProcess.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void BtnPrint_Click(object sender, EventArgs e)
        {
            //PrintDocument pd = FlexProcess.PrintParameters.PrintDocument;
            //pd.DefaultPageSettings.Landscape = true;
            //Margins m = pd.DefaultPageSettings.Margins;
            //m.Left = 25;
            //m.Right = 25;
            //m.Top = 25;
            //m.Bottom = 25;
            //FlexProcess.PrintGrid("Subtotals",
            //    PrintGridFlags.ShowPreviewDialog |
            //    PrintGridFlags.ActualSize);

            PrintDocument pd = FlexProcess.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            System.Drawing.Printing.Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            FlexProcess.PrintGrid("Inventory", PrintGridFlags.ShowPrintDialog);

        }

        private void button1_Click(object sender, EventArgs e)
        {
            SW.SWCntrlsClear(this);
            FlexProcess.Rows = 1;
            FlexProcess.Rows = 2;
        }

        private void TxtOpName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("OperationGroupSkill");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SkillMatrixRpt");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtOpName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("OperationGroupSkill");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SkillMatrixRpt");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtOpName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("OperationGroupSkill");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SkillMatrixRpt");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtOpName_Enter(object sender, EventArgs e)
        {
            lblopHlp.Visible = true;
        }

        private void TxtOpName_Leave(object sender, EventArgs e)
        {
            lblopHlp.Visible = false;
        }

        private void TxtYear_KeyPress(object sender, KeyPressEventArgs e)
        {
            char ch = e.KeyChar;
            if (!Char.IsDigit(ch) && ch != 8)
            {
                e.Handled = true;
            }
        }

        private void TxtSkillCategory_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SkillRpt");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SkillMatrixRpt");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSkillCategory_Enter(object sender, EventArgs e)
        {
            lblskilhlp.Visible = true;
        }

        private void TxtSkillCategory_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("SkillRpt");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SkillMatrixRpt");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSkillCategory_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("SkillRpt");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SkillMatrixRpt");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSkillCategory_Leave(object sender, EventArgs e)
        {
            lblskilhlp.Visible = false;
        }
    }
}
