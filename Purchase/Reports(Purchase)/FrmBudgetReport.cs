using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Xml;
using System.IO;
using C1.C1Excel;
using C1.Win.C1FlexGrid;
using System.Drawing.Printing;
using System.Collections;
using System.Diagnostics;
using System.Data.SqlClient;



namespace SWOT_MFG
{
    public partial class FrmBudgetReport : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String MonthNames = "";
        public FrmBudgetReport()
        {
            InitializeComponent();
        }

        private void TxtDptCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                {
                    Callsearch("Department");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmBudgetReport");
                    FrmV.ShowDialog(this);
                }

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void TxtDptCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (TxtDptCode.Text != "")
                {
                    Callsearch("Department");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmBudgetReport");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    MessageBox.Show("Please Enter Department Code");
                    return;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void TxtDptCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (TxtDptCode.Text != "")
                {
                    Callsearch("Department");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmBudgetReport");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    MessageBox.Show("Please Enter Department Code");
                    return;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }

        }
        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "Department":
                        SW.SWComSearch("select distinct DepartmentCode,Departmentname from Tbl_DepartmentMaster ", "Department", "DepartmentCode", "Departmentname", this, "", "Department Code", "Department name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;


                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }



        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {


                    case "Department":
                        TxtDptCode.Text = FrmView.listvar;
                        TxtDptName.Text = FrmView.ListSubVar;
                        break;
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmBudgetReport_Load(object sender, EventArgs e)
        {
            TxtAccYr.Text = MdlAuto.StrAccYear;



        }

        private void BtnExport_Click(object sender, EventArgs e)
        {

            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";
            if (sfd.ShowDialog() == DialogResult.OK)
            {
                GrdbudgetRpt.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }

        }

        private void Btnrefresh_Click(object sender, EventArgs e)
        {
            GrdbudgetRpt.Rows.Count = 1;
            TxtDptCode.Clear();
            TxtDptName.Clear();
            GrdbudgetRpt.Clear();
        }

        private void btnHome_Click(object sender, EventArgs e)
        {
            GrdbudgetRpt.Rows.Count = 2;
            GrdbudgetRpt.Rows.Fixed = 3;
            GrdbudgetRpt.Cols.Fixed = 3;
            //GrdbudgetRpt.Cols.Fixed = 2;
            //GrdbudgetRpt.WordWrap = true;

            //   GrdbudgetRpt.AllowMerging = AllowMergingEnum.FixedOnly;
            GrdbudgetRpt.AllowDragging = AllowDraggingEnum.Both;
            //  GrdbudgetRpt.AllowFreezing = AllowFreezingEnum.Both;
            GrdbudgetRpt.AllowMerging = AllowMergingEnum.RestrictCols;

            GrdbudgetRpt.AllowMerging = AllowMergingEnum.RestrictCols;
            GrdbudgetRpt.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            GrdbudgetRpt[0, 0] = "";
            GrdbudgetRpt.Cols[0].Width = 80;
            GrdbudgetRpt[0, 1] = "";
            GrdbudgetRpt.Cols[1].Width = 175;
            GrdbudgetRpt[0, 2] = "";
            GrdbudgetRpt.Cols[2].Width = 235;


            GrdbudgetRpt.AllowMerging = AllowMergingEnum.RestrictCols;
            GrdbudgetRpt.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            GrdbudgetRpt[0, 3] = "April";
            GrdbudgetRpt[0, 4] = "April";
            GrdbudgetRpt[0, 5] = "April";
            GrdbudgetRpt[0, 6] = "May";
            GrdbudgetRpt[0, 7] = "May";
            GrdbudgetRpt[0, 8] = "May";
            GrdbudgetRpt[0, 9] = "June";
            GrdbudgetRpt[0, 10] = "June";
            GrdbudgetRpt[0, 11] = "June";
            GrdbudgetRpt[0, 12] = "July";
            GrdbudgetRpt[0, 13] = "July";
            GrdbudgetRpt[0, 14] = "July";
            GrdbudgetRpt[0, 15] = "August";
            GrdbudgetRpt[0, 16] = "August";
            GrdbudgetRpt[0, 17] = "August";
            GrdbudgetRpt[0, 18] = "September";
            GrdbudgetRpt[0, 19] = "September";
            GrdbudgetRpt[0, 20] = "September";
            GrdbudgetRpt[0, 21] = "October";
            GrdbudgetRpt[0, 22] = "October";
            GrdbudgetRpt[0, 23] = "October";
            GrdbudgetRpt[0, 24] = "November";
            GrdbudgetRpt[0, 25] = "November";
            GrdbudgetRpt[0, 26] = "November";
            GrdbudgetRpt[0, 27] = "December";
            GrdbudgetRpt[0, 28] = "December";
            GrdbudgetRpt[0, 29] = "December";
            GrdbudgetRpt[0, 30] = "January";
            GrdbudgetRpt[0, 31] = "January";
            GrdbudgetRpt[0, 32] = "January";
            GrdbudgetRpt[0, 33] = "Feburary";
            GrdbudgetRpt[0, 34] = "Feburary";
            GrdbudgetRpt[0, 35] = "Feburary";
            GrdbudgetRpt[0, 36] = "March";
            GrdbudgetRpt[0, 37] = "March";
            GrdbudgetRpt[0, 38] = "March";
           

            GrdbudgetRpt[1, 0] = "S.No";
            GrdbudgetRpt[1, 1] = "BUDGETCODE";
            GrdbudgetRpt[1, 2] = "BUDGETNAME";

            GrdbudgetRpt[1, 3] = "BUDGETAMOUNT";
            GrdbudgetRpt.Cols[3].Width = 130;
            GrdbudgetRpt[1, 4] = "EXPENSE AMOUNT";
            GrdbudgetRpt.Cols[4].Width = 130;
            GrdbudgetRpt[1, 5] = "BALANCE AMOUNT";
            GrdbudgetRpt.Cols[5].Width = 130;

            GrdbudgetRpt[1, 6] = "BUDGETAMOUNT";
            GrdbudgetRpt.Cols[6].Width = 130;
            GrdbudgetRpt[1, 7] = "EXPENSE AMOUNT";
            GrdbudgetRpt.Cols[7].Width = 130;
            GrdbudgetRpt[1, 8] = "BALANCE AMOUNT";
            GrdbudgetRpt.Cols[7].Width = 130;

            GrdbudgetRpt[1, 9] = "BUDGETAMOUNT";
            GrdbudgetRpt.Cols[9].Width = 130;
            GrdbudgetRpt[1, 10] = "EXPENSE AMOUNT";
            GrdbudgetRpt.Cols[10].Width = 130;
            GrdbudgetRpt[1, 11] = "BALANCE AMOUNT";
            GrdbudgetRpt.Cols[11].Width = 130;

            GrdbudgetRpt[1, 12] = "BUDGETAMOUNT";
            GrdbudgetRpt.Cols[12].Width = 130;
            GrdbudgetRpt[1, 13] = "EXPENSE AMOUNT";
            GrdbudgetRpt.Cols[13].Width = 130;
            GrdbudgetRpt[1, 14] = "BALANCE AMOUNT";
            GrdbudgetRpt.Cols[14].Width = 130;

            GrdbudgetRpt[1, 15] = "BUDGETAMOUNT";
            GrdbudgetRpt.Cols[15].Width = 130;
            GrdbudgetRpt[1, 16] = "EXPENSE AMOUNT";
            GrdbudgetRpt.Cols[16].Width = 130;
            GrdbudgetRpt[1, 17] = "BALANCE AMOUNT";
            GrdbudgetRpt.Cols[17].Width = 130;

            GrdbudgetRpt[1, 18] = "BUDGETAMOUNT";
            GrdbudgetRpt.Cols[18].Width = 130;
            GrdbudgetRpt.Cols[18].Width = 130;
            GrdbudgetRpt[1, 19] = "EXPENSE AMOUNT";
            GrdbudgetRpt.Cols[19].Width = 130;
            GrdbudgetRpt[1, 20] = "BALANCE AMOUNT";
            GrdbudgetRpt.Cols[20].Width = 130;

            GrdbudgetRpt[1, 21] = "BUDGETAMOUNT";
            GrdbudgetRpt.Cols[21].Width = 130;
            GrdbudgetRpt[1, 22] = "EXPENSE AMOUNT";
            GrdbudgetRpt.Cols[22].Width = 130;
            GrdbudgetRpt[1, 23] = "BALANCE AMOUNT";
            GrdbudgetRpt.Cols[23].Width = 130;

            GrdbudgetRpt[1, 24] = "BUDGETAMOUNT";
            GrdbudgetRpt.Cols[24].Width = 130;
            GrdbudgetRpt[1, 25] = "EXPENSE AMOUNT";
            GrdbudgetRpt.Cols[25].Width = 130;
            GrdbudgetRpt[1, 26] = "BALANCE AMOUNT";
            GrdbudgetRpt.Cols[26].Width = 130;

            GrdbudgetRpt[1, 27] = "BUDGETAMOUNT";
            GrdbudgetRpt.Cols[27].Width = 130;
            GrdbudgetRpt[1, 28] = "EXPENSE AMOUNT";
            GrdbudgetRpt.Cols[28].Width = 130;
            GrdbudgetRpt[1, 29] = "BALANCE AMOUNT";
            GrdbudgetRpt.Cols[29].Width = 130;

            GrdbudgetRpt[1, 30] = "BUDGETAMOUNT";
            GrdbudgetRpt.Cols[30].Width = 130;
            GrdbudgetRpt[1, 31] = "EXPENSE AMOUNT";
            GrdbudgetRpt.Cols[31].Width = 130;
            GrdbudgetRpt[1, 32] = "BALANCE AMOUNT";
            GrdbudgetRpt.Cols[32].Width = 130;

            GrdbudgetRpt[1, 33] = "BUDGETAMOUNT";
            GrdbudgetRpt.Cols[33].Width = 130;
            GrdbudgetRpt[1, 34] = "EXPENSE AMOUNT";
            GrdbudgetRpt.Cols[34].Width = 130;
            GrdbudgetRpt[1, 35] = "BALANCE AMOUNT";
            GrdbudgetRpt.Cols[35].Width = 130;

            GrdbudgetRpt[1, 36] = "BUDGETAMOUNT";
            GrdbudgetRpt.Cols[36].Width = 130;
            GrdbudgetRpt[1, 37] = "EXPENSE AMOUNT";
            GrdbudgetRpt.Cols[37].Width = 130;
            GrdbudgetRpt[1, 38] = "BALANCE AMOUNT";
            GrdbudgetRpt.Cols[38].Width = 130;
            GrdbudgetRpt.AllowMerging = AllowMergingEnum.RestrictRows;
            GrdbudgetRpt.Rows[0].AllowMerging = true;
          

            DataTable dt = new DataTable();
            DataTable dt1 = new DataTable();
            DataTable dt2 = new DataTable();
            dt = BL.Bugetrpt(TxtDptCode.Text,"", TxtAccYr.Text, "BudgetCode");
            dt1 = BL.Bugetrpt(TxtDptCode.Text, "", TxtAccYr.Text, "Months");
            dt2 = BL.Bugetrpt(TxtDptCode.Text, "", TxtAccYr.Text, "BtnProcess");
            


            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdbudgetRpt.Rows.Count = GrdbudgetRpt.Rows.Count + 1;
                    GrdbudgetRpt[GrdbudgetRpt.Rows.Count-1, 1] = dt.Rows[i]["BudgetCode"];
                    GrdbudgetRpt[GrdbudgetRpt.Rows.Count - 1, 2] = dt.Rows[i]["AccName"];
    
                        for (int m = 3; m < GrdbudgetRpt.Cols.Count - 3; m++)
                        {
                            if (m % 3 == 0)
                            {
                                MonthNames = Convert.ToString(GrdbudgetRpt[0, m].ToString().Substring(0, 3));
                                var Results = from Row in dt2.AsEnumerable()

                                              where Row.Field<string>("MONTHNAMES") == MonthNames &&
                                              Row.Field<string>("AccCode") == Convert.ToString(GrdbudgetRpt[GrdbudgetRpt.Rows.Count - 1, 1].ToString())
                                              select Row;
                                DataTable Found1 = new DataTable();
                                if (Results.Any())
                                {
                                    Found1 = Results.CopyToDataTable();
                                }
                                if (Found1.Rows.Count > 0)
                                {
                                    GrdbudgetRpt[GrdbudgetRpt.Rows.Count - 1, m] = Found1.Rows[0]["TOTALAMOUNT"].ToString();
                                    GrdbudgetRpt[GrdbudgetRpt.Rows.Count - 1, m + 1] = Found1.Rows[0]["EXPENSEAMOUNT"].ToString();
                                    GrdbudgetRpt[GrdbudgetRpt.Rows.Count - 1, m + 2] = Convert.ToDouble(Found1.Rows[0]["BALANCEAMOUNT"]);
                                }
                            }
                         
                        }

                    

              }
            }
            if (GrdbudgetRpt.Rows.Count != 0)
            {
                for (int y = 0; y < GrdbudgetRpt.Rows.Count - 2; y++)
                {
                    GrdbudgetRpt[y + 2, 0] = "" + Convert.ToString(y + 1) + "";
                }
            }
        }
    }
}
       
    


    


    

    

    



    



    

    

    
