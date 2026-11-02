using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Globalization;
using System.Data.SqlClient;

namespace SWOT_MFG
{
    public partial class FrmStockCumRpt : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        
        DataTable dt = new DataTable();
        SqlConnection con;
        
       
        public FrmStockCumRpt()
        {
            InitializeComponent();
        }

        private void FrmStockCumRpt_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString(), this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void BtnShow_Click(object sender, EventArgs e)
        {
            try
            {
                string sql = "";
                con = SW.SwotConnection();
                con.Open();
                DataSet DS = new DataSet();
                SqlDataAdapter DA = new SqlDataAdapter();

                sql = "Exec USPS_StockCumRpt '" + MdlAuto.StrAccYear + "','01/12/2013','" + dtpStockDate.Value.ToString("dd/MM/yyyy") + "',''";
                DA = new SqlDataAdapter(sql, con);
                DA.Fill(DS);
                
                if (DS.Tables[0].Rows.Count > 0)
                {
                    
                    FlexStockReport.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                    FlexStockReport.Rows = 0;
                    FlexStockReport.Rows = 4;
                    FlexStockReport.FixedRows = 4;
                    FlexStockReport.Cols = 3;
                    FlexStockReport[2, 0] = "ITEM CODE";
                    FlexStockReport[2, 1] = "ITEM NAME";
                    FlexStockReport[2, 2] = "MODEL";
                    FlexStockReport[3, 0] = "ITEM CODE";
                    FlexStockReport[3, 1] = "ITEM NAME";
                    FlexStockReport[3, 2] = "MODEL";
                    FlexStockReport.set_MergeCol(0, true);
                    FlexStockReport.set_MergeCol(1, true);
                    FlexStockReport.set_MergeCol(2, true);
                    FlexStockReport.set_RowHeight(3, 35); 
                    FlexStockReport.WordWrap = true;
                    for (int i = 0; i <= DS.Tables[1].Rows.Count - 1; i++)
                    {
                        FlexStockReport.Cols = FlexStockReport.Cols + 1;
                        FlexStockReport[2, FlexStockReport.Cols - 1] = DS.Tables[1].Rows[i]["LocationCode"];
                        FlexStockReport[3, FlexStockReport.Cols - 1] = DS.Tables[1].Rows[i]["LocationName"];
                    }
                    FlexStockReport.Cols = FlexStockReport.Cols + 1;

                    FlexStockReport[2, FlexStockReport.Cols - 1] = "TOTAL";
                    FlexStockReport[3, FlexStockReport.Cols - 1] = "TOTAL";

                    for (int i=0; i<=DS.Tables[0].Rows.Count -1;i++)
                    {
                        FlexStockReport.Rows = FlexStockReport.Rows + 1;
                        FlexStockReport[FlexStockReport.Rows - 1, 0] = DS.Tables[0].Rows[i]["ItemCode"];
                        FlexStockReport[FlexStockReport.Rows - 1, 1] = DS.Tables[0].Rows[i]["ItemName"];
                        FlexStockReport[FlexStockReport.Rows - 1, 2] = DS.Tables[0].Rows[i]["Model"];
                    }

                    for (int i = 4; i <= FlexStockReport.Rows - 1; i++)
                    {
                        for (int j = 3; j <= FlexStockReport.Cols - 2; j++)
                        {
                            //if (Convert.ToDouble(DS.Tables[2].Compute("Sum(StkQty)", "ItemCode = '" + FlexStockReport[i, 0] + "' and LocationCode = '" + FlexStockReport[2, j] + "'")) != 0)
                            //{
                            //    FlexStockReport[i, j] = DS.Tables[2].Compute("Sum(StkQty)", "ItemCode = '" + FlexStockReport[i, 0] + "' and LocationCode = '" + FlexStockReport[2, j] + "'");
                            //}        

                            FlexStockReport[i, j] = DS.Tables[2].Compute("Sum(StkQty)", "ItemCode = '" + FlexStockReport[i, 0] + "' and LocationCode = '" + FlexStockReport[2, j] + "'");
                            if (FlexStockReport[i, j].ToString()  == "0")
                            {
                                FlexStockReport[i, j] = "";
                            }
                        }

                        FlexStockReport[i, FlexStockReport.Cols - 1] = FlexStockReport.Aggregate(C1.Win.C1FlexGrid.AggregateEnum.Sum, i, 3, i, FlexStockReport.Cols - 2);
                        if (FlexStockReport[i, FlexStockReport.Cols - 1].ToString() == "0")
                        {
                            FlexStockReport[i, FlexStockReport.Cols - 1] = "";
                        }
                    }
                    
                                        
                    FlexStockReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 0, 0, 0, FlexStockReport.Cols - 1, "CONSOLIDATED STOCK STATEMENT AS ON " + dtpStockDate.Value.ToString("dd/MM/yyyy")  );
                    FlexStockReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 3, FlexStockReport.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                    FlexStockReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 0, 0, 3, FlexStockReport.Cols - 1, true);
                    FlexStockReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 4, FlexStockReport.Cols - 1, FlexStockReport.Rows - 1, FlexStockReport.Cols - 1, true);
                    FlexStockReport.set_MergeRow(0, true);
                    FlexStockReport.set_MergeCol(FlexStockReport.Cols -1, true);
                    FlexStockReport.set_RowHidden(1, true);
                    FlexStockReport.set_ColWidth(1, 300); 
                    //FlexStockReport.WordWrap(  
                }
                
                con.Close();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmStockCumRpt_FormClosed(object sender, FormClosedEventArgs e)
        {

        }

        private void FrmStockCumRpt_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                if (e.CloseReason == CloseReason.TaskManagerClosing)
                {
                    SqlConnection con = SW.SwotConnection();
                    con.Open();
                    SqlCommand cmd = new SqlCommand("Update Tbl_LoginDetails Set LoginStatus=0 Where UserName='" + MdlAuto.StrUserName + "'", con);
                    SqlDataReader TheReader = cmd.ExecuteReader();
                    TheReader.Close();
                    con.Close();
                    Environment.Exit(0);
                }
                e.Cancel = true;
                //BtnCancel_Click("Cancel", e);
                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmStockCumRpt_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Group Master", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Group Master", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp1 == "")
                {
                    MdlAuto.StrDelete = "0";
                }
                else
                {
                    MdlAuto.StrDelete = "1";
                }
                MdlAuto.StrUpate = "1";
                MdlAuto.StrDelete = "1";

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

       

      

      
    }
}
