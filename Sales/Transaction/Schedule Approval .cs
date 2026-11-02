using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;

namespace SWOT_MFG
{
    public partial class ScheduleApproval : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        SqlConnection con;        
        SqlCommand cmd;
        String StrAction, ErrorResult;

        public ScheduleApproval(string MonthSchNo="")
        {
            InitializeComponent();
            if (!String.IsNullOrEmpty(MonthSchNo))
            {
            }
 
        }
        private const int WM_NCLBUTTONDBLCLK = 0xA3;
        const int WM_SYSCOMMAND = 0x0112;
        const int SC_MOVE = 0xF010;

        protected override void WndProc(ref Message m)
        {
            if (m.Msg == WM_NCLBUTTONDBLCLK)
            {
                m.Result = IntPtr.Zero;
                return;
            }
            else if (m.Msg == WM_SYSCOMMAND)
            {
                int command = m.WParam.ToInt32() & 0xfff0;
                if (command == SC_MOVE)
                    return;
            }
            base.WndProc(ref m);
        }


        private void FlexTesting_SetupEditor(object sender, C1.Win.C1FlexGrid.RowColEventArgs e)
        {
           
        }

        private void ScheduleApproval_Load(object sender, EventArgs e)
        {
            SW.SWFormColor(this);
            SW.SWLabelColor(this);
            SW.SWFormColor(this);
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");
            GridPurIndApp.Enabled = true;
            DisplayWODetails();
            GridPurIndApp.AutoSizeCols();
            //GrpBox2.Focus();
        }
        public void ChangeRecord(String StrAction)
        {

            String StrFlagtype = "";
            if (StrAction == "Save")
            {
                StrFlagtype = "Insert";
                InsertTable(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertTable(StrFlagtype);
            }

        }
        private void InsertTable(string FlagType)
        {

            int Selectedrow = GridPurIndApp.Row;
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("MonthSchNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("WoNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("CustOrderNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("CustomerCode", typeof(String)));
            //DtData.Columns.Add(new DataColumn("Approval", typeof(String)));
            DtData.Columns.Add(new DataColumn("UserId", typeof(String)));
            DtData.Columns.Add(new DataColumn("EntryDatetime", typeof(String)));
            DtData.Columns.Add(new DataColumn("SINo", typeof(int)));
            for (int i = 0; i < GridPurIndApp.Rows.Count - 1; i++)
            {
                String Approved = Convert.ToString(GridPurIndApp[i + 1, 9]);
                String ChkApproved;
                if (Approved == "True")
                {
                    ChkApproved = "1";
                }
                else
                {
                    ChkApproved = "0";
                }
                if (ChkApproved == "1")
                {
                    DRow = DtData.NewRow();
                    DRow["MonthSchNo"] = Convert.ToString(GridPurIndApp[i + 1, 1]);
                    DRow["WoNo"] = Convert.ToString(GridPurIndApp[i + 1, 3]);
                    DRow["CustOrderNo"] = Convert.ToString(GridPurIndApp[i + 1, 5]);
                    DRow["CustomerCode"] = Convert.ToString(GridPurIndApp[i + 1, 7]);
                    DRow["Remarks"] = Convert.ToString(GridPurIndApp[i + 1, 10]);
                    DRow["UserId"] = MdlAuto.StrUserName;
                    DRow["EntryDatetime"] = SW.SWDateNow().ToString();
                    DRow["SINo"] = Convert.ToInt32(i + 1);
                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;
                }
            }
            DtInsert = BL.MonthlySche(DtAllocate);
            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show(GridPurIndApp[Selectedrow, 1] + "   " + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                GridPurIndApp.Rows.Count = 1;
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                // GridPurIndApp.Rows.Count = 2;            
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }  
        private void DisplayWODetails()
        {

            GridPurIndApp.Rows.Count = 1;
            DataTable DT = BL.SelectMonthlySche("FillUnApproveIndent");
            if (DT.Rows.Count > 0)
            {
                for (int i = 0; i < DT.Rows.Count; i++)
                {
                    GridPurIndApp.Rows.Add();
                    GridPurIndApp[i + 1, 1] = DT.Rows[i]["MonthSchNo"].ToString();
                    GridPurIndApp[i + 1, 2] = (Convert.ToDateTime(SW.SWGet_Name("ScheduleDate", "Tbl_SchMonthHd", "MonthSchNo", DT.Rows[0]["MonthSchNo"].ToString())).ToString("dd/MM/yyyy"));
                    GridPurIndApp[i + 1, 3] = DT.Rows[i]["WoNo"].ToString();
                    GridPurIndApp[i + 1, 4] = (Convert.ToDateTime(SW.SWGet_Name("WoDate", "Tbl_CustPo1Hd", "WoNo", DT.Rows[0]["WoNo"].ToString())).ToString("dd/MM/yyyy"));
                    GridPurIndApp[i + 1, 5] = DT.Rows[i]["CustOrderNo"].ToString();
                    GridPurIndApp[i + 1, 6] = (Convert.ToDateTime(SW.SWGet_Name("CustPoDate", "Tbl_CustPo1Hd", "CustPoNo", DT.Rows[0]["CustOrderNo"].ToString())).ToString("dd/MM/yyyy"));
                    GridPurIndApp[i + 1, 7] = DT.Rows[i]["CustomerCode"].ToString();
                    GridPurIndApp[i + 1, 8] = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", DT.Rows[i]["CustomerCode"].ToString());
                    //GridPurIndApp[i + 1, ] = "Report";
                    GridPurIndApp[i + 1, 9] = "Select";
                }
                SW.SWRowHeaderNocomp(GridPurIndApp);
            }

        }

        private void GridPurIndApp_MouseClick(object sender, MouseEventArgs e)
        {
            try
            {
                if (GridPurIndApp.MouseRow > 0)
                {
                    int selectedRow = GridPurIndApp.Row;
                    if (selectedRow >= 1)
                    {
                        if (Convert.ToString(GridPurIndApp[selectedRow, 1]) != "")
                        {
                            if (GridPurIndApp.ColSel == 9)
                            {
                                String MonthSchNo = Convert.ToString(GridPurIndApp[selectedRow, 1]);
                                MonthlySchedule sch = new MonthlySchedule(MonthSchNo);
                                sch.Dock = DockStyle.None;
                                sch.Location = new Point(1, 0);
                                sch.StartPosition = FormStartPosition.CenterParent;

                                sch.ShowDialog();
                                sch.BringToFront();
                                DisplayWODetails();

                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void ScheduleApproval_FormClosing(object sender, FormClosingEventArgs e)
        {
          //  SW.FormClosing(e);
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
            SW.SWCallSave(this, "EXIT");
            SW.SWFormButtonStatus(this, "Exit");
        }

        private void ScheduleApproval_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar == 13)
            {
                SW.SWFormKeyPress(this, e.KeyChar);
            }
            SW.EscapeEvent(this, e);
        }

        private void btnrefresh_Click(object sender, EventArgs e)
        {
            GridPurIndApp.Rows.Count=1;
        }
     
    }
}
