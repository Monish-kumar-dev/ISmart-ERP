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
     
    public partial class ScheduleAmendmentApproval : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        SqlConnection con;        
        SqlCommand cmd;
        String StrAction, ErrorResult;
        public ScheduleAmendmentApproval(string SchAmendmentNo="")
        {
            InitializeComponent();
              if (!String.IsNullOrEmpty(SchAmendmentNo))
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

        private void ScheduleAmendmentApproval_Load(object sender, EventArgs e)
        {
            SW.SWFormColor(this);
            SW.SWLabelColor(this);
            SW.SWFormColor(this);
            SW.SetFunctionalrights("Marketing", "Schedule Approval");
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");
            GridPurIndApp.Enabled = true;
            CboType.SelectedIndex = 0;
            DisplayWODetails();
            GridPurIndApp.AutoSizeCols();
        }

        private void ScheduleAmendmentApproval_FormClosing(object sender, FormClosingEventArgs e)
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
            SW.SetFunctionalrights("Marketing", "Schedule Approval");
            e.Cancel = true;
          //  SW.SWCallSave(this, "EXIT");
            SW.SWFormButtonStatus(this, "Exit");
        }

        private void ScheduleAmendmentApproval_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar == 13)
            {
                SW.SWFormKeyPress(this, e.KeyChar);
            }
            SW.EscapeEvent(this, e);
        }
        private void DisplayWODetails()
        {
            if (CboType.Text == "Select")
            {
                GridPurIndApp.Rows.Count = 1;
                DataTable DT = BL.CustomerScheduleAmendmentselectSche("UnApproveBoth");
                if (DT.Rows.Count > 0)
                {
                    for (int i = 0; i < DT.Rows.Count; i++)
                    {
                        GridPurIndApp.Rows.Add();
                        GridPurIndApp[i + 1, 3] = DT.Rows[i]["SchNo"].ToString();
                        GridPurIndApp[i + 1, 4] = Convert.ToDateTime(DT.Rows[i]["ScheduleDate"]).ToString("dd/MM/yyyy");
                        GridPurIndApp[i + 1, 5] = DT.Rows[i]["WoNo"].ToString();
                        GridPurIndApp[i + 1, 6] = Convert.ToDateTime(DT.Rows[i]["WoDate"]).ToString("dd/MM/yyyy");                            
                        GridPurIndApp[i + 1, 7] = DT.Rows[i]["CustOrderNo"].ToString();
                        //GridPurIndApp[i + 1, 8] = (Convert.ToDateTime(SW.SWGet_Name("CustPoDate", "Tbl_CustPo1Hd", "CustPoNo", DT.Rows[0]["CustOrderNo"].ToString())).ToString("dd/MM/yyyy"));
                        GridPurIndApp[i + 1, 9] = DT.Rows[i]["CustomerCode"].ToString();
                        GridPurIndApp[i + 1, 10] = DT.Rows[i]["CustomerName"].ToString();
                        GridPurIndApp[i + 1, 11] = DT.Rows[i]["Type"].ToString();
                        GridPurIndApp[i + 1, 12] = "Select";
                    }
                    SW.SWRowHeaderNocomp(GridPurIndApp);
                }
            }
            else if (CboType.Text == "Schedule")
            {
                GridPurIndApp.Rows.Count = 1;
                DataTable DT = BL.CustomerScheduleAmendmentselectSche("FillUnApproveSch");
                if (DT.Rows.Count > 0)
                {
                    for (int i = 0; i < DT.Rows.Count; i++)
                    {
                        GridPurIndApp.Rows.Add();
                        GridPurIndApp[i + 1, 3] = DT.Rows[i]["SchNo"].ToString();
                        GridPurIndApp[i + 1, 4] = Convert.ToDateTime(DT.Rows[i]["ScheduleDate"]).ToString("dd/MM/yyyy");
                        GridPurIndApp[i + 1, 5] = DT.Rows[i]["WoNo"].ToString();
                        GridPurIndApp[i + 1, 6] = Convert.ToDateTime(DT.Rows[i]["WoDate"]).ToString("dd/MM/yyyy");                            
                        GridPurIndApp[i + 1, 7] = DT.Rows[i]["CustOrderNo"].ToString();
                        //GridPurIndApp[i + 1, 8] = (Convert.ToDateTime(SW.SWGet_Name("CustPoDate", "Tbl_CustPo1Hd", "CustPoNo", DT.Rows[0]["CustOrderNo"].ToString())).ToString("dd/MM/yyyy"));
                        GridPurIndApp[i + 1, 9] = DT.Rows[i]["CustomerCode"].ToString();
                        GridPurIndApp[i + 1, 10] = DT.Rows[i]["CustomerName"].ToString();
                        GridPurIndApp[i + 1, 11] = DT.Rows[i]["Type"].ToString();
                        GridPurIndApp[i + 1, 12] = "Select";
                    }
                    SW.SWRowHeaderNocomp(GridPurIndApp);
                }
            }
            else
            {
                GridPurIndApp.Rows.Count = 1;
                DataTable DT = BL.CustomerScheduleAmendmentselectSche("FillUnApproveSchAmd");
                if (DT.Rows.Count > 0)
                {
                    for (int i = 0; i < DT.Rows.Count; i++)
                    {
                        GridPurIndApp.Rows.Add();
                        GridPurIndApp[i + 1, 3] = DT.Rows[i]["SchNo"].ToString();
                        GridPurIndApp[i + 1, 4] = (Convert.ToDateTime(DT.Rows[i]["ScheduleDate"]).ToString("dd/MM/yyyy"));
                        //GridPurIndApp[i + 1, 3] = DT.Rows[i]["MonthSchNo"].ToString();
                        //GridPurIndApp[i + 1, 4] = (Convert.ToDateTime(DT.Rows[i]["ScheduleDate"]).ToString("dd/MM/yyyy"));
                        GridPurIndApp[i + 1, 5] = DT.Rows[i]["WoNo"].ToString();
                        GridPurIndApp[i + 1, 6] = (Convert.ToDateTime(DT.Rows[i]["WoDate"]).ToString("dd/MM/yyyy"));
                        GridPurIndApp[i + 1, 7] = DT.Rows[i]["CustOrderNo"].ToString();
                        //GridPurIndApp[i + 1, 8] = (Convert.ToDateTime(DT.Rows[i]["CustPoDate"]).ToString("dd/MM/yyyy"));
                        GridPurIndApp[i + 1, 9] = DT.Rows[i]["CustomerCode"].ToString();
                        GridPurIndApp[i + 1, 10] = DT.Rows[i]["CustomerName"].ToString();
                        GridPurIndApp[i + 1, 11] = DT.Rows[i]["Type"].ToString();
                        GridPurIndApp[i + 1, 12] = "Select";
                    }
                    SW.SWRowHeaderNocomp(GridPurIndApp);
                }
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
                        //if (Convert.ToString(GridPurIndApp[selectedRow, 1]) != "")
                        //{
                            if (GridPurIndApp.ColSel == 12)
                            {
                                String Type = "";
                                Type = Convert.ToString(GridPurIndApp[selectedRow, 11]);
                                if (Type == "Schedule")
                                {
                                    String MonthSchNo = Convert.ToString(GridPurIndApp[selectedRow, 3]);
                                    MonthlySchedule sch = new MonthlySchedule(MonthSchNo);
                                    sch.Dock = DockStyle.None;
                                    sch.Location = new Point(1, 0);
                                    sch.StartPosition = FormStartPosition.CenterParent;
                                    sch.Show();
                                    sch.call();
                                    sch.BringToFront();
                                    DisplayWODetails();
                                    this.Close();
                                }
                                else
                                {
                                    String SchAmendmentNo = Convert.ToString(GridPurIndApp[selectedRow, 3]);
                                    ScheduleAmendment SchAmnd = new ScheduleAmendment(SchAmendmentNo);
                                    SchAmnd.Dock = DockStyle.None;
                                    SchAmnd.Location = new Point(1, 0);
                                    SchAmnd.StartPosition = FormStartPosition.CenterParent;
                                    SchAmnd.Show();
                                    SchAmnd.call();
                                    SchAmnd.BringToFront();
                                    DisplayWODetails();
                                    this.Close();
                                }
                            }
                        //}
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CboType_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                //if (CboType.Text == "Schedule")
                //{
                //    GridPurIndApp.Cols[1].Visible = false;
                //    GridPurIndApp.Cols[2].Visible = false;
                //    DisplayWODetails();
                //}
                //else
                //{
                //    GridPurIndApp.Cols[1].Visible = true;
                //    GridPurIndApp.Cols[2].Visible = true;
                    DisplayWODetails();
                //}
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            GridPurIndApp.Rows.Count = 1;
            DataTable DT = BL.CustomerScheduleAmendmentselectSche("UnApproveBoth");
            if (DT.Rows.Count > 0)
            {
                for (int i = 0; i < DT.Rows.Count; i++)
                {
                    GridPurIndApp.Rows.Add();
                    GridPurIndApp[i + 1, 3] = DT.Rows[i]["SchNo"].ToString();
                    GridPurIndApp[i + 1, 4] = Convert.ToDateTime(DT.Rows[i]["ScheduleDate"]).ToString("dd/MM/yyyy");
                    GridPurIndApp[i + 1, 5] = DT.Rows[i]["WoNo"].ToString();
                    GridPurIndApp[i + 1, 6] = Convert.ToDateTime(DT.Rows[i]["WoDate"]).ToString("dd/MM/yyyy");
                    GridPurIndApp[i + 1, 7] = DT.Rows[i]["CustOrderNo"].ToString();
                    //GridPurIndApp[i + 1, 8] = (Convert.ToDateTime(SW.SWGet_Name("CustPoDate", "Tbl_CustPo1Hd", "CustPoNo", DT.Rows[0]["CustOrderNo"].ToString())).ToString("dd/MM/yyyy"));
                    GridPurIndApp[i + 1, 9] = DT.Rows[i]["CustomerCode"].ToString();
                    GridPurIndApp[i + 1, 10] = DT.Rows[i]["CustomerName"].ToString();
                    GridPurIndApp[i + 1, 11] = DT.Rows[i]["Type"].ToString();
                    GridPurIndApp[i + 1, 12] = "Select";
                }
                SW.SWRowHeaderNocomp(GridPurIndApp);
            }
        }
    }
}
