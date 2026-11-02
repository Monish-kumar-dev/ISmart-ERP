using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;

namespace SWOT_MFG
{
    public partial class WorkOrderAcceptance : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        public WorkOrderAcceptance(string WoNo = "")
        {
            InitializeComponent();
            if (!String.IsNullOrEmpty(WoNo))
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

        private void WorkOrderAcceptance_Load(object sender, EventArgs e)
        {
            SW.SWFormColor(this);
            SW.SWLabelColor(this);
            SW.SWFormColor(this);
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");
            GridWOApp.Enabled = true;
            DisplayWODetails();
            GrpBox2.Focus();
            GridWOApp.AutoSizeCols();
        }
       

        private void WorkOrderAcceptance_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar == 13)
            {
                SW.SWFormKeyPress(this, e.KeyChar);
            }
            SW.EscapeEvent(this, e);
        }

        private void WorkOrderAcceptance_FormClosing(object sender, FormClosingEventArgs e)
        {
            SW.FormClosing(e);
            e.Cancel = true;
            SW.SWCallSave(this, "EXIT");
            SW.SWFormButtonStatus(this, "Exit");
   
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

            int Selectedrow = GridWOApp.Row;
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();                     
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("WoNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("CustomerCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("Remarks", typeof(String)));
            DtData.Columns.Add(new DataColumn("UserId", typeof(String)));
            DtData.Columns.Add(new DataColumn("EntryDatetime", typeof(String)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));
            for (int i = 0; i < GridWOApp.Rows.Count - 1; i++)
            {
                String Approved = Convert.ToString(GridWOApp[i + 1, 6]);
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
                    DRow["WoNo"] = Convert.ToString(GridWOApp[i + 1, 1]);
                    DRow["CustomerCode"] = Convert.ToString(GridWOApp[i + 1, 3]);
                    DRow["Remarks"] = Convert.ToString(GridWOApp[i + 1, 7]);
                    DRow["UserId"] = MdlAuto.StrUserName;
                    DRow["EntryDatetime"] = SW.SWDateNow().ToString();
                    DRow["SINO"] = Convert.ToInt32(i + 1);
                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;
                }
            }
            DtInsert = BL.PurIndApp(DtAllocate);
            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show(GridWOApp[Selectedrow, 1] + "   " + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                GridWOApp.Rows.Count = 1;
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

        
        private void ChkAppInd_CheckedChanged(object sender, EventArgs e)
        {

            //if (ChkAppInd.Checked == true)
            //{
            //    BtnSubmit.Enabled = false;
            //    DisplayAppDetails();
            //}
            //else
            //{
            //    BtnSubmit.Enabled = true;
            //    DisplayIndentDetails();
            //    BtnEnable();
            //    ChkSlAccQty.Checked = false;
            //}
 
        }

        private void GridWOApp_MouseClick(object sender, MouseEventArgs e)
        {
            try
            {
                if (GridWOApp.MouseRow > 0)
                {
                    int selectedRow = GridWOApp.Row;
                    if (selectedRow >= 1)
                    {
                        if (Convert.ToString(GridWOApp[selectedRow, 1]) != "")
                        {
                            if (GridWOApp.ColSel == 6)
                            {
                                    String WoNo = Convert.ToString(GridWOApp[selectedRow, 1]);
                                    WorkOrder Work = new WorkOrder(WoNo);
                                    Work.Dock = DockStyle.None;
                                    Work.Location = new Point(1, 0);
                                    Work.StartPosition = FormStartPosition.CenterParent;
                                    Work.ShowDialog();
                                    Work.BringToFront();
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
        
        private void DisplayWODetails()
        {

            GridWOApp.Rows.Count = 1;
            DataTable DT = BL.SelectWOApp("FillUnApproveWO");
            if (DT.Rows.Count > 0)
            {
                for (int i = 0; i < DT.Rows.Count; i++)
                {
                    GridWOApp.Rows.Add();
                    GridWOApp[i + 1, 1] = DT.Rows[i]["WoNo"].ToString();
                    GridWOApp[i + 1, 2] = (Convert.ToDateTime(SW.SWGet_Name("WoDate", "Tbl_CustPo1Hd", "WoNo", DT.Rows[0]["WoNo"].ToString())).ToString("dd/MM/yyyy"));
                    GridWOApp[i + 1, 3] = DT.Rows[i]["CustomerCode"].ToString();
                    GridWOApp[i + 1, 4] = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", DT.Rows[i]["CustomerCode"].ToString());
                    GridWOApp[i + 1, 5] = "Report";
                    GridWOApp[i + 1, 6] = "Select";
                }
                SW.SWRowHeaderNocomp(GridWOApp);
            }

        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {

        }

        private void button1_Click(object sender, EventArgs e)
        {
            DisplayWODetails();
        }


    }
}
