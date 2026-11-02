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
    public partial class QPSApproval : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        public QPSApproval(string WoNo = "")
        {
            InitializeComponent();
            DisplayWODetails();
            this.Refresh();
           
               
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
            //DisplayWODetails();
            GrpBox2.Focus();
            GridWOApp.AutoSizeCols();

            GridWOApp.Cols[0].Width = 70;
            GridWOApp.Cols[1].Width = 150;
            GridWOApp.Cols[2].Width = 150;
            GridWOApp.Cols[3].Width = 150;
            GridWOApp.Cols[4].Width = 150;
            GridWOApp.Cols[6].Width = 150;
            GridWOApp.Cols[7].Width = 150;
            GridWOApp.Cols[8].Width = 150;
            GridWOApp.Cols[9].Width = 150;

            if (MdlAuto.StrLoginEmployeeCode == "G1" || MdlAuto.StrLoginEmployeeCode == "Admin")
            {
                DisplayQPSDetails();
            }
            else
            {
                GridWOApp.Rows.Count = 1;
                DataSet DS = new DataSet();
                int SelectedRow = GridWOApp.Row;
                DS = BL.SelectQPSAPP("Load", MdlAuto.StrLoginEmployeeCode);
                int row = DS.Tables[0].Rows.Count;
                if (row > 0)
                {
                    for (int i = 0; i < row; i++)
                    {
                        GridWOApp.Rows.Add();
                        GridWOApp[i + 1, 1] = DS.Tables[0].Rows[i]["QPS No"].ToString();
                        GridWOApp[i + 1, 2] = (Convert.ToDateTime(SW.SWGet_Name("QPSDate", "Tbl_NPDQualityHd", "QPSNo", DS.Tables[0].Rows[0]["QPS No"].ToString())).ToString("dd/MM/yyyy"));
                        GridWOApp[i + 1, 3] = SW.SWGet_Name("CustomerCode", "Tbl_NPDQualityHd", "QPSNo", DS.Tables[0].Rows[0]["QPS No"].ToString());
                        GridWOApp[i + 1, 4] = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", (GridWOApp[i + 1, 3].ToString()));
                        GridWOApp[i + 1, 5] = DS.Tables[0].Rows[i]["Employee Name"].ToString();
                        GridWOApp[i + 1, 6] = SW.SWGet_Name("PartNo", "Tbl_NPDQualityHd", "QPSNo", DS.Tables[0].Rows[0]["QPS No"].ToString());
                        GridWOApp[i + 1, 7] = SW.SWGet_Name("PartName", "Tbl_NPDQualityHd", "PartNo", (GridWOApp[i + 1, 6].ToString()));
                    }
                }
            }
            SW.SWRowHeaderNocomp(GridWOApp);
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
            DtData.Columns.Add(new DataColumn("QPSNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("QPSDate", typeof(String)));
            DtData.Columns.Add(new DataColumn("CustomerCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("CustomerName", typeof(String)));
            DtData.Columns.Add(new DataColumn("PartCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("PartName", typeof(String)));
            DtData.Columns.Add(new DataColumn("Remarks", typeof(String)));
            DtData.Columns.Add(new DataColumn("UserId", typeof(String)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));
            for (int i = 0; i < GridWOApp.Rows.Count - 1; i++)
            {
                String Approved = Convert.ToString(GridWOApp[i + 1, 8]);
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
                    DRow["QPSNo"] = Convert.ToString(GridWOApp[i + 1, 1]);
                    DRow["QPSDate"] = SW.SWDateNow().ToString();
                    DRow["CustomerCode"] = Convert.ToString(GridWOApp[i + 1, 3]);
                    DRow["CustomerName"] = Convert.ToString(GridWOApp[i + 1, 4]);
                    DRow["PartCode"] = Convert.ToString(GridWOApp[i + 1, 6]);
                    DRow["PartName"] = Convert.ToString(GridWOApp[i + 1, 7]);
                    DRow["Remarks"] = Convert.ToString(GridWOApp[i + 1, 9]);
                    DRow["UserId"] = MdlAuto.StrUserName;
                    DRow["SINO"] = Convert.ToInt32(i + 1);
                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;
                }
            }
            DtInsert = BL.PLCPApp(DtAllocate);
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
                            if (GridWOApp.ColSel == 8)
                            {
                                String EntryNo = Convert.ToString(GridWOApp[selectedRow, 1]);
                                String QPSDate = Convert.ToString(GridWOApp[selectedRow, 2]);
                                {
                                    FrmQPS QPS = new FrmQPS(EntryNo);
                                    QPS.Dock = DockStyle.None;
                                    QPS.Location = new Point(1, 0);
                                    QPS.StartPosition = FormStartPosition.CenterParent;
                                    QPS.Show();
                                    QPS.call();
                                    QPS.BringToFront();
                                    DisplayWODetails();
                                    //this.Close();
                                }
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

            //GridWOApp.Rows.Count = 1;
            //DataTable DT = BL.SelectPLCPAPP("UnApproveQPS");
            //if (DT.Rows.Count > 0)
            //{
            //    for (int i = 0; i < DT.Rows.Count; i++)
            //    {
            //        GridWOApp.Rows.Add();
            //        GridWOApp[i + 1, 1] = DT.Rows[i]["QPSNo"].ToString();
            //        GridWOApp[i + 1, 2] = (Convert.ToDateTime(SW.SWGet_Name("QPSDate", "Tbl_NPDQualityHd", "QPSNo", DT.Rows[0]["QPSNo"].ToString())).ToString("dd/MM/yyyy"));
            //        GridWOApp[i + 1, 3] = SW.SWGet_Name("CustomerCode","Tbl_NPDQualityHd", "QPSNo", DT.Rows[0]["QPSNo"].ToString());
            //        GridWOApp[i + 1, 4] = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", (GridWOApp[i + 1, 3].ToString()));
            //        GridWOApp[i + 1, 5] = DT.Rows[i]["TeamMember"].ToString();
            //        GridWOApp[i + 1, 6] = SW.SWGet_Name("PartNo", "Tbl_NPDQualityHd", "QPSNo", DT.Rows[0]["QPSNo"].ToString());
            //        GridWOApp[i + 1, 7] = SW.SWGet_Name("PartName", "Tbl_NPDQualityHd", "PartNo", (GridWOApp[i + 1, 6].ToString()));
            //    }
            //    SW.SWRowHeaderNocomp(GridWOApp);
            //}
            DataSet DS = new DataSet();
            int SelectedRow = GridWOApp.Row;
           
            DS = BL.SelectQPSAPP("Load", MdlAuto.StrLoginEmployeeCode);
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GridWOApp.Rows.Add();
                    GridWOApp[i + 1, 1] = DS.Tables[0].Rows[i]["QPSNo"].ToString();
                    GridWOApp[i + 1, 2] = (Convert.ToDateTime(DS.Tables[0].Rows[i]["QPSDate"].ToString()).ToString("dd/MM/yyyy"));//(Convert.ToDateTime(SW.SWGet_Name("QPSDate", "Tbl_QPSHd", "QPSNo", DS.Tables[0].Rows[0]["QPS No"].ToString())).ToString("dd/MM/yyyy"));
                    GridWOApp[i + 1, 3] = DS.Tables[0].Rows[i]["CustomerCode"].ToString();//SW.SWGet_Name("CustomerCode", "Tbl_QPSHd", "QPSNo", DS.Tables[0].Rows[0]["QPS No"].ToString());
                    GridWOApp[i + 1, 4] = DS.Tables[0].Rows[i]["CustomerName"].ToString();//SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", (GridWOApp[i + 1, 3].ToString()));
                    //GridWOApp[i + 1, 5] =DS.Tables[0].Rows[i]["Employee Name"].ToString();
                    GridWOApp[i + 1, 6] = DS.Tables[0].Rows[i]["PartNo"].ToString();//SW.SWGet_Name("PartNo", "Tbl_QPSHd", "QPSNo", DS.Tables[0].Rows[0]["QPS No"].ToString());
                    GridWOApp[i + 1, 7] = DS.Tables[0].Rows[i]["PartName"].ToString();//SW.SWGet_Name("PartName", "Tbl_QPSHd", "PartNo", (GridWOApp[i + 1, 6].ToString()));
                }
                SW.SWRowHeaderNocomp(GridWOApp);
            }
        }

        private void DisplayQPSDetails()
        {

            GridWOApp.Rows.Count = 1;
            //DataTable DT = BL.SelectPLCPAPP("UnApproveQPS");
            //if (DT.Rows.Count > 0)
            //{
            //    for (int i = 0; i < DT.Rows.Count; i++)
            //    {
            //        GridWOApp.Rows.Add();
            //        GridWOApp[i + 1, 1] = DT.Rows[i]["QPSNo"].ToString();
            //        GridWOApp[i + 1, 2] = (Convert.ToDateTime(SW.SWGet_Name("QPSDate", "Tbl_NPDQualityHd", "QPSNo", DT.Rows[0]["QPSNo"].ToString())).ToString("dd/MM/yyyy"));
            //        GridWOApp[i + 1, 3] = SW.SWGet_Name("CustomerCode", "Tbl_NPDQualityHd", "QPSNo", DT.Rows[0]["QPSNo"].ToString());
            //        GridWOApp[i + 1, 4] = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", (GridWOApp[i + 1, 3].ToString()));
            //        GridWOApp[i + 1, 5] = DT.Rows[i]["TeamMember"].ToString();
            //        GridWOApp[i + 1, 6] = SW.SWGet_Name("PartNo", "Tbl_NPDQualityHd", "QPSNo", DT.Rows[0]["QPSNo"].ToString());
            //        GridWOApp[i + 1, 7] = SW.SWGet_Name("PartName", "Tbl_NPDQualityHd", "PartNo", (GridWOApp[i + 1, 6].ToString()));
            //    }
            //    SW.SWRowHeaderNocomp(GridWOApp);
            //}
            DataSet DS = new DataSet();
            int SelectedRow = GridWOApp.Row;

            DS = BL.SelectQPSAPP("Load", MdlAuto.StrLoginEmployeeCode);
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GridWOApp.Rows.Add();
                    GridWOApp[i + 1, 1] = DS.Tables[0].Rows[i]["QPSNo"].ToString();
                    GridWOApp[i + 1, 2] = (Convert.ToDateTime(DS.Tables[0].Rows[i]["QPSDate"].ToString()).ToString("dd/MM/yyyy"));//(Convert.ToDateTime(SW.SWGet_Name("QPSDate", "Tbl_QPSHd", "QPSNo", DS.Tables[0].Rows[0]["QPS No"].ToString())).ToString("dd/MM/yyyy"));
                    GridWOApp[i + 1, 3] = DS.Tables[0].Rows[i]["CustomerCode"].ToString();//SW.SWGet_Name("CustomerCode", "Tbl_QPSHd", "QPSNo", DS.Tables[0].Rows[0]["QPS No"].ToString());
                    GridWOApp[i + 1, 4] = DS.Tables[0].Rows[i]["CustomerName"].ToString();//SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", (GridWOApp[i + 1, 3].ToString()));
                    //GridWOApp[i + 1, 5] =DS.Tables[0].Rows[i]["Employee Name"].ToString();
                    GridWOApp[i + 1, 6] = DS.Tables[0].Rows[i]["PartNo"].ToString();//SW.SWGet_Name("PartNo", "Tbl_QPSHd", "QPSNo", DS.Tables[0].Rows[0]["QPS No"].ToString());
                    GridWOApp[i + 1, 7] = DS.Tables[0].Rows[i]["PartName"].ToString();//SW.SWGet_Name("PartName", "Tbl_QPSHd", "PartNo", (GridWOApp[i + 1, 6].ToString()));
                }
                SW.SWRowHeaderNocomp(GridWOApp);
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {

        }

        private void button1_Click(object sender, EventArgs e)
        {
            DisplayQPSDetails();
        }

        private void GridWOApp_Click(object sender, EventArgs e)
        {

        }


    }
}
