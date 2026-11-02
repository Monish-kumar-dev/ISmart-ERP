using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;
using System.Globalization;
using C1.Win.C1FlexGrid;
using System.IO;


namespace SWOT_MFG
{
    public partial class FrmNPDModulePartMaster : Form
    {

        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult, TmpInc, IncNo, ErrorResult;

        int _intIncNo;
        DataTable dt = new DataTable();
        DataSet dt1 = new DataSet();
        SqlConnection con;
        SqlCommand cmd;
        SqlDataReader TheReader;
        String FilePath = "";
        DataTable DtData = new DataTable();
        DataTable DtAllocate = new DataTable();
        DataRow DRow;
        DataSet Ds = new DataSet();
        string FileExtension = "";
        String UplodeFile = "";

        public FrmNPDModulePartMaster()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
            TxtPreparedBy.Text = MdlAuto.StrUserName;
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

        private void FrmNPDPartMaster_Load(object sender, EventArgs e)
        {
            try
            {

                FillGrid();
                TxtDrawingNo.Visible = false;
                LblRev.Visible = false;
                txtRevisionReason.Visible = false;
                lblRevReason.Visible = false;
                TxtPreparedBy.Text = MdlAuto.StrUserName;

                //CodeGen();
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void FrmNPDPartMaster_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar == 13)
                {
                    SW.SWFormKeyPress(this, e.KeyChar);
                }
                else if (e.KeyChar == 39)
                {
                    e.Handled = true;
                }
                SW.EscapeEvent(this, e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void ChangeRecord(String StrAction)
        {
            try
            {
                String FlagType = "";
                if (StrAction == "Save")
                {
                    FlagType = "Insert";
                    InsertTable(FlagType);
                }
                else if (StrAction == "Update")
                {
                    FlagType = "Update";
                    InsertTable(FlagType);
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void InsertTable(string FlagType)
        {

            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();


            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("InnEnquiryNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("InnEnquiryDate", typeof(String)));
            DtData.Columns.Add(new DataColumn("InnCustomerCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("InnCustomerName", typeof(String)));
            DtData.Columns.Add(new DataColumn("InnPartCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("InnPartName", typeof(String)));
            DtData.Columns.Add(new DataColumn("DocNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("DocName", typeof(String)));
            DtData.Columns.Add(new DataColumn("DocUpload", typeof(String)));

            for (int i = 0; i < GrdCustEnq.RowCount - 1; i++)
            {
                DRow = DtData.NewRow();
                //int CurrentRow = GrdCustEnq.RowCount;
                DRow["InnEnquiryNo"] = TxtInnEnq.Text;
                DRow["InnEnquiryDate"] = TxtInnEnqDate.Text;
                DRow["InnCustomerCode"] = TxtInnCustCode.Text;
                DRow["InnCustomerName"] = TxtInnCustName.Text;
                DRow["InnPartCode"] = TxtInnPartCode.Text;
                DRow["InnPartName"] = TxtInnPartName.Text;

                DRow["DocNo"] = Convert.ToString(GrdCustEnq.Rows[i].Cells[0].Value);
                DRow["DocName"] = Convert.ToString(GrdCustEnq.Rows[i].Cells[1].Value);
                //DRow["DocUpload"] = Convert.ToString(GrdCustEnq.Rows[i].Cells[4].Value);

                if (Convert.ToString(GrdCustEnq.Rows[i].Cells[4].Value) != "")
                {
                    String Path = Convert.ToString(GrdCustEnq.Rows[i].Cells[4].Value);
                    string item = Convert.ToString(GrdCustEnq.Rows[i].Cells[1].Value);
                    FileCopy1(Path, item);
                    //  DRow["DrawingNoPath"] = Convert.ToString(flowgrid.Rows[i].Cells[18].Value);
                    DRow["DocUpload"] = Convert.ToString(UplodeFile);
                }

                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }
            string Srevflag = "";
            if (ChkRev.Checked == true)
            {
                Srevflag = "1";
            }
            else
            {
                Srevflag = "0";
            }
            DtInsert = BL.InsertNPDPartMaster(TxtItemCode.Text, TxtDrawingNo.Text, TxtDrawingDate.Text, CmbProcessStage.Text,
                CmbPart.Text, TxtModel.Text,
            TxtCustomerCode.Text, TxtLocationCode.Text, CmbTAC.Text, TxtCMVR.Text, TxtValid.Text, MdlAuto.StrUserName, MdlAuto.StrAccYear,
            FlagType, DtAllocate, TxtInnEnquiry.Text, Srevflag, TxtDrawing.Text, txtRevisionReason.Text,TxtApprovedBy.Text,TxtPreparedBy.Text);

            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                DtData.Rows.Clear();
                //GrdAssesCon.Rows.Clear();
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("NPD", "NPD Module PartMaster");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FillGrid();
                CmbPart.SelectedIndex = -1;
                CmbProcessStage.SelectedIndex = -1;
                CmbTAC.SelectedIndex = -1;
                GrdCustEnq.RowCount = 1;
                TxtPreparedBy.Text = MdlAuto.StrUserName;
                //CodeGen();
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }

        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "Item":
                        SW.SWComSearch("select distinct ItemCode,ItemName from Tbl_ItemHd where salesType='NPD' and ItemCode not in (select distinct a.ItemCode from Tbl_NpdPartMaster a where ItemCode=a.ItemCode) ", "Item", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "Customer":
                        SW.SWComSearch("select distinct CustomerCode,CustomerName from Tbl_CustomerHt", "Customer", "CustomerCode", "CustomerName", this, "", "Customer Code", "Customer Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "Location":
                        SW.SWComSearch("select distinct LocationCode,LocationName from Tbl_Location", "Location", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "ItemCode":
                        SW.SWComSearch("select distinct a.ItemCode,b.ItemName,a.InnEnquiryNo from Tbl_NpdPartMaster a,Tbl_ItemHd b where a.ItemCode=b.ItemCode", "ItemCode", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Asc", "a.InnEnquiryNo", "Enquiry No", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "EnquiryNo":
                        SW.SWComSearch("select a.EnquiryNo ,a.EnquiryDate from Tbl_Enquiryhd a, Tbl_EnquiryDt b where a.EnquiryNo=b.EnquiryNo and a.EType='NPD' and a.EnquiryNo not in (select c.InnEnquiryNo from Tbl_NpdPartMaster c where a.EnquiryNo=c.InnEnquiryNo)", "EnquiryNo", "a.EnquiryNo", "a.EnquiryDate", this, "where", "Enquiry No", "Enquiry Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                        //and  PartNo='" + TxtItemCode.Text + "' 
                    case "CustomerCode":
                        SW.SWComSearch("Select CustomerCode,CustomerName from Tbl_Enquiryhd a, Tbl_EnquiryDt b where a.EnquiryNo=b.EnquiryNo and  PartNo='" + TxtItemCode.Text + "' ", "CustomerCode", "CustomerCode", "CustomerName", this, "where", "Customer Code", "Customer Name", "", "Asc", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "ApprovedBy":
                        SW.SWComSearch("select distinct EmployeeCode,EmployeeName from Tbl_EmployeeMaster ", "ApprovedBy", "EmployeeCode", "EmployeeName", this, "", "Employee Code", "Employee Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.ToString());
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {


                case "Item":
                    TxtItemCode.Text = FrmView.listvar;
                    TxtItemName.Text = FrmView.ListSubVar;
                    break;

                case "Location":
                    TxtLocationCode.Text = FrmView.listvar;
                    TxtLocationName.Text = FrmView.ListSubVar;
                    break;

                case "Customer":
                    TxtCustomerCode.Text = FrmView.listvar;
                    TxtCustomerName.Text = FrmView.ListSubVar;
                    break;


                case "ItemCode":
                    TxtSinternalWono.Text = FrmView.listvar;
                    break;

                case "EnquiryNo":
                    TxtInnEnquiry.Text = FrmView.listvar;

                    DataTable dt = new DataTable();
                    GrdCustEnq.RowCount = 1;
                    dt = BL.SelectNPDPartMasterUpload(TxtInnEnquiry.Text, "", "CustEnquiry");
                    int row = dt.Rows.Count;
                    if (row > 0)
                    {
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {
                            GrdCustEnq.Rows.Add();
                            TxtInnEnq.Text = FrmView.listvar;
                            TxtInnCustCode.Text = dt.Rows[i]["InnCustomerCode"].ToString();
                            TxtInnCustName.Text = dt.Rows[i]["InnCustomerName"].ToString();
                            TxtInnPartCode.Text = dt.Rows[i]["InnPartCode"].ToString();
                            TxtInnPartName.Text = dt.Rows[i]["InnPartName"].ToString();
                            TxtInnEnqDate.Text = dt.Rows[i]["InnEnquiryDate"].ToString();
                            GrdCustEnq.Rows[i].Cells[0].Value = dt.Rows[i]["DocNo"].ToString();
                            GrdCustEnq.Rows[i].Cells[1].Value = dt.Rows[i]["DocName"].ToString();
                            GrdCustEnq.Rows[i].Cells[4].Value = dt.Rows[i]["DocUpload"].ToString();
                        }
                    }

                    break;

                case "ApprovedBy":
                    TxtApprovedBy.Text = FrmView.ListSubVar;
                    //TxtCustomerName.Text = FrmView.ListSubVar;
                    break;

                case "CustomerCode":
                    //DataTable dt = new DataTable();
                    //GrdCustEnq.RowCount = 1;
                    //dt = BL.SelectNPDPartMasterUpload(TxtInnEnq.Text,TxtInnPartCode.Text, "CustEnquiry");
                    //int row = dt.Rows.Count;
                    //if (row > 0)
                    //{
                    //    for (int i = 0; i < dt.Rows.Count; i++)
                    //    {
                    //        GrdCustEnq.Rows.Add();
                    //        TxtInnEnq.Text = dt.Rows[i]["InnEnquiryNo"].ToString();
                    //        TxtInnCustCode.Text = dt.Rows[i]["InnCustomerCode"].ToString();
                    //        TxtInnCustName.Text = dt.Rows[i]["InnCustomerName"].ToString();
                    //        TxtInnPartCode.Text = dt.Rows[i]["InnPartCode"].ToString();
                    //        TxtInnPartName.Text = dt.Rows[i]["InnPartName"].ToString();
                    //        GrdCustEnq.Rows[i].Cells[0].Value = dt.Rows[i]["DocNo"].ToString();
                    //        GrdCustEnq.Rows[i].Cells[1].Value = dt.Rows[i]["DocName"].ToString();
                    //        GrdCustEnq.Rows[i].Cells[4].Value = dt.Rows[i]["DocUpload"].ToString();
                    //    }
                    //}
                    //int RowCount = GrdCustEnq.RowSel;
                    //TxtInnCustCode.Text = FrmView.listvar;
                    //TxtInnPartCode.Text = FrmView.ListSubVar;
                    //TxtInnEnqDate.Text = FrmView.ListSubVar1;
                    //TxtInnCustName.Text = FrmView.ListSubVar2;
                    //TxtInnPartName.Text = FrmView.ListSubVar3;
                    //GrdCustEnq[GrdCustEnq.RowSel, 21] = FrmViewNew.ListSubVar1;
                    //break;

                    break;
            }
        }
        public void DisplayHeaderTable(String EntryNo, String FlagType)
        {
            try
            {
                DataSet DS = new DataSet();
                DS = BL.SelectNPDPartMaster(EntryNo, "", "SelectHd");


                if (DS.Tables[0].Rows.Count > 0)
                {
                    TxtPreparedBy.Text = DS.Tables[0].Rows[0]["PreparedBy"].ToString();
                    TxtApprovedBy.Text = DS.Tables[0].Rows[0]["ApprovedBy"].ToString();
                    TxtInnEnquiry.Text = DS.Tables[0].Rows[0]["InnEnquiryNo"].ToString();
                    TxtLocationCode.Text = DS.Tables[0].Rows[0]["LocationCode"].ToString();
                    TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                    TxtCustomerCode.Text = DS.Tables[0].Rows[0]["CustomerCode"].ToString();
                    TxtCustomerName.Text = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", DS.Tables[0].Rows[0]["CustomerCode"].ToString());
                    TxtItemCode.Text = DS.Tables[0].Rows[0]["ItemCode"].ToString();
                    TxtItemName.Text = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", DS.Tables[0].Rows[0]["ItemCode"].ToString());
                    TxtDrawingNo.Text = DS.Tables[0].Rows[0]["DrawingRevNo"].ToString();
                    //TxtDrawingDate.Text = DS.Tables[0].Rows[0]["TransDate"].ToString();
                    CmbProcessStage.Text = DS.Tables[0].Rows[0]["ProcessStage"].ToString();
                    CmbPart.Text = DS.Tables[0].Rows[0]["PartCriticality"].ToString();
                    TxtModel.Text = DS.Tables[0].Rows[0]["Model"].ToString();
                    CmbTAC.Text = DS.Tables[0].Rows[0]["TAC"].ToString();
                    TxtCMVR.Text = DS.Tables[0].Rows[0]["CMVR"].ToString();
                    if (Convert.ToString(DS.Tables[0].Rows[0]["Revision"]) == "1")
                    {
                        ChkRev.Checked = true;
                    }
                    else
                    {
                        ChkRev.Checked = false;
                    }
                    TxtDrawing.Text = DS.Tables[0].Rows[0]["DrawingPath"].ToString();
                    txtRevisionReason.Text = DS.Tables[0].Rows[0]["RevisionReason"].ToString();
                    //TxtValid.Text = DS.Tables[0].Rows[0]["ValidDate"].ToString();
                    if (Convert.ToString(DS.Tables[0].Rows[0]["TransDate"]) == "")
                    {
                        TxtDrawingDate.Text = "";
                    }
                    else
                    {
                        TxtDrawingDate.Text = (Convert.ToDateTime(DS.Tables[0].Rows[0]["TransDate"]).ToString("dd/MM/yyyy"));
                    }
                    if (Convert.ToString(DS.Tables[0].Rows[0]["ValidDate"]) == "")
                    {
                        TxtValid.Text = "";
                    }
                    else
                    {
                        TxtValid.Text = (Convert.ToDateTime(DS.Tables[0].Rows[0]["ValidDate"]).ToString("dd/MM/yyyy"));
                    }
                    ChkRev.Visible = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }


        public void DisplayDtTable(String EntryNo, String FlagType)
        {
            //GrdCustEnq.Rows.Count = 2;
            try
            {
                DataTable dt = new DataTable();
                GrdCustEnq.RowCount = 1;
                dt = BL.SelectNPDPartMasterUpload(EntryNo, "", "Upload");
                int row = dt.Rows.Count;
                if (row > 0)
                {
                    for (int i = 0; i <= dt.Rows.Count - 1; i++)
                    {
                        GrdCustEnq.Rows.Add();
                        TxtInnEnq.Text = dt.Rows[i]["InnEnquiryNo"].ToString();
                        TxtInnCustCode.Text = dt.Rows[i]["InnCustomerCode"].ToString();
                        TxtInnCustName.Text = dt.Rows[i]["InnCustomerName"].ToString();
                        TxtInnPartCode.Text = dt.Rows[i]["InnPartCode"].ToString();
                        TxtInnPartName.Text = dt.Rows[i]["InnPartName"].ToString();
                        GrdCustEnq.Rows[i].Cells[0].Value = dt.Rows[i]["DocNo"].ToString();
                        GrdCustEnq.Rows[i].Cells[1].Value = dt.Rows[i]["DocName"].ToString();
                        GrdCustEnq.Rows[i].Cells[4].Value = dt.Rows[i]["DocUpload"].ToString();

                        if (Convert.ToString(dt.Rows[0]["InnEnquiryDate"]) == "")
                        {
                            TxtInnEnqDate.Text = "";
                        }
                        else
                        {
                            TxtInnEnqDate.Text = (Convert.ToDateTime(dt.Rows[0]["InnEnquiryDate"]).ToString("dd/MM/yyyy"));
                        }
                    }
                }
                SW.SWRowHeaderNo(GrdCustEnq);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FillGrid()
        {
            GrdServiceMaster.Rows.Count = 1;
            DataSet DS = new DataSet();
            DS = BL.SelectNPDPartMaster("", "", "Fill");
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GrdServiceMaster.Rows.Add();
                    GrdServiceMaster[i + 1, 1] = DS.Tables[0].Rows[i]["ItemCode"].ToString();
                    GrdServiceMaster[i + 1, 2] = DS.Tables[0].Rows[i]["InnEnquiryNo"].ToString();
                    GrdServiceMaster[i + 1, 3] = DS.Tables[0].Rows[i]["LocationCode"].ToString();
                }
            }
            SW.SWRowHeaderNoComp(GrdServiceMaster);

        }



        private void TblNPDPart_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TblNPDPart.SelectedTab.Text == "Edit")
                {

                    SW.SWCntrlsClear(this);
                    SW.SetFunctionalrights("NPD", "NPD Module PartMaster");
                    StrAction = "Save";
                    FillGrid();
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    GrdCustEnq.RowCount = 1;
                    TxtPreparedBy.Text = MdlAuto.StrUserName;

                }
                else
                {
                    if (StrAction == "Cancel")
                    {

                        SW.SWCntrlsClear(this);
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        GrdCustEnq.RowCount = 1;
                        TxtPreparedBy.Text = MdlAuto.StrUserName;

                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
            SW.SWRowHeaderNoComp(GrdServiceMaster);
        }







        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    StrAction = "Save";
                }
                else
                {
                    StrAction = "Update";
                    if (ChkRev.Checked == false)
                    {
                        MessageBox.Show("Please Tick the Revision Checkbox", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                        return;
                    }

                    if (TxtDrawingNo.Text != "")
                    {
                        if (txtRevisionReason.Text == "")
                        {
                            MessageBox.Show("RevisionReason  should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                            txtRevisionReason.Focus();
                            return;
                        }
                    }
                }
                if (TxtLocationCode.Text == "")
                {
                    MessageBox.Show("LocationCode should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtLocationCode.Focus();
                    return;
                }
                if (TxtItemCode.Text == "")
                {
                    MessageBox.Show("ItemCode should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtItemCode.Focus();
                    return;
                }
                if (TxtCustomerCode.Text == "")
                {
                    MessageBox.Show("CustomerCode should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtCustomerCode.Focus();
                    return;
                }
                //if (TxtDrawingNo.Text == "")
                //{
                //    MessageBox.Show("Revision No should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                //    TxtDrawingNo.Focus();
                //    return;
                //}
                if (CmbTAC.Text == "Required")
                {
                    if (TxtCMVR.Text == "")
                    {
                        MessageBox.Show("CMVR should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                        TxtCMVR.Focus();
                        return;
                    }
                }

                
                //if (SW.ValidateForm(this))
                {

                    if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        ChangeRecord(StrAction);
                    }
                }
            }

            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);

                    SW.SWCntrlsClear(this);
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";

                    FillGrid();
                    CmbPart.SelectedIndex = -1;
                    CmbProcessStage.SelectedIndex = -1;
                    CmbTAC.SelectedIndex = -1;
                    TxtInnEnq.Clear();
                    TxtInnCustCode.Clear();
                    TxtInnPartCode.Clear();
                    TxtInnCustName.Clear();
                    TxtInnPartName.Clear();
                    TxtInnEnqDate.Clear();
                    GrdCustEnq.RowCount = 1;
                    //CodeGen();
                    TxtPreparedBy.Text = MdlAuto.StrUserName;
                }
                SW.SWRowHeaderNo(GrdCustEnq);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                TxtSinternalWono.Clear();
                FillGrid();
                TxtSinternalWono.Focus();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
            SW.SWRowHeaderNoComp(GrdServiceMaster);
        }

        private void GrdServiceMaster_Click(object sender, EventArgs e)
        {
            try
            {
                if (GrdServiceMaster.MouseRow > 0)
                {
                    int CurrentRow = GrdServiceMaster.Row;
                    if (CurrentRow >= 1)
                    {
                        if (Convert.ToString(GrdServiceMaster[CurrentRow, 1]) != "" || Convert.ToString(GrdServiceMaster[CurrentRow, 1]) != null)
                        {
                            if (GrdServiceMaster.ColSel == 4)
                            {
                                SW.SetFunctionalrights("NPD", "NPD Module PartMaster");
                                //  MonthlySchedule_Activated("", e);
                                StrAction = "Update";
                                BtnSubmit.Text = "&Update";
                                string sp = Convert.ToString(GrdServiceMaster[CurrentRow, 1]);
                                string[] sps;
                                sps = sp.Split("/".ToCharArray());
                                TxtItemCode.Text = Convert.ToString(GrdServiceMaster[CurrentRow, 1]).Substring(sps[0].Length - 5, 5);
                                //TxtSchAcc.Text = sps[1];
                                DisplayHeaderTable(sp, "SelectHd");
                                DisplayDtTable(sp, "Upload");

                                TblNPDPart.SelectedTab = Add;

                                SW.SWFormButtonStatus(this, "Update");

                                GrdServiceMaster.Col = 1;
                                TxtPreparedBy.Text = MdlAuto.StrUserName;
                            }
                            else if (GrdServiceMaster.ColSel == 5)
                            {
                                SW.SetFunctionalrights("NPD", "NPD Module PartMaster");
                                StrAction = "Delete";
                                GrdServiceMaster.Col = 1;
                                string SchNo = Convert.ToString(GrdServiceMaster[CurrentRow, 1]);
                                //string TblSchNo = SW.SWGet_Name("MonthSchNo", "Tbl_SchMonthHd", "MonthSchNo", SchNo);
                                //if (SchNo == TblSchNo)
                                //{
                                //if (SW.ChkReverseData("This Schedule No", "Tbl_SchAmdHd", "MonthSchNo", Convert.ToString(GrdServiceMaster[CurrentRow, 1]), "", "", "Schedule Amendment"))
                                //{
                                    if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                    {
                                        String StrDeleteErrorResult;
                                        DataTable DeleteDtData = new DataTable();
                                        DeleteDtData = BL.DeleteNPDPartMaster("", Convert.ToString(GrdServiceMaster[CurrentRow, 2]), "Delete");
                                        MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                        GrdServiceMaster.Rows.Count = 1;
                                        GrdServiceMaster.Rows.Count = 2;
                                        SW.SWCntrlsClear(this);
                                        SW.SetFunctionalrights("NPD", "NPD Module PartMaster");
                                        StrAction = "Save";
                                        SW.SWFormButtonStatus(this, "Save");
                                        FillGrid();
                                        TxtPreparedBy.Text = MdlAuto.StrUserName;
                                        //int Row = GrdServiceMaster.Row;
                                        //SW.AccyearValidation(TxtFrom, TxtTo, DTP4, DTP5);
                                        //DTP4.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));


                                    }

                                    //}
                                }
                            }

                        }
                    }
                }

            //}
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CmbProcessStage_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CmbPart_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CmbTAC_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            TxtDrawingDate.Text = Convert.ToDateTime(dateTimePicker1.Text).ToString("dd/MM/yyyy");
        }



        private void btnok_Click(object sender, EventArgs e)
        {

        }

        private void TxtCustomerCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Customer");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NPDModulePartMaster");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustomerCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Customer");
                        FrmView fv = new FrmView(this, "NPDModulePartMaster");
                        fv.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustomerCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Customer");
                    FrmView fv = new FrmView(this, "NPDModulePartMaster");
                    fv.Show(this);
                }
                e.Handled = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Item");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NPDModulePartMaster");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Item");
                        FrmView fv = new FrmView(this, "NPDModulePartMaster");
                        fv.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Item");
                    FrmView fv = new FrmView(this, "NPDModulePartMaster");
                    fv.Show(this);
                }
                e.Handled = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NPDModulePartMaster");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Location");
                        FrmView fv = new FrmView(this, "NPDModulePartMaster");
                        fv.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Location");
                    FrmView fv = new FrmView(this, "NPDModulePartMaster");
                    fv.Show(this);
                }
                e.Handled = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSinternalWono_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("ItemCode");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NPDModulePartMaster");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSinternalWono_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("ItemCode");
                        FrmView fv = new FrmView(this, "NPDModulePartMaster");
                        fv.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSinternalWono_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("ItemCode");
                    FrmView fv = new FrmView(this, "NPDModulePartMaster");
                    fv.Show(this);
                }
                e.Handled = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSinternalWono_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (TxtSinternalWono.Text != "")
                    {
                        DataSet DS = new DataSet();
                        DS = BL.SelectNPDPartMaster(FrmView.listvar, "", "SelectHd");
                        int row = DS.Tables[0].Rows.Count;
                        GrdServiceMaster.Rows.Count = 1;
                        if (row > 0)
                        {
                            for (int i = 0; i < row; i++)
                            {
                                GrdServiceMaster.Rows.Add();
                                GrdServiceMaster[i + 1, 1] = DS.Tables[0].Rows[i]["ItemCode"].ToString();
                                GrdServiceMaster[i + 1, 2] = DS.Tables[0].Rows[i]["InnEnquiryNo"].ToString();
                                GrdServiceMaster[i + 1, 3] = DS.Tables[0].Rows[i]["LocationCode"].ToString();
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdCustEnq_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

            if (GrdCustEnq.CurrentCell.ColumnIndex == 2)
            {

                if (Convert.ToString(GrdCustEnq.CurrentRow.Cells[0].Value) != "")
                {
                    DialogResult result = openFileDialog1.ShowDialog(); // Show the dialog.
                    if (result == DialogResult.OK) // Test result.
                    {
                        string file = openFileDialog1.FileName;
                        String filename = DialogResult.ToString();
                        GrdCustEnq.CurrentRow.Cells[4].Value = file;
                        FileExtension = Path.GetExtension(Convert.ToString(GrdCustEnq.CurrentRow.Cells[4].Value));


                    }
                }
            }


            else if (GrdCustEnq.CurrentCell.ColumnIndex == 3)
            {

                if (Convert.ToString(GrdCustEnq.CurrentRow.Cells[0].Value) != "")
                {
                    //if (BtnSubmit.Text == "&Update")
                    //{
                    if (Convert.ToString(GrdCustEnq.CurrentRow.Cells[4].Value) != "")
                    {
                        System.Diagnostics.Process.Start(Convert.ToString(GrdCustEnq.CurrentRow.Cells[4].Value));
                    }
                    //   }
                }

            }
        }

        private void DTP1_ValueChanged_1(object sender, EventArgs e)
        {
            TxtDrawingDate.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
        }

        private void dateTimePicker1_ValueChanged(object sender, EventArgs e)
        {
            TxtValid.Text = Convert.ToDateTime(dateTimePicker1.Text).ToString("dd/MM/yyyy");
        }

        private void GrdCustEnq_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdCustEnq, 0, 13);
                }
                if (e.KeyCode == Keys.F2)
                {

                    SW.STRowDelete(GrdCustEnq);
                }
                if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdCustEnq.Rows.Insert(GrdCustEnq.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GrdCustEnq);
                SW.CopyAndPaste(GrdCustEnq, e);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtInnPartCode_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtInnEnq_DoubleClick(object sender, EventArgs e)
        {
            //try
            //{
            //    Callsearch("EnquiryNo");
            //    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NPDPartMaster");
            //    FrmV.ShowDialog(this);
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtInnEnq_KeyDown(object sender, KeyEventArgs e)
        {
            //try
            //{
            //    if (e.KeyCode != Keys.Escape)
            //    {
            //        int keyCode = (int)Keys.F1;
            //        if ((int)e.KeyCode == keyCode)
            //        {
            //            Callsearch("EnquiryNo");
            //            FrmView fv = new FrmView(this, "NPDPartMaster");
            //            fv.Show(this);
            //        }
            //        else
            //        {
            //            e.SuppressKeyPress = false;
            //            e.Handled = true;
            //        }
            //    }
            //    e.Handled = true;
            //}
            //catch (Exception ex)
            //{
            //    System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            //    System.Diagnostics.StackFrame sf = st.GetFrame(0);
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtInnEnq_KeyPress(object sender, KeyPressEventArgs e)
        {
            //try
            //{
            //    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            //    {
            //        Callsearch("EnquiryNo");
            //        FrmView fv = new FrmView(this, "NPDPartMaster");
            //        fv.Show(this);
            //    }
            //    e.Handled = false;
            //}
            //catch (Exception ex)
            //{
            //    System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            //    System.Diagnostics.StackFrame sf = st.GetFrame(0);
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtInnCustCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("CustomerCode");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NPDModulePartMaster");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtInnCustCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("CustomerCode");
                        FrmView fv = new FrmView(this, "NPDModulePartMaster");
                        fv.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtInnCustCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("CustomerCode");
                    FrmView fv = new FrmView(this, "NPDModulePartMaster");
                    fv.Show(this);
                }
                e.Handled = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtInnEnquiry_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("EnquiryNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NPDModulePartMaster");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtInnEnquiry_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("EnquiryNo");
                        FrmView fv = new FrmView(this, "NPDModulePartMaster");
                        fv.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtInnEnquiry_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("EnquiryNo");
                    FrmView fv = new FrmView(this, "NPDModulePartMaster");
                    fv.Show(this);
                }
                e.Handled = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FileCopy1(string filepath, string Item)
        {
            try
            {



                if (Convert.ToString(filepath) != "")
                {
                    string Loc = TxtLocationCode.Text;
                    string Part = TxtItemName.Text;
                    string com = TxtInnEnquiry.Text;
                    string sp = filepath;
                    string[] sps;
                    sps = sp.Split(".".ToCharArray());
                    //String EnquiryNo = TxtInnEnquiry.Text;
                    //String EnquiryNo = TxtInnEnquiry.Text.Substring(sps[0].Length - 15, 5);

                    string fileName = Loc + Convert.ToString(Convert.ToString(Item)) + Part + TxtDrawingNo.Text;
                    //       +FileExtension;
                    string sourcePath = filepath;
                    string targetPath = System.IO.Path.GetDirectoryName(System.Reflection.Assembly.GetExecutingAssembly().Location) + "\\PartMasterNo";

                    string sourceFile = System.IO.Path.Combine(sourcePath);
                    UplodeFile = System.IO.Path.Combine(sourcePath);
                    string destFile = System.IO.Path.Combine(targetPath, fileName + "." + sps.Last());

                    if (!System.IO.Directory.Exists(targetPath))
                    {
                        System.IO.Directory.CreateDirectory(targetPath);
                    }
                    UplodeFile = destFile;
                    // flowgrid.Rows[i].Cells[18].Value = UplodeFile;
                    string ExsitFile = System.IO.Path.GetDirectoryName(System.Reflection.Assembly.GetExecutingAssembly().Location) + "\\PartMasterNo\\" + fileName + "." + sps.Last();
                    string File = Path.GetFileName(ExsitFile);

                    if (File == fileName + "." + sps.Last())
                    {
                        try
                        {
                            System.IO.File.Delete(ExsitFile);
                        }
                        catch (IOException iox)
                        {
                            Console.WriteLine(iox.Message);
                        }
                    }
                    System.IO.File.Copy(sourceFile, destFile, true);
                }

            }
            catch (System.IO.IOException e)
            {
                Console.WriteLine(e.Message);
                return;
            }
        }

        private void BtnUpload_Click(object sender, EventArgs e)
        {
            if (TxtDrawing.Text != "")
            {
                String Path = Convert.ToString(TxtDrawing.Text);
                string item = Convert.ToString(TxtItemCode.Text);
                FileCopy2(Path, item);
                TxtDrawing.Text = Convert.ToString(UplodeFile);
                MessageBox.Show("File Uploaded Successfully", SW.strCompanyName);
            }
        }

        private void FileCopy2(string filepath, string Item)
        {
            try
            {
                if (Convert.ToString(filepath) != "")
                {
                    //string Loc = TxtLocationCode.Text;
                    //string Part = TxtItemName.Text;
                    string com = TxtItemCode.Text;
                    string sp = filepath;
                    string[] sps;
                    sps = sp.Split(".".ToCharArray());
                    if (TxtDrawingNo.Text == "")
                    {
                        TxtDrawingNo.Text = "0";
                    }
                    //String EnquiryNo = TxtInnEnquiry.Text;
                    ////string sp = filepath;
                    ////string[] sps;
                    ////sps = sp.Split(".".ToCharArray());
                    //if (txtCustRev.Text == "")
                    //{
                    //    txtCustRev.Text = "0";
                    //}
                    string fileName = com + Convert.ToString(Convert.ToString(TxtDrawingNo.Text));

                    string sourcePath = filepath;
                    string targetPath = System.IO.Path.GetDirectoryName(System.Reflection.Assembly.GetExecutingAssembly().Location) + "\\PartMasterNo";

                    string sourceFile = System.IO.Path.Combine(sourcePath);
                    UplodeFile = System.IO.Path.Combine(sourcePath);
                    string destFile = System.IO.Path.Combine(targetPath, fileName + "." + sps.Last());

                    if (!System.IO.Directory.Exists(targetPath))
                    {
                        System.IO.Directory.CreateDirectory(targetPath);
                    }
                    UplodeFile = destFile;

                    string ExsitFile = System.IO.Path.GetDirectoryName(System.Reflection.Assembly.GetExecutingAssembly().Location) + "\\PartMasterNo\\" + fileName + "." + sps.Last();
                    string File = Path.GetFileName(ExsitFile);

                    if (File == fileName + "." + sps.Last())
                    {
                        try
                        {
                            System.IO.File.Delete(ExsitFile);
                        }
                        catch (IOException iox)
                        {
                            Console.WriteLine(iox.Message);
                        }
                    }
                    System.IO.File.Copy(sourceFile, destFile, true);
                }
            }
            catch (System.IO.IOException e)
            {
                Console.WriteLine(e.Message);
                return;
            }
        }

        private void BtnPreview_Click(object sender, EventArgs e)
        {
            if (Convert.ToString(TxtItemCode.Text) != "")
            {
                if (Convert.ToString(TxtDrawing.Text) != "")
                {
                    System.Diagnostics.Process.Start(Convert.ToString(TxtDrawing.Text));
                }
            }
        }

        private void BtnBrowse_Click(object sender, EventArgs e)
        {
            if (Convert.ToString(TxtItemCode.Text) != "")
            {
                DialogResult result = openFileDialog1.ShowDialog(); // Show the dialog.
                if (result == DialogResult.OK) // Test result.
                {
                    string file = openFileDialog1.FileName;
                    String filename = DialogResult.ToString();
                    TxtDrawing.Text = file;
                    FileExtension = Path.GetExtension(Convert.ToString(TxtDrawing.Text));
                }
            }
        }

        private void ChkRev_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkRev.Checked == true)
            {
                txtRevisionReason.Visible = true;
                lblRevReason.Visible = true;
                TxtDrawingNo.Visible = true;
                LblRev.Visible = true;
                int count = 0;
                SqlConnection con;
                con = SW.SwotConnection();
                con.Open();
                DataSet DS = new DataSet();
                SqlDataAdapter SDA = new SqlDataAdapter("select MAX(CONVERT(numeric(18,0),DrawingRevNo)) as 'Revision' from Tbl_NpdPartMaster where ItemCode='" + TxtItemCode.Text + "'", con);
                SDA.Fill(DS, "Tbl_NpdPartMaster");
                int row = DS.Tables[0].Rows.Count;
                for (int i = 0; i < row; i++)
                {
                    if (DS.Tables[0].Rows[i]["Revision"] == DBNull.Value)
                    {
                        count = 1;
                    }
                    else
                    {
                        count = Convert.ToInt32(DS.Tables[0].Rows[i]["Revision"].ToString());
                        count += 1;
                        txtRevisionReason.Clear();
                    }
                }
                TxtDrawingNo.Text = count.ToString();
                con.Close();
            }
            else
            {
                txtRevisionReason.Visible = false;
                lblRevReason.Visible = false;
                TxtDrawingNo.Visible = false;
                LblRev.Visible = false;
                SqlConnection con;
                con = SW.SwotConnection();
                con.Open();
                DataSet DS = new DataSet();
                SqlDataAdapter SDA = new SqlDataAdapter("select max(Revision) as 'Revision' from Tbl_NpdPartMaster where ItemCode='" + TxtItemCode.Text + "'", con);
                SDA.Fill(DS, "Tbl_NpdPartMaster");
                int row = DS.Tables[0].Rows.Count;
                for (int i = 0; i < row; i++)
                {
                    if (DS.Tables[0].Rows[i]["Revision"] != DBNull.Value)
                    {
                        TxtDrawingNo.Text = DS.Tables[0].Rows[i]["Revision"].ToString();
                    }
                    else
                    {
                        TxtDrawingNo.Text = "";
                    }
                }
                TxtDrawingNo.Text = "";
                con.Close();
            }
        }

        private void TxtApprovedBy_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("ApprovedBy");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NPDModulePartMaster");
                    FrmV.Show(this);

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtApprovedBy_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("ApprovedBy");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NPDModulePartMaster");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void tabControl1_SelectedIndexChanged(object sender, EventArgs e)
        {

        }

        private void TxtDrawingDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        e.Handled = true;
                        SW.SWDate(keyascii, TxtDrawingDate);
                    }
                    else
                    {
                        e.Handled = true;
                    }
                }
                else
                {
                    e.Handled = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void TxtValid_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        e.Handled = true;
                        SW.SWDate(keyascii, TxtValid);
                    }
                    else
                    {
                        e.Handled = true;
                    }
                }
                else
                {
                    e.Handled = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }


        }

        private void TxtApprovedBy_KeyPress(object sender, KeyPressEventArgs e)
        {

            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("ApprovedBy");
                    FrmView fv = new FrmView(this, "NPDModulePartMaster");
                    fv.Show(this);
                }
                e.Handled = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }
    }
}



