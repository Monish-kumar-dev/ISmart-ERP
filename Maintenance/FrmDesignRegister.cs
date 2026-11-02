using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;
using C1.Win.C1FlexGrid;
using CrystalDecisions.Shared;
using CrystalDecisions.CrystalReports.Engine;
using System.IO;
using System.Net;
using System.Net.Mail;
using Excel = Microsoft.Office.Interop.Excel;


namespace SWOT_MFG
{
    public partial class FrmDesignRegister : Form
    {
        int _intIncNo;
        string StrAction, ErrorResult;
        SWOTCommon SW = new SWOTCommon();
        DbLayer db = new DbLayer();
        Blayer BL = new Blayer();
        SqlConnection con;
        bool ChkFlag = true;
        DataTable dt = new DataTable();
        DataTable DtData7 = new DataTable();
        DataTable DtAllocate7 = new DataTable();
        DataRow DRow7;
        DataTable DtData4 = new DataTable();
        DataTable DtAllocate4 = new DataTable();
        DataRow DRow4 = null;
        DataTable DtData5 = new DataTable();
        DataTable DtAllocate5 = new DataTable();
        DataRow DRow5 = null;
        String UplodeFile1 = "";
        String UplodeFile = "";
        string FileExtension = "";
         private int CurrentPageIndex = 1;
         private int TotalPage = 0;
         private const int WM_NCLBUTTONDBLCLK = 0xA3;
         private static string PrepEmpCode,MaintenCategory, ShiftCode, ItemCode,ReasonCode = "";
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

         public FrmDesignRegister()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private void FrmMBR_Load(object sender, EventArgs e)
        {
            try
            {
                new FormBorderizer(this.Controls);
                SW.SetFunctionalrights("Marketing", "Design Register");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                SW.SWRowHeaderNocomp(GrdType);                
                label5.Visible = false;
                TxtUnit.Visible = false;
                cmbPageSize.SelectedIndex = 0;
                this.CalculateTotalPages(Convert.ToInt32(cmbPageSize.Text));
                lblPageDesc.Visible = false;
                Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                FillGrid("FillGrid1");


                DtData7.Columns.Add(new DataColumn("DesignNo", typeof(string)));
                DtData7.Columns.Add(new DataColumn("PartCode", typeof(string)));
                DtData7.Columns.Add(new DataColumn("DrawingNo", typeof(string)));
                DtData7.Columns.Add(new DataColumn("Path", typeof(string)));
                DtData7.Columns.Add(new DataColumn("DrawingRevisionNo", typeof(string)));
                DtData7.Columns.Add(new DataColumn("CreatedDate", typeof(DateTime)));
                DtData7.Columns.Add(new DataColumn("DrawingOwner", typeof(string)));
                DtData7.Columns.Add(new DataColumn("DrawingBy", typeof(string)));
                DtData7.Columns.Add(new DataColumn("SINo", typeof(int)));


                DtData4.Columns.Add(new DataColumn("DesignNo", typeof(string)));
                DtData4.Columns.Add(new DataColumn("PartCode", typeof(string)));
                DtData4.Columns.Add(new DataColumn("DrawingSpecNo", typeof(string)));
                DtData4.Columns.Add(new DataColumn("PathSpec", typeof(string)));
                DtData4.Columns.Add(new DataColumn("DrawingSpecRevisionNo", typeof(string)));
                DtData4.Columns.Add(new DataColumn("CreatedDateSpec", typeof(DateTime)));
                DtData4.Columns.Add(new DataColumn("DrawingSpecOwner", typeof(string)));
                DtData4.Columns.Add(new DataColumn("DrawingSpecBy", typeof(string)));
                DtData4.Columns.Add(new DataColumn("SINo", typeof(int)));


                DtData5.Columns.Add(new DataColumn("DesignNo", typeof(string)));
                DtData5.Columns.Add(new DataColumn("PartCode", typeof(string)));
                DtData5.Columns.Add(new DataColumn("QapDrawingNo", typeof(string)));
                DtData5.Columns.Add(new DataColumn("QapPath", typeof(string)));
                DtData5.Columns.Add(new DataColumn("QapDrawingRevisionNo", typeof(string)));
                DtData5.Columns.Add(new DataColumn("QapCreatedDate", typeof(DateTime)));
                DtData5.Columns.Add(new DataColumn("QapDrawingOwner", typeof(string)));
                DtData5.Columns.Add(new DataColumn("QapDrawingBy", typeof(string)));
                DtData5.Columns.Add(new DataColumn("SINo", typeof(int)));

                cmbStand();
                cmbGrade();                           
            }
            catch (Exception ex)
            {

                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void cmbStand()
        {
            DataTable dt1 = null;
            dt1 = BL.SelectDesignReg("", "SelectAssem",SWOT_MFG.MdlAuto.StrUserName, "", "");

            CmpBellows.Items.Clear();
            if (dt1.Rows.Count > 0)
            {
                for (int j = 0; j < dt1.Rows.Count; j++)
                {
                    CmpBellows.Items.Add(dt1.Rows[j]["TypeOfCategory"].ToString());
                }
            }

        }

        private void cmbGrade()
        {
            DataTable dt1 = null;
            dt1 = BL.SelectDesignReg("", "SelectTool1", SWOT_MFG.MdlAuto.StrUserName, "", "");

            CmpSpec.Items.Clear();
            if (dt1.Rows.Count > 0)
            {
                for (int j = 0; j < dt1.Rows.Count; j++)
                {
                    CmpSpec.Items.Add(dt1.Rows[j]["Specification"].ToString());
                }
            }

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


        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "EnquiryNo":
                        
                        //string sql = "select c.EnquiryNo,c.EnquiryDate,a.WoNo,a.CustPoNo,d.CustomerName from Tbl_CustPo1Hd a left join Tbl_QuotationHd b on a.QuotationNo=b.QuotationNo left join Tbl_EnquiryHd c on b.EnquiryNo=c.EnquiryNo left join Tbl_CustomerHt d on a.CustomerCode=d.CustomerCode where 1=1";
                        string sql = "select c.EnquiryNo,c.EnquiryDate,a.WoNo,a.CustPoNo,d.CustomerName,e.PartNo from Tbl_CustPo1Hd a left join Tbl_QuotationHd b on a.QuotationNo=b.QuotationNo left join Tbl_EnquiryHd c on b.EnquiryNo=c.EnquiryNo left join Tbl_CustomerHt d on a.CustomerCode=d.CustomerCode left join Tbl_CustPo1Dt e on a.WoNo=e.WoNo where 1=1 and (a.WoNo+e.PartNo)not in (select WoNo+PartNo from tbl_designhd where a.WoNo=WoNo)";
                        SW.SWComSearch(sql, "EnquiryNo", "c.EnquiryNo", "c.EnquiryDate", this, "", "Enquiry No", "Enquiry Date", "Desc", "a.WoNo", "Wo No", "a.CustPoNo", "Customer PoNo", "d.CustomerName", "Customer Name", "e.PartNo", "Part No", "", "", "", 0, "");
                        break;
                    case "DesignNo":
                        string sql1 = "select DesignNo,DesignDate from Tbl_DesignHD";
                        SW.SWComSearch(sql1, "DesignNo", "DesignNo", "DesignDate", this, "", "Design No", "Design Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                        
                }
            }
            catch(Exception ex)
            {
                MessageBox.Show(ex.ToString());
            }
        }

        public void DisplayHeaderTable(String EntryNo, String FlagType)
        {
            try
            {
                DataTable dt = new DataTable();
                dt = BL.SelectDesignReg(EntryNo, "SelectDt", "", "", "");
                if (dt.Rows.Count > 0)
                {
                    txtEntryNo.Text = dt.Rows[0]["DesignNo"].ToString();
                    if (Convert.ToString(dt.Rows[0]["DesignDate"]) == "")
                    {
                        DTP1.Text = "";
                    }
                    else
                    {
                        DTP1.Text = (Convert.ToDateTime(dt.Rows[0]["DesignDate"]).ToString("dd/MM/yyyy"));
                    }
                    TxtWoNo.Text = dt.Rows[0]["EnquiryNo"].ToString();
                    if (Convert.ToString(dt.Rows[0]["EnquiryDate"]) == "")
                    {
                        TxtWoDate.Text = "";
                    }
                    else
                    {
                        TxtWoDate.Text = (Convert.ToDateTime(dt.Rows[0]["EnquiryDate"]).ToString("dd/MM/yyyy"));
                    }
                    TxlItemCode.Text = dt.Rows[0]["Material"].ToString();
                    CmpOwner.Text = dt.Rows[0]["DrawingOwner"].ToString();
                    CmpSpec.Text = dt.Rows[0]["Specification"].ToString();
                    txtreason.Text = dt.Rows[0]["CreatedBy"].ToString();
                    txtCustRev.Text = dt.Rows[0]["RevisionNo"].ToString();
                    CmpBellows.Text = dt.Rows[0]["BellowsType"].ToString();                                      
                    txtnof.Text = dt.Rows[0]["Offer"].ToString();
                    TxtRevReason.Text = dt.Rows[0]["RevRemarks"].ToString();
                    DpREv.Text = dt.Rows[0]["RevisionDate"].ToString();
                    TxtWo.Text = dt.Rows[0]["WoNo"].ToString();
                    TxtCustPoNo.Text = dt.Rows[0]["CustPoNo"].ToString();
             
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.ToString());
            }
        }

        private void ClearText()
        {
            TxtMaintenanceType.Clear(); txtmaccode.Clear(); txtnof.Clear(); txtshift.Clear();
            txtmacname.Clear();
            TxtLocCode.Clear(); 
           
          
            cmbcategory.SelectedIndex = -1;
            txtreason.Clear();
        }


        private void InsertTable(string FlagType)
        {
           
            DataTable DtInsert = new DataTable();
            string com = "";
            DtAllocate7 = DtData7;
            DtAllocate4 = DtData4;
            DtAllocate5 = DtData5;
            int Flag = 0;
            if (ChkRev.Checked == true || ChkRev.Checked == true)
            {
                Flag = 1;
            }
            else
            {
                Flag = 0;
            }
            DtInsert = BL.DesignReg(txtEntryNo.Text, DTP1.Text, SWOT_MFG.MdlAuto.StrAccYearNew,
           SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), SWOT_MFG.MdlAuto.SystemIP,
           FlagType, TxtWoNo.Text, TxtWoDate.Text, TxlItemCode.Text, CmpOwner.Text, CmpSpec.Text, txtreason.Text, txtnof.Text,
           CmpBellows.Text, Flag.ToString(), txtCustRev.Text, DpREv.Text, TxtRevReason.Text, DtAllocate7, DtAllocate4, DtAllocate5,TxtWo.Text,TxtCustPoNo.Text);

            //Error Status
            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + Convert.ToString(com) + " " + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Marketing", "Design Register");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");                
                FillGrid("FillGrid1");
                DtData7.Rows.Clear();
                DtData4.Rows.Clear();
                DtData5.Rows.Clear();
                GridQpd.Rows.Count = 1;
                GridQpd.Rows.Count = 2;
                //txtenqdate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");                
              
            }

            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }

        private void FillGrid(string Event)
        {
            try
            {
                GrdType.Rows.Count = 1;
                con = SW.SwotConnection();
                con.Open();
                DataTable dt = new DataTable();
                if (Event == "FillGrid1")
                {
                    dt = BL.SelectDesignReg("","FillGrid1", CurrentPageIndex.ToString(), cmbPageSize.Text,"");
                }
                else if (Event == "FillGrid")
                {
                    dt = BL.SelectDesignReg("", "FillGrid", "", "","");
                }
                else
                {
                    dt = BL.SelectDesignReg("", "FillGrid", "", "","");
                }
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdType.Rows.Add();
                    GrdType[i + 1, 0] = dt.Rows[i]["RowNumber"].ToString();
                    GrdType[i + 1, 1] = dt.Rows[i]["DesignNo"].ToString();
                    GrdType[i + 1, 2] = Convert.ToDateTime(dt.Rows[i]["DesignDate"].ToString()).ToString("dd/MM/yyyy");
                   // GrdType[i + 1, 3] = SW.SWGet_Name("MainName", "Tbl_MainType", "MainCode", dt.Rows[i]["MainCode"].ToString());
                }
                SW.SWRowHeaderNocomp(GrdType);
            }
            catch (Exception ex)
            {

                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "EnquiryNo":
                    TxtWoNo.Text = FrmView.listvar;
                    TxtWoDate.Text = FrmView.ListSubVar;
                    TxtWo.Text = FrmView.ListSubVar1;
                    TxtCustPoNo.Text = FrmView.ListSubVar2;
                    TxlItemCode.Text = FrmView.ListSubVar4;
                    break;

                case "DesignNo":
                    TxtSEntry.Text = FrmView.listvar;
                    //TxtWoDate.Text = FrmView.ListSubVar;
                    break;
              
                    
            }
        }
                     
        private void txtreqby_KeyDown(object sender, KeyEventArgs e)
        {
              int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("EmpName");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MacBrkReq");
                    FrmV.Show(this);
                }
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }
            
            e.Handled = true;
        }
        private void txtenqdate_KeyPress(object sender, KeyPressEventArgs e)
        {
           
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        e.Handled = true;
                        //SW.SWDate(keyascii, txtenqdate);
                    }
                    else
                    {
                        e.Handled = true;
                    }
                }
                else
                {
                    e.Handled = true;
                }
            
        }

        private void txtreqby_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("EmpName");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MacBrkReq");
            FrmV.ShowDialog(this);

        }
              
        private void txtreqby_KeyPress(object sender, KeyPressEventArgs e)
        {
            if ((BtnSubmit.Text == "&Submit"))
            {
                Callsearch("EmpName");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MacBrkReq");
                FrmV.Show(this);
                e.Handled = true;
            }
            e.Handled = true;
        }
        
        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                //txtenqdate.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
       }
         private void FrmMacBrkReq_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar == 13)
            {
                SW.SWFormKeyPress(this, e.KeyChar);
            }
            SW.EscapeEvent(this, e);
        }       

        private void txtAccYear_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void txtAccYear_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void txtenqdate_Enter(object sender, EventArgs e)
        {
           
                LblDate.Visible = true;
            
        }

        private void txtenqdate_Leave(object sender, EventArgs e)
        {
           
        }

        private void txtEntryNo_Validated(object sender, EventArgs e)
        {
            if (txtEntryNo.Text != "")
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    
                }
            }
        }


        private void FrmMacBrkReq_FormClosing(object sender, FormClosingEventArgs e)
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
                SW.SetFunctionalrights("Marketing", "Design Register");
                e.Cancel = true;
                SW.SWCallSave(this, "EXIT");
                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {

                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void lblmachelp_Click(object sender, EventArgs e)
        {

        }

        private void TxtSEntry_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSEntry.Text != "")
                {
                    GrdType.Rows.Count = 1;
                    DataTable dt = new DataTable();
                    dt = BL.SelectDesignReg(TxtSEntry.Text, "TextChanged", "", "", "");
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {
                            GrdType.Rows.Add();
                            GrdType[i + 1, 1] = dt.Rows[i]["DesignNo"].ToString();
                            GrdType[i + 1, 2] = Convert.ToDateTime(dt.Rows[i]["DesignDate"]).ToString("dd/MM/yyyy");                      
                        }
                    }
                    SW.SWRowHeaderNocomp(GrdType);
                }
            }
            catch (Exception ex)
            {

                MessageBox.Show(ex.Message.ToString());
            }
        }
       

        private void FrmMacBrkReq_Activated(object sender, EventArgs e)
        {
            try
            {
                MdlAuto.StrUpate = "1";
                MdlAuto.StrDelete = "1";
            }
            catch (Exception ex)
            {

                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEntry_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("DesignNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DesignReg");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {

                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEntry_Enter(object sender, EventArgs e)
        {
            try
            {
                lblshelp.Visible = true;
            }
            catch (Exception ex)
            {

                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEntry_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("DesignNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DesignReg");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }

                e.Handled = true;
            }
            catch (Exception ex)
            {

                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEntry_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("DesignNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DesignReg");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {

                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEntry_Leave(object sender, EventArgs e)
        {
            try
            {
                lblshelp.Visible = false;
            }
            catch (Exception ex)
            {

                MessageBox.Show(ex.Message.ToString());
            }
        }


        private void tabControl1_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (tabControl1.SelectedTab.Text == "Edit")
                {
                    //SW.SWCntrlsClear(this);                    
                    StrAction = "Save";
                    cmbPageSize.SelectedIndex = 0;
                    this.CalculateTotalPages(Convert.ToInt32(cmbPageSize.Text));
                    Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                    TxtPageNo.Text = "1";
                    this.CurrentPageIndex = 1;
                    TxtPageNo.Text = CurrentPageIndex.ToString();
                    FillGrid("FillGrid1");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        SW.SWCntrlsClear(this);                        
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        //CmbBDType.SelectedIndex = 0;
                        //CodeGen();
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

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    int CurrentRow = FlexDwgExcel.Row;
                    int CurrentRow1 = GridQpd.Row;
                    StrAction = "Save";
                    String S = SW.SWGet_Name("QAPApprove", "Tbl_CustPo1Hd", "WoNo", TxtWo.Text);
                    String S1 = SW.SWGet_Name("DrawApprove", "Tbl_CustPo1Hd", "WoNo", TxtWo.Text);
                    //if (S != "Not Applicable" || S1 != "Not Applicable")
                    //{
                    //    if (Convert.ToString(FlexDwgExcel[CurrentRow, 1]) == "")
                    //    {
                    //        if (Convert.ToString(GridQpd[CurrentRow, 1]) == "")
                    //        {
                    //            MessageBox.Show("QAP Attachment Should Not be Empty");
                    //            return;
                    //        }
                    //        MessageBox.Show("Attach Drawing Should Not be Empty");
                    //        return;
                    //    }
                    //    //FlexDwgExcel.Tag = "SSSSOOOO";
                    //    //GridQpd.Tag = "SSSSOOOO";
                    //    else
                    //    {
                    //        if (SW.ValidateForm(this))
                    //        {
                    //            if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    //            {
                    //                ChangeRecord(StrAction);
                    //            }

                    //        }
                    //    }
                    //}
                    //else
                    //{
                        if (SW.ValidateForm(this))
                        {
                            if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                ChangeRecord(StrAction);
                            }

                        }
                    //}
                        
                   
                   
                    
                }
                    
               
                else if (BtnSubmit.Text != "&Submit")
                {
                    int CurrentRow = FlexDwgExcel.Row;
                    int CurrentRow1 = GridQpd.Row;
                    StrAction = "Update";
                     string Approval = "";
                     Approval = SW.SWGet_Name("DrawingNo", "Tbl_ToolApproval", "DrawingNo", txtEntryNo.Text);
                    if (Approval != "")
                    {
                        ChkRev.Visible = true;
                        if (ChkRev.Checked == false)
                        {
                            MessageBox.Show("Please Click the Revision", SW.strCompanyName);
                            return;
                        }
                    }
                    if (ChkRev.Checked == true && TxtRevReason.Text == "")
                    {
                        MessageBox.Show("Revision Reason Should Be Must", SW.strCompanyName);
                        TxtRevReason.Focus();
                        return;
                    }
                    String S = SW.SWGet_Name("QAPApprove", "Tbl_CustPo1Hd", "WoNo", TxtWo.Text);
                    String S1 = SW.SWGet_Name("DrawApprove", "Tbl_CustPo1Hd", "WoNo", TxtWo.Text);
                    //if (S != "Not Applicable" || S1 != "Not Applicable")
                    //{
                    //    FlexDwgExcel.Tag = "SSSSOOOO";
                    //    GridQpd.Tag = "OOOOOOOO";
                    //}
                    //else
                    //{
                    //    FlexDwgExcel.Tag = "OOOOOOOO";
                    //    GridQpd.Tag = "OOOOOOOO";
                    //}
                    //if (S != "Not Applicable" || S1 != "Not Applicable")
                    //{
                    //    if (Convert.ToString(FlexDwgExcel[CurrentRow, 1]) == "")
                    //    {
                    //        if (Convert.ToString(GridQpd[CurrentRow, 1]) == "")
                    //        {
                    //            MessageBox.Show("QAP Attachment Should Not be Empty");
                    //            return;
                    //        }
                    //        MessageBox.Show("Attach Drawing Should Not be Empty");
                    //        return;
                    //    }
                    //    //FlexDwgExcel.Tag = "SSSSOOOO";
                    //    //GridQpd.Tag = "SSSSOOOO";
                    //    else
                    //    {
                    //        if (SW.ValidateForm(this))
                    //        {
                    //            if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    //            {
                    //                ChangeRecord(StrAction);
                    //            }

                    //        }
                    //    }
                    //}
                    //else
                    //{
                        if (SW.ValidateForm(this))
                        {
                            if (SW.SWFlxGridValidate(FlexDwgExcel))
                            {
                                if (SW.SWFlxGridValidate(GridQpd))
                                {
                                    if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                    {
                                        ChangeRecord(StrAction);
                                    }
                                }
                            }
                        }
                    //}
                    //}
                }
               
            }
            catch (Exception ex)
            {

                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void button1_Click(object sender, EventArgs e)
        {
            
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                TxtSEntry.Clear();
                FillGrid("FillGrid");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void DisplaySpecTable(String EntryNo, String FlagType)
        {
            DtData7.Rows.Clear();
            DataTable dt = new DataTable();
            dt = BL.SelectDesignReg(EntryNo, "SelectInnerSetup", "", "", "");
            int row = dt.Rows.Count;
            if (row > 0)
            {
             
                DtData4 = dt.Copy();

                
            }
        }
        public void DisplayDrawingTableNew(String EntryNo, String FlagType)
        {
            DtData7.Rows.Clear();
            DataTable dt = new DataTable();
            dt = BL.SelectDesignReg(EntryNo, "SelectInner", "", "", "");
            int row = dt.Rows.Count;
            if (row > 0)
            {
                
                DtData7 = dt.Copy();

               
            }
        }
        private void GrdType_MouseClick(object sender, MouseEventArgs e)
        {
            try
            {
                int selectedRow = GrdType.Row;
                if (GrdType.MouseRow > 0)
                {
                    if (selectedRow >= 1)
                    {
                        if (GrdType.ColSel == 4)
                        {
                            FrmMacBrkReq_Activated("", e);
                            SW.SetFunctionalrights("Marketing", "Design Register");                         
                            string sp = (Convert.ToString(GrdType[selectedRow, 1]));
                            StrAction = "Update";
                            BtnSubmit.Text = "&Update"; 
                            DisplayHeaderTable(sp, "SelectHd");
                            DisplaySpecTable(sp, "SelectHd");
                            DisplayDrawingTableNew(sp, "SelectHd");
                            DisplayQpdTable(sp, "SelectHd");
                            tabControl1.SelectedTab = Add;                            
                            TxtLocCode.Focus();
                        }
                        else if (GrdType.ColSel == 5)
                        {
                            FrmMacBrkReq_Activated("", e);

                            SW.SetFunctionalrights("Marketing", "Design Register");

                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                    String StrDeleteErrorResult;
                                    DataTable DeleteDtData = new DataTable();
                                    DeleteDtData = BL.SelectDesignReg(Convert.ToString(GrdType[selectedRow, 1]), "Delete", "", "","");
                                    StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                    if (StrDeleteErrorResult == "547")
                                    {
                                        MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                    }
                                    else if (StrDeleteErrorResult == "No Error")
                                    {
                                        MessageBox.Show("Deleted Successfully", SW.strCompanyName);
                                    }
                                    else
                                    {
                                        MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                                    }
                                    SW.SWCntrlsClear(this);

                                    this.CurrentPageIndex = 1;
                                    TxtPageNo.Text = CurrentPageIndex.ToString();
                                    this.CalculateTotalPages(Convert.ToInt32(cmbPageSize.Text));
                                    Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                                    cmbPageSize.SelectedIndex = 1;
                                    cmbPageSize.SelectedIndex = 0;
                                    FillGrid("FillGrid1");
                                    SW.SWFormButtonStatus(this, "Save");
                                 
                              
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

        private void TxtMaintenanceType_DoubleClick(object sender, EventArgs e)
        {
            if (StrAction == "Save")
            {
                Callsearch("MainType");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MacBrkReq");
                FrmV.Show(this);
            }
        }

        private void TxtMaintenanceType_KeyDown(object sender, KeyEventArgs e)
        {

        }

        private void TxtMaintenanceType_Enter(object sender, EventArgs e)
        {
            Label11.Visible = true;
        }

        private void TxtMaintenanceType_Leave(object sender, EventArgs e)
        {
            Label11.Visible = false;
        }

        private void BtnPrevious_Click(object sender, EventArgs e)
        {
            if (this.CurrentPageIndex > 1)
            {
                this.CurrentPageIndex = 1;
                TxtPageNo.Text = CurrentPageIndex.ToString();
                FillGrid("FillGrid1");
            }
        }

        private void BtnFirst_Click(object sender, EventArgs e)
        {
            if (this.CurrentPageIndex > 1)
            {
                this.CurrentPageIndex--;
                TxtPageNo.Text = CurrentPageIndex.ToString();
                FillGrid("FillGrid1");
            }  
        }

        private void BtnNext_Click(object sender, EventArgs e)
        {
            if (this.CurrentPageIndex < this.TotalPage)
            {
                this.CurrentPageIndex++;
                TxtPageNo.Text = CurrentPageIndex.ToString();
                FillGrid("FillGrid1");
            }
        }

        private void BtnLast_Click(object sender, EventArgs e)
        {
            this.CurrentPageIndex = TotalPage;
            TxtPageNo.Text = CurrentPageIndex.ToString();
            FillGrid("FillGrid1");
        }

        private void TxtPageNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.NumbersOnly(TxtPageNo.Text, e);
        }

        private void TxtPageNo_TextChanged(object sender, EventArgs e)
        {
            if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
            {
                SW.PageNovalidate(TxtPageNo, TotalPage, BtnPrevious, BtnFirst, BtnNext, BtnLast);

                if (Convert.ToInt32(TxtPageNo.Text) > TotalPage && TotalPage > 0)
                {
                    MessageBox.Show(" Maximum pages are " + TotalPage + "");
                    this.CurrentPageIndex = 1;
                    TxtPageNo.Text = CurrentPageIndex.ToString();
                }

            }
            else
            {
                TxtPageNo.Clear();
                TxtPageNo.Focus();
            }
        }

        private void TxtPageNo_Validated(object sender, EventArgs e)
        {
            if (Convert.ToDouble(GrdType.Rows.Count) > 2)
            {
                if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
                {
                    SW.PageNovalidate(TxtPageNo, TotalPage, BtnPrevious, BtnFirst, BtnNext, BtnLast);
                }
            }
        }

        private void BtnGo_Click(object sender, EventArgs e)
        {
            if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
            {
                if (Convert.ToInt32(TxtPageNo.Text) - 1 < this.TotalPage)
                {
                    CurrentPageIndex = Convert.ToInt32(TxtPageNo.Text);
                    FillGrid("FillGrid1");
                }
                else
                {
                    MessageBox.Show(" Maximum pages are " + this.TotalPage + "");
                }
            }
            else
            {
                MessageBox.Show("Page Number Should Not be Empty");
            }
        }
        private void CalculateTotalPages(int PageSize)
        {
            dt = BL.SelectMachBreakReq("", "FillGrid", "", "");
            int rowCount = dt.Rows.Count;
            this.TotalPage = rowCount / PageSize;
            if (rowCount % PageSize > 0)
            {
                this.TotalPage += 1;
            }
            else if (rowCount % PageSize == 0)
            {
                this.TotalPage += 1;
            }
        }

        private void cmbPageSize_SelectedIndexChanged(object sender, EventArgs e)
        {

            groupBox1.Visible = true;
            CalculateTotalPages(Convert.ToInt32(cmbPageSize.Text));
            this.CurrentPageIndex = 1;
            Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
            if (this.TotalPage > 0)
            {
                TxtPageNo.Text = "1";
            }
            FillGrid("FillGrid1");
            TxtPageNo_Validated("", e);
            BtnShowAll.Focus();
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            try
            {
                if (TxtSEntry.Text != "")
                {
                    GrdType.Rows.Count = 1;
                    DataTable dt = new DataTable();
                    dt = BL.SelectDesignReg(TxtSEntry.Text, "TextChanged", "", "","");
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {
                            GrdType.Rows.Add();
                            GrdType[i + 1, 1] = dt.Rows[i]["DesignNo"].ToString();
                            GrdType[i + 1, 2] = Convert.ToDateTime(dt.Rows[i]["DesignDate"]).ToString("dd/MM/yyyy");
                            //GrdType[i + 1, "MainCode"] = SW.SWGet_Name("MainName", "Tbl_MainType", "MainCode", dt.Rows[i]["MainCode"].ToString());
                        }
                    }
                    SW.SWRowHeaderNocomp(GrdType);
                }
            }
            catch (Exception ex)
            {

                MessageBox.Show(ex.Message.ToString());
            }
        }

       

        private void TxtMaintenanceType_KeyPress(object sender, KeyPressEventArgs e)
        {
            if ((BtnSubmit.Text == "&Submit" || BtnSubmit.Text == "&Update") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("MainType");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MacBrkReq");
                FrmV.Show(this);
            }
            e.Handled = true;
        }

        private void txtmaccode_DoubleClick(object sender, EventArgs e)
        {
            //if (TxtMaintenanceType.Text != "")
            //{
                if (StrAction == "Save")
                {
                    if (cmbmaintaintype.Text == "Item")
                    {
                        Callsearch("Item");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MacBrkReq");
                        FrmV.ShowDialog(this);
                    }
                    else if (cmbmaintaintype.Text == "Mould")
                    {
                        Callsearch("ItemMould");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MacBrkReq");
                        FrmV.ShowDialog(this);
                    }
                }
            //}            
            //else
            //{
            //    MessageBox.Show("Please Select  Maintenance Category", SW.strCompanyName);
            //}
        }

        private void txtmaccode_Enter(object sender, EventArgs e)
        {
            if (StrAction == "Save")
            {
                lblmachelp.Visible = true;
            } 
        }

        private void txtmaccode_Leave(object sender, EventArgs e)
        {
            if (StrAction == "Save")
            {
                lblmachelp.Visible = false;
            } 
        }

        private void txtmaccode_KeyDown(object sender, KeyEventArgs e)
        {
            //if (TxtMaintenanceType.Text != "")
            //{
                if ((StrAction == "Save") && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        if (cmbmaintaintype.Text == "Item")
                        {
                            Callsearch("Item");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MacBrkReq");
                            FrmV.ShowDialog(this);
                        }
                        else if (cmbmaintaintype.Text == "Mould")
                        {
                            Callsearch("ItemMould");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MacBrkReq");
                            FrmV.ShowDialog(this);
                        }
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
            //}            
            //else
            //{
            //    MessageBox.Show("Please Select  Maintenance Category", SW.strCompanyName);
            //}
        }

        private void txtmaccode_KeyPress(object sender, KeyPressEventArgs e)
        {
            //if (TxtMaintenanceType.Text != "")
            //{
                if ((StrAction == "Save") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (cmbmaintaintype.Text == "Item")
                    {
                        Callsearch("Item");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MacBrkReq");
                        FrmV.ShowDialog(this);
                    }
                    else if (cmbmaintaintype.Text == "Mould")
                    {
                        Callsearch("ItemMould");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MacBrkReq");
                        FrmV.ShowDialog(this);
                    }

                }
            //}            
            //else
            //{
            //    MessageBox.Show("Please Select  Maintenance Category", SW.strCompanyName);
            //}
        }

        private void txtshift_DoubleClick(object sender, EventArgs e)
        {
            //if (TxtMaintenanceType.Text != "")
            //{
                if (StrAction == "Save" || StrAction == "Update")
                {
                    Callsearch("Shift");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MacBrkReq");
                    FrmV.ShowDialog(this);
                }
            //}
            else
            {
                MessageBox.Show("Please Select  Maintenance Category", SW.strCompanyName);
            }
        }

        private void txtshift_Enter(object sender, EventArgs e)
        {
            if (StrAction == "Save")
            {
              //  lblshift.Visible = true;
            } 
        }

        private void txtshift_Leave(object sender, EventArgs e)
        {
            if (StrAction == "Save")
            {
              //  lblshift.Visible = false;
            } 
        }

        private void txtshift_KeyDown(object sender, KeyEventArgs e)
        {
            //if (TxtMaintenanceType.Text != "")
            //{
                if ((StrAction == "Save" || StrAction == "Update") && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Shift");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MacBrkReq");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
            //}
            //else
            //{
            //    MessageBox.Show("Please Select  Maintenance Category", SW.strCompanyName);
            //}
        }

        private void txtshift_KeyPress(object sender, KeyPressEventArgs e)
        {
            //if (TxtMaintenanceType.Text != "")
            //{
            if ((StrAction == "Save" || StrAction == "Update") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Shift");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MacBrkReq");
                FrmV.ShowDialog(this);

            }
            //}
            //else
            //{
            //    MessageBox.Show("Please Select  Maintenance Category", SW.strCompanyName);
            //}
        }

        private void CmbBDType_SelectedValueChanged(object sender, EventArgs e)
        {
            txtnof.Focus();
        }

        private void txtbdtime_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (StrAction == "Save")
                {
                    int keyascii = 0;
                    keyascii = Convert.ToInt32(e.KeyChar);
                    if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                    {
                        if (SW.SWDateChar(keyascii) != 0)
                        {
                            e.Handled = true;
                        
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
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtremarks_KeyDown(object sender, KeyEventArgs e)
        {

        }

    

        private void TxtLocCode_DoubleClick(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if (cmbmaintaintype.Text != "")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MacBrkReq");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    MessageBox.Show("Maintenance Type should not be empty", SW.strCompanyName);
                }
            }
        }

        private void TxtLocCode_Enter(object sender, EventArgs e)
        {
            LblHp.Visible = true;
        }

        private void TxtLocCode_Leave(object sender, EventArgs e)
        {
            LblHp.Visible = false;
        }

        private void TxtLocCode_KeyDown(object sender, KeyEventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    if (cmbmaintaintype.Text != "")
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MacBrkReq");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        MessageBox.Show("Maintenance Type should not be empty", SW.strCompanyName);
                    }
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            }
        }

        private void TxtLocCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (cmbmaintaintype.Text != "")
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MacBrkReq");
                        FrmV.ShowDialog(this);
                        e.Handled = true;
                    }
                    else
                    {
                        MessageBox.Show("Maintenance Type should not be empty", SW.strCompanyName);
                    }
                }
            }
        }

        private void txtremarks_KeyPress(object sender, KeyPressEventArgs e)
        {
            
        }

        private void txtremarks_Validated(object sender, EventArgs e)
        {
         
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("Marketing", "Design Register");
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                    FillGrid("FillGrid1");
                 
                }
            }
            catch (Exception ex)
            {

                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdType_AfterSort(object sender, SortColEventArgs e)
        {
            SW.SWRowHeaderNocomp(GrdType);
            GrdType.Select(1, 1);
        }

        private void txtreqby_Enter(object sender, EventArgs e)
        {
            label21.Visible = true;
        }

        private void txtreqby_Leave(object sender, EventArgs e)
        {
            label21.Visible = false;
        }

        private void txtbdtime_Validating(object sender, CancelEventArgs e)
        {
            
        }

        private void ChkRev_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkRev.Checked == true)
            {


                LblRevNo.Visible = true;
                LblRevDate.Visible = true;
                lblRevReason.Visible = true;
                DpREv.Visible = true;
                txtCustRev.Visible = true;
                TxtRevReason.Visible = true;
                int count = 0;
                SqlConnection con;
                con = SW.SwotConnection();
                con.Open();
                DataSet DS = new DataSet();
                SqlDataAdapter SDA = new SqlDataAdapter("select MAX(CONVERT(numeric(18,0),RevNo)) as 'RevNo' from Tbl_DesignHDRev where DesignNo='" + txtEntryNo.Text + "'", con);
                SDA.Fill(DS, "Tbl_DesignHDRev");
                int row = DS.Tables[0].Rows.Count;
                for (int i = 0; i < row; i++)
                {
                    if (DS.Tables[0].Rows[i]["RevNo"] == DBNull.Value)
                    {
                        count = 1;
                    }
                    else
                    {
                        count = Convert.ToInt32(DS.Tables[0].Rows[i]["RevNo"].ToString());
                        count += 1;
                    }
                }
                txtCustRev.Text = count.ToString();
                con.Close();
                DpREv.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");

            }
            else
            {
                LblRevNo.Visible = false;
                LblRevDate.Visible = false;
                lblRevReason.Visible = false;
                DpREv.Visible = false;
                txtCustRev.Visible = false;
                TxtRevReason.Visible = false;

                SqlConnection con;
                con = SW.SwotConnection();
                con.Open();
                DataSet DS = new DataSet();
                SqlDataAdapter SDA = new SqlDataAdapter("select MAX(CONVERT(numeric(18,0),RevNo)) as 'RevNo' from Tbl_DesignHDRev where DesignNo='" + txtEntryNo.Text + "'", con);
                SDA.Fill(DS, "Tbl_DesignHDRev");
                int row = DS.Tables[0].Rows.Count;
                for (int i = 0; i < row; i++)
                {
                    if (DS.Tables[0].Rows[i]["RevNo"] != DBNull.Value)
                    {
                        txtCustRev.Text = DS.Tables[0].Rows[i]["RevNo"].ToString();
                    }
                    else
                    {
                        txtCustRev.Text = "";
                    }
                }
                txtCustRev.Text = "";
                DpREv.Text = "";
                con.Close();
            }
        }
        private void FillInnerGrid(DataTable DataTab, string st)
        {
            try
            {


                string str = null;
                str = DataTab.ToString();
                if (st == "DtData7")
                {
                    FlexDwgExcel.Rows.Count = 1;
                    int inti = 0;
                    int intj = 0;
                    intj = DataTab.Rows.Count;
                    int intr = 0;
                    intr = 0;
                    for (inti = 0; inti <= intj - 1; inti++)
                    {
                        if ((DtData7.Rows[inti]["PartCode"].ToString() == TxlItemCode.Text) && (DtData7.Rows[inti]["DesignNo"].ToString() == txtEntryNo.Text))
                        {
                            FlexDwgExcel.Rows.Count += 1;
                            FlexDwgExcel[FlexDwgExcel.Rows.Count - 1, 1] = Convert.ToString(DataTab.Rows[inti]["DrawingNo"]);
                            FlexDwgExcel[FlexDwgExcel.Rows.Count - 1, 8] = Convert.ToString(DataTab.Rows[inti]["Path"]);
                            FlexDwgExcel[FlexDwgExcel.Rows.Count - 1, 2] = Convert.ToString(DataTab.Rows[inti]["DrawingRevisionNo"]);
                            if (Convert.ToString(DataTab.Rows[inti]["CreatedDate"]) != "")
                            {
                                FlexDwgExcel[FlexDwgExcel.Rows.Count - 1, 3] = Convert.ToDateTime(DataTab.Rows[inti]["CreatedDate"]).ToString("dd/MM/yyyy");
                            }
                            else
                            {
                                FlexDwgExcel[FlexDwgExcel.Rows.Count - 1, 3] = "";
                            }
                            //FlexDwgExcel[FlexDwgExcel.Rows.Count - 1, 3] = Convert.ToDateTime(DataTab.Rows[inti]["CreatedDate"]).ToString("dd/MM/yyyy");
                            FlexDwgExcel[FlexDwgExcel.Rows.Count - 1, 4] = Convert.ToString(DataTab.Rows[inti]["DrawingOwner"]);
                            FlexDwgExcel[FlexDwgExcel.Rows.Count - 1, 5] = Convert.ToString(DataTab.Rows[inti]["DrawingBy"]);
                            intr += 1;
                        }
                    }
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void FillInnerGridspec(DataTable DataTab, string st)
        {
            try
            {


                string str = null;
                str = DataTab.ToString();
                if (st == "DtData4")
                {
                    FlexSpec.Rows.Count = 1;
                    int inti = 0;
                    int intj = 0;
                    intj = DataTab.Rows.Count;
                    int intr = 0;
                    intr = 0;
                    for (inti = 0; inti <= intj - 1; inti++)
                    {
                        if ((DtData4.Rows[inti]["PartCode"].ToString() == Txtmainner.Text) && (DtData4.Rows[inti]["DesignNo"].ToString() == TxtDesinnner.Text))
                        {
                            FlexSpec.Rows.Count += 1;
                            FlexSpec[FlexSpec.Rows.Count - 1, 1] = Convert.ToString(DataTab.Rows[inti]["DrawingSpecNo"]);
                            FlexSpec[FlexSpec.Rows.Count - 1, 8] = Convert.ToString(DataTab.Rows[inti]["PathSpec"]);
                            FlexSpec[FlexSpec.Rows.Count - 1, 2] = Convert.ToString(DataTab.Rows[inti]["DrawingSpecRevisionNo"]);
                            if (Convert.ToString(DataTab.Rows[inti]["CreatedDateSpec"]) != "")
                            {
                                FlexSpec[FlexSpec.Rows.Count - 1, 3] = Convert.ToDateTime(DataTab.Rows[inti]["CreatedDateSpec"]).ToString("dd/MM/yyyy");
                            }
                            else
                            {
                                FlexSpec[FlexSpec.Rows.Count - 1, 3] = "";
                            }
                            //FlexDwgExcel[FlexDwgExcel.Rows.Count - 1, 3] = Convert.ToDateTime(DataTab.Rows[inti]["CreatedDate"]).ToString("dd/MM/yyyy");
                            FlexSpec[FlexSpec.Rows.Count - 1, 4] = Convert.ToString(DataTab.Rows[inti]["DrawingSpecOwner"]);
                            FlexSpec[FlexSpec.Rows.Count - 1, 5] = Convert.ToString(DataTab.Rows[inti]["DrawingSpecBy"]);
                            intr += 1;
                        }
                    }
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void btnatch_Click(object sender, EventArgs e)
        {
            TxtInnPartCode.Text = txtEntryNo.Text;
            TxtInnEnq.Text = TxlItemCode.Text;
            PalExcel.Visible = true;
            FlexDwgExcel.Visible = true;
            PalExcel.BringToFront();
            FlexDwgExcel.BringToFront();
      
            if (FlexDwgExcel.Rows.Count == 1)
            {
                FlexDwgExcel.Rows.Count = 1;
                FlexDwgExcel.Rows.Count = 2;
            }

            if (BtnSubmit.Text == "&Submit")
            {
                if (DtData7.Rows.Count >= 1)
                {
                    FillInnerGrid(DtData7, "DtData7");
                    if (FlexDwgExcel.Rows.Count == 1)
                    {
                        FlexDwgExcel.Rows.Count = 1;
                        FlexDwgExcel.Rows.Count = 2;
                    }
                }
                else
                {
                    if (FlexDwgExcel.Rows.Count == 1)
                    {
                        FlexDwgExcel.Rows.Count = 1;
                        FlexDwgExcel.Rows.Count = 2;
                    }
                }
            }
            else
            {
                if (DtData7.Rows.Count >= 1)
                {
                    FillInnerGrid(DtData7, "DtData7");
                    if (FlexDwgExcel.Rows.Count == 1)
                    {
                        FlexDwgExcel.Rows.Count = 1;
                        FlexDwgExcel.Rows.Count = 2;
                    }
                }
                else
                {
                    if (FlexDwgExcel.Rows.Count == 1)
                    {
                        FlexDwgExcel.Rows.Count = 1;
                        FlexDwgExcel.Rows.Count = 2;
                    }
                }
            }
            SW.SWRowHeaderNocomp(FlexDwgExcel);
        }

        private void button1_Click_1(object sender, EventArgs e)
        {
            TxtDesinnner.Text = txtEntryNo.Text;
            Txtmainner.Text = TxlItemCode.Text;
            PanelSpec.Visible = true;
            FlexSpec.Visible = true;
            PanelSpec.BringToFront();
            FlexSpec.BringToFront();
            if (BtnSubmit.Text == "&Submit")
            {
                if (DtData4.Rows.Count >= 1)
                {
                    FillInnerGridspec(DtData4, "DtData4");
                }
                else
                {
                    if (FlexSpec.Rows.Count == 1)
                    {
                        FlexSpec.Rows.Count = 1;
                        FlexSpec.Rows.Count = 2;
                    }
                }
            }
            else
            {
                if (DtData4.Rows.Count >= 1)
                {
                    FillInnerGridspec(DtData4, "DtData4");
                }
                else
                {
                    if (FlexSpec.Rows.Count == 1)
                    {
                        FlexSpec.Rows.Count = 1;
                        FlexSpec.Rows.Count = 2;
                    }
                }
            }
            SW.SWRowHeaderNocomp(FlexSpec);
        }
        private void FileCopy(string filepath, string Item)
        {
            try
            {
                if (Convert.ToString(filepath) != "")
                {
                    //BomEnquiry = TxtWoNo.Text;
                    string sp = filepath;
                    string[] sps;
                    sps = sp.Split(".".ToCharArray());
                    string fileName = Item;
                    fileName = fileName.Replace("/", "-");

                    string sourcePath = filepath;
                    string targetPath = System.IO.Path.GetDirectoryName(Application.StartupPath).Replace("bin", "") + "Attached Documents\\DesignRegDrawing";

                    string sourceFile = System.IO.Path.Combine(sourcePath);
                    UplodeFile = System.IO.Path.Combine(sourcePath);
                    string destFile = System.IO.Path.Combine(targetPath, fileName + "." + sps.Last());

                    if (!System.IO.Directory.Exists(targetPath))
                    {
                        System.IO.Directory.CreateDirectory(targetPath);
                    }
                    UplodeFile = destFile;

                    string ExsitFile = System.IO.Path.GetDirectoryName(Application.StartupPath).Replace("bin", "") + "Attached Documents\\DesignRegDrawing\\" + fileName + "." + sps.Last();
                    string File = System.IO.Path.GetFileName(ExsitFile);

                    //if (File == fileName + "." + sps.Last())
                    //{
                    //    try
                    //    {
                    //        System.IO.File.Delete(ExsitFile);
                    //    }
                    //    catch (IOException iox)
                    //    {
                    //        Console.WriteLine(iox.Message);
                    //    }
                    //}
                    System.IO.File.Copy(sourceFile, destFile, true);
                }
            }
            catch (System.IO.IOException e)
            {
                Console.WriteLine(e.Message);
                return;
            }
        }
       
        private void InnerDataDel(DataTable DT1)
        {
            try
            {

                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        string PartCode = TxtInnPartCode.Text;
                        if ((
                            DtData7.Rows[j - 1]["DesignNo"].ToString() == PartCode && DtData7.Rows[j - 1]["PartCode"].ToString() == TxtInnEnq.Text 
                           ))
                        {
                            DtData7.Rows.Remove(DtData7.Rows[j - 1]);
                        }
                        j -= 1;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void btnok_Click(object sender, EventArgs e)
        {
            for (int i = 1; i < FlexDwgExcel.Rows.Count; i++)
            {
                String Path = Convert.ToString(FlexDwgExcel[i, 8]);
                string item = TxtInnPartCode.Text + "/" + TxtInnEnq.Text;
                FileCopy(Path, item);
                FlexDwgExcel[i, 8] = Convert.ToString(UplodeFile);
            }

            int SelectedRow = FlexDwgExcel.Row;
            InnerDataDel(DtData7);
            DataRow DRowUpload = null;
            for (int i = 1; i < FlexDwgExcel.Rows.Count; i++)
            {
                DRow7 = DtData7.NewRow();
                DRow7["DesignNo"] = TxtInnPartCode.Text;
                DRow7["PartCode"] = TxtInnEnq.Text;
                DRow7["DrawingNo"] = Convert.ToString(FlexDwgExcel[i, 1]);
                DRow7["Path"] = Convert.ToString(FlexDwgExcel[i, 8]);
                DRow7["DrawingRevisionNo"] = Convert.ToString(FlexDwgExcel[i, 2]);
                // DRow7["CreatedDate"] = SW.SWDateNow();

                if (Convert.ToString(FlexDwgExcel[i, 3]) != "")
                {
                    DRow7["CreatedDate"] = Convert.ToDateTime(FlexDwgExcel[i, 3]).ToString("dd/MM/yyyy");
                }
                else
                {
                    DRow7["CreatedDate"] = SW.SWDateNow();
                }

                DRow7["DrawingOwner"] = Convert.ToString(FlexDwgExcel[i, 4]);
                DRow7["DrawingBy"] = Convert.ToString(FlexDwgExcel[i, 5]);
                DRow7["SINo"] = Convert.ToInt32(i);
                DtData7.Rows.Add(DRow7);
                DtAllocate7 = DtData7;
            }


            MessageBox.Show("File Uploaded Successfully", SW.strCompanyName);
            PalExcel.Visible = false;
        }

        private void button2_Click(object sender, EventArgs e)
        {
            PalExcel.Visible = false;
            PalExcel.SendToBack();
            FlexDwgExcel.Visible = false;
        }
        private void FileCopy1(string filepath, string Item)
        {
            try
            {
                if (Convert.ToString(filepath) != "")
                {
                    //BomEnquiry = TxtWoNo.Text;
                    string sp = filepath;
                    string[] sps;
                    sps = sp.Split(".".ToCharArray());
                    string fileName = Item;
                    fileName = fileName.Replace("/", "-");

                    string sourcePath = filepath;
                    string targetPath = System.IO.Path.GetDirectoryName(Application.StartupPath).Replace("bin", "") + "Attached Documents\\DesignRegSpec";

                    string sourceFile = System.IO.Path.Combine(sourcePath);
                    UplodeFile = System.IO.Path.Combine(sourcePath);
                    string destFile = System.IO.Path.Combine(targetPath, fileName + "." + sps.Last());

                    if (!System.IO.Directory.Exists(targetPath))
                    {
                        System.IO.Directory.CreateDirectory(targetPath);
                    }
                    UplodeFile = destFile;

                    string ExsitFile = System.IO.Path.GetDirectoryName(Application.StartupPath).Replace("bin", "") + "Attached Documents\\DesignRegSpec\\" + fileName + "." + sps.Last();
                    string File = System.IO.Path.GetFileName(ExsitFile);

                    //if (File == fileName + "." + sps.Last())
                    //{
                    //    try
                    //    {
                    //        System.IO.File.Delete(ExsitFile);
                    //    }
                    //    catch (IOException iox)
                    //    {
                    //        Console.WriteLine(iox.Message);
                    //    }
                    //}
                    System.IO.File.Copy(sourceFile, destFile, true);
                }
            }
            catch (System.IO.IOException e)
            {
                Console.WriteLine(e.Message);
                return;
            }
        }
        private void InnerDataDelSpec(DataTable DT1)
        {
            try
            {

                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        string PartCode = TxtInnPartCode.Text;
                        if ((
                            DtData4.Rows[j - 1]["DesignNo"].ToString() == TxtDesinnner.Text && DtData4.Rows[j - 1]["PartCode"].ToString() == Txtmainner.Text
                           ))
                        {
                            DtData4.Rows.Remove(DtData7.Rows[j - 1]);
                        }
                        j -= 1;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void BtnSpecok_Click(object sender, EventArgs e)
        {

            for (int i = 1; i < FlexSpec.Rows.Count; i++)
            {
                String Path = Convert.ToString(FlexSpec[i, 8]);
                string item = TxtDesinnner.Text + "/" + Txtmainner.Text;
                FileCopy1(Path, item);
                FlexSpec[i, 8] = Convert.ToString(UplodeFile);
            }

            int SelectedRow = FlexSpec.Row;
            InnerDataDelSpec(DtData4);
            DataRow DRowUpload = null;
            for (int i = 1; i < FlexSpec.Rows.Count; i++)
            {
                DRow4 = DtData4.NewRow();
                DRow4["DesignNo"] = TxtDesinnner.Text;
                DRow4["PartCode"] = Txtmainner.Text;
                DRow4["DrawingSpecNo"] = Convert.ToString(FlexSpec[i, 1]);
                DRow4["PathSpec"] = Convert.ToString(FlexSpec[i, 8]);
                DRow4["DrawingSpecRevisionNo"] = Convert.ToString(FlexSpec[i, 2]);
                // DRow7["CreatedDate"] = SW.SWDateNow();

                if (Convert.ToString(FlexSpec[i, 3]) != "")
                {
                    DRow4["CreatedDateSpec"] = Convert.ToDateTime(FlexSpec[i, 3]).ToString("dd/MM/yyyy");
                }
                else
                {
                    DRow4["CreatedDateSpec"] = SW.SWDateNow();
                }

                DRow4["DrawingSpecOwner"] = Convert.ToString(FlexSpec[i, 4]);
                DRow4["DrawingSpecBy"] = Convert.ToString(FlexSpec[i, 5]);
                DRow4["SINo"] = Convert.ToInt32(i);
                DtData4.Rows.Add(DRow4);
                DtAllocate4 = DtData4;
            }


            MessageBox.Show("File Uploaded Successfully", SW.strCompanyName);
            PanelSpec.Visible = false;
        }

        private void BtnCancelSpec_Click(object sender, EventArgs e)
        {
            PanelSpec.Visible = false;
            PanelSpec.SendToBack();
            FlexSpec.Visible = false;
        }

        private void FlexSpec_Click(object sender, EventArgs e)
        {

        }

        private void FlexSpec_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F2)
            {
                if (FlexSpec.Rows.Count > 1)
                {
                    SW.C1RowDelete(FlexSpec);
                    //SW.SWRowHeaderNocomp(FlexUpload);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(FlexSpec);
                //SW.SWRowHeaderNocomp(FlexUpload);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FlexSpec, FlexSpec.Cols.Count, 13);
            }
        }

        private void FlexDwgExcel_Click(object sender, EventArgs e)
        {
            int selectedRow = FlexDwgExcel.Row;
            if (FlexDwgExcel.ColSel == 6)
            {

                //if (Convert.ToString(FlexDwgExcel[selectedRow, 1]) != "")
                //{
                DialogResult result = openFileDialog1.ShowDialog(); // Show the dialog.
                if (result == DialogResult.OK) // Test result.
                {
                    string file = openFileDialog1.FileName;
                    String filename = DialogResult.ToString();
                    FlexDwgExcel[selectedRow, 8] = file;
                    FileExtension = System.IO.Path.GetExtension(Convert.ToString(FlexDwgExcel[selectedRow, 8]));


                }
                //}
            }


            else if (FlexDwgExcel.ColSel == 7)
            {

                //if (Convert.ToString(FlexDwgExcel[selectedRow, 1]) != "")
                //{

                if (Convert.ToString(FlexDwgExcel[selectedRow, 8]) != "")
                {
                    System.Diagnostics.Process.Start(Convert.ToString(FlexDwgExcel[selectedRow, 8]));
                }
                //   }
                //}

            }
        }

        private void FlexDwgExcel_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F2)
            {
                if (FlexDwgExcel.Rows.Count > 1)
                {
                    SW.C1RowDelete(FlexDwgExcel);
                    //SW.SWRowHeaderNocomp(FlexUpload);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(FlexDwgExcel);
                //SW.SWRowHeaderNocomp(FlexUpload);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FlexDwgExcel, FlexDwgExcel.Cols.Count, 13);
            }
        }

        private void TxtWoNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
               {
                   Callsearch("EnquiryNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DesignReg");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtWoNo_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("EnquiryNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DesignReg");
                FrmV.Show(this);
            }
            {
                e.SuppressKeyPress = false;
                e.Handled = true;
            }

            e.Handled = true;
        }

        private void TxtWoNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                  if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("EnquiryNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DesignReg");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtmaccode_TextChanged(object sender, EventArgs e)
        {

        }

        private void FlexSpec_Click_1(object sender, EventArgs e)
        {
            int selectedRow = FlexSpec.Row;
            if (FlexSpec.ColSel == 6)
            {

                //if (Convert.ToString(FlexDwgExcel[selectedRow, 1]) != "")
                //{
                DialogResult result = openFileDialog1.ShowDialog(); // Show the dialog.
                if (result == DialogResult.OK) // Test result.
                {
                    string file = openFileDialog1.FileName;
                    String filename = DialogResult.ToString();
                    FlexSpec[selectedRow, 8] = file;
                    FileExtension = System.IO.Path.GetExtension(Convert.ToString(FlexSpec[selectedRow, 8]));


                }
                //}
            }


            else if (FlexSpec.ColSel == 7)
            {

                //if (Convert.ToString(FlexDwgExcel[selectedRow, 1]) != "")
                //{

                if (Convert.ToString(FlexSpec[selectedRow, 8]) != "")
                {
                    System.Diagnostics.Process.Start(Convert.ToString(FlexSpec[selectedRow, 8]));
                }
                //   }
                //}

            }
        }

        private void FlexDwgExcel_Click_1(object sender, EventArgs e)
        {
            int selectedRow = FlexDwgExcel.Row;
            if (FlexDwgExcel.ColSel == 6)
            {

                //if (Convert.ToString(FlexDwgExcel[selectedRow, 1]) != "")
                //{
                DialogResult result = openFileDialog1.ShowDialog(); // Show the dialog.
                if (result == DialogResult.OK) // Test result.
                {
                    string file = openFileDialog1.FileName;
                    String filename = DialogResult.ToString();
                    FlexDwgExcel[selectedRow, 8] = file;
                    FileExtension = System.IO.Path.GetExtension(Convert.ToString(FlexDwgExcel[selectedRow, 8]));


                }
                //}
            }


            else if (FlexDwgExcel.ColSel == 7)
            {

                //if (Convert.ToString(FlexDwgExcel[selectedRow, 1]) != "")
                //{

                if (Convert.ToString(FlexDwgExcel[selectedRow, 8]) != "")
                {
                    System.Diagnostics.Process.Start(Convert.ToString(FlexDwgExcel[selectedRow, 8]));
                }
                //   }
                //}

            }
        }

        private void GridQpd_Click(object sender, EventArgs e)
        {
            int selectedRow = GridQpd.Row;
            if (GridQpd.ColSel == 6)
            {
                DialogResult result = openFileDialog1.ShowDialog(); // Show the dialog.
                if (result == DialogResult.OK) // Test result.
                {
                    string file = openFileDialog1.FileName;
                    String filename = DialogResult.ToString();
                    GridQpd[selectedRow, 8] = file;
                    FileExtension = System.IO.Path.GetExtension(Convert.ToString(GridQpd[selectedRow, 8]));
                }
            }
            else if (GridQpd.ColSel == 7)
            {

                if (Convert.ToString(GridQpd[selectedRow, 8]) != "")
                {
                    System.Diagnostics.Process.Start(Convert.ToString(GridQpd[selectedRow, 8]));
                }
            }
        }

        private void BtnOkQpd_Click(object sender, EventArgs e)
        {
            for (int i = 1; i < GridQpd.Rows.Count; i++)
            {
                String Path = Convert.ToString(GridQpd[i, 8]);
                string item = TxtDesignQpd.Text + "/" + TxtMatQpd.Text;
                FileCopy(Path, item);
                GridQpd[i, 8] = Convert.ToString(UplodeFile);
            }

            int SelectedRow = GridQpd.Row;
            InnerDataDelete(DtData5);
            DataRow DRowUpload = null;
            for (int i = 1; i < GridQpd.Rows.Count; i++)
            {
                DRow5 = DtData5.NewRow();
                DRow5["DesignNo"] = TxtDesignQpd.Text;
                DRow5["PartCode"] = TxtMatQpd.Text;
                DRow5["QapDrawingNo"] = Convert.ToString(GridQpd[i, 1]);
                DRow5["QapPath"] = Convert.ToString(GridQpd[i, 8]);
                DRow5["QapDrawingRevisionNo"] = Convert.ToString(GridQpd[i, 2]);
                if (Convert.ToString(GridQpd[i, 3]) != "")
                {
                    DRow5["QapCreatedDate"] = Convert.ToDateTime(GridQpd[i, 3]).ToString("dd/MM/yyyy");
                }
                else
                {
                    DRow5["QapCreatedDate"] = SW.SWDateNow();
                }

                DRow5["QapDrawingOwner"] = Convert.ToString(GridQpd[i, 4]);
                DRow5["QapDrawingBy"] = Convert.ToString(GridQpd[i, 5]);
                DRow5["SINo"] = Convert.ToInt32(i);
                DtData5.Rows.Add(DRow5);
                DtAllocate5 = DtData5;
            }


            MessageBox.Show("File Uploaded Successfully", SW.strCompanyName);
            PanelQpd.Visible = false;
        }

        private void BtnCancelQpd_Click(object sender, EventArgs e)
        {
            PanelQpd.Visible = false;
            PanelQpd.SendToBack();
            GridQpd.Visible = false;
        }

        private void BtnQPD_Click(object sender, EventArgs e)
        {
            TxtDesignQpd.Text = txtEntryNo.Text;
            TxtMatQpd.Text = TxlItemCode.Text;
            PanelQpd.Visible = true;
            GridQpd.Visible = true;
            PanelQpd.BringToFront();
            GridQpd.BringToFront();

            if (GridQpd.Rows.Count == 1)
            {
                GridQpd.Rows.Count = 1;
                GridQpd.Rows.Count = 2;
            }

            if (BtnSubmit.Text == "&Submit")
            {
                if (DtData5.Rows.Count >= 1)
                {
                    FillInnerQPD(DtData5, "DtData5");
                    if (GridQpd.Rows.Count == 1)
                    {
                        GridQpd.Rows.Count = 1;
                        GridQpd.Rows.Count = 2;
                    }
                }
                else
                {
                    if (GridQpd.Rows.Count == 1)
                    {
                        GridQpd.Rows.Count = 1;
                        GridQpd.Rows.Count = 2;
                    }
                }
            }
            else
            {
                if (DtData5.Rows.Count >= 1)
                {
                    FillInnerQPD(DtData5, "DtData5");
                    if (GridQpd.Rows.Count == 1)
                    {
                        GridQpd.Rows.Count = 1;
                        GridQpd.Rows.Count = 2;
                    }
                }
                else
                {
                    if (GridQpd.Rows.Count == 1)
                    {
                        GridQpd.Rows.Count = 1;
                        GridQpd.Rows.Count = 2;
                    }
                }
            }
            SW.SWRowHeaderNocomp(GridQpd);
        }


        private void FillInnerQPD(DataTable DataTab, string st)
        {
            try
            {
                string str = null;
                str = DataTab.ToString();
                if (st == "DtData5")
                {
                    GridQpd.Rows.Count = 1;
                    int inti = 0;
                    int intj = 0;
                    intj = DataTab.Rows.Count;
                    int intr = 0;
                    intr = 0;
                    for (inti = 0; inti <= intj - 1; inti++)
                    {
                        if ((DtData5.Rows[inti]["PartCode"].ToString() == TxlItemCode.Text) && (DtData5.Rows[inti]["DesignNo"].ToString() == txtEntryNo.Text))
                        {
                            GridQpd.Rows.Count += 1;
                            GridQpd[GridQpd.Rows.Count - 1, 1] = Convert.ToString(DataTab.Rows[inti]["QapDrawingNo"]);
                            GridQpd[GridQpd.Rows.Count - 1, 8] = Convert.ToString(DataTab.Rows[inti]["QapPath"]);
                            GridQpd[GridQpd.Rows.Count - 1, 2] = Convert.ToString(DataTab.Rows[inti]["QapDrawingRevisionNo"]);
                            if (Convert.ToString(DataTab.Rows[inti]["QapCreatedDate"]) != "")
                            {
                                GridQpd[GridQpd.Rows.Count - 1, 3] = Convert.ToDateTime(DataTab.Rows[inti]["QapCreatedDate"]).ToString("dd/MM/yyyy");
                            }
                            else
                            {
                                GridQpd[GridQpd.Rows.Count - 1, 3] = "";
                            }
                            GridQpd[GridQpd.Rows.Count - 1, 4] = Convert.ToString(DataTab.Rows[inti]["QapDrawingOwner"]);
                            GridQpd[GridQpd.Rows.Count - 1, 5] = Convert.ToString(DataTab.Rows[inti]["QapDrawingBy"]);
                            intr += 1;
                        }
                    }
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void InnerDataDelete(DataTable DT1)
        {
            try
            {

                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        string PartCode = TxtDesignQpd.Text;
                        if ((
                            DtData5.Rows[j - 1]["DesignNo"].ToString() == PartCode && DtData5.Rows[j - 1]["PartCode"].ToString() == TxtMatQpd.Text
                           ))
                        {
                            DtData5.Rows.Remove(DtData5.Rows[j - 1]);
                        }
                        j -= 1;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayQpdTable(String EntryNo, String FlagType)
        {
            DtData5.Rows.Clear();
            DataTable dt = new DataTable();
            dt = BL.SelectDesignReg(EntryNo, "SelectQpd", "", "", "");
            int row = dt.Rows.Count;
            if (row > 0)
            {
                DtData5 = dt.Copy();
            }
        }
       
    }
}
