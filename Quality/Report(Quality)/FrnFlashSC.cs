using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;
using System.Data.OleDb;
using CrystalDecisions.CrystalReports.Engine;
using CrystalDecisions.Shared;
using CrystalDecisions.ReportSource;
using System.Reflection;
using System.Net;
using System.Net.Mail;
using System.Globalization;
using System.IO;
using System.Diagnostics;

namespace SWOT_MFG
{
    public partial class FrnFlashSC : Form
    {
        SWOTCommon SW = new SWOTCommon();
        //SWOTCommonNew SW1 = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        int IntIncNo;
        DataTable Dt2;
        DataRow DRow2;
        DataRow DRow3;
        DataRow DRow4;
        DataRow DRowSl;
        DataRow DRowLotNo;
        DataTable LockDt = new DataTable();
        DataTable DtInsert = new DataTable();
        DataTable DtData1 = new DataTable();
        DataTable DtData3 = new DataTable();
        DataTable DtData4 = new DataTable();
        DataTable DtAllocate = new DataTable();
        DataTable DtAllocate1 = new DataTable();
        DataTable DtAllocate3 = new DataTable();
        DataTable DtAllocate4 = new DataTable();
        DataTable DtAllocateSl = new DataTable();
        DataTable DtLotNo = new DataTable();
        DataTable DtDataLotNo = new DataTable();
        DataTable DtAllocateLotNo = new DataTable();
      
        public FrnFlashSC()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
           
            txtGrn1.ForeColor = Color.Gray;
            txtGrn1.Text = "Press F1 For Help";
            this.txtGrn1.Leave += new System.EventHandler(this.txtGrn1_Leave);
            this.txtGrn1.Enter += new System.EventHandler(this.txtGrn1_Enter);
            txtFlash1.ForeColor = Color.Gray;
            txtFlash1.Text = "Press F1 For Help";
            this.txtFlash1.Leave += new System.EventHandler(this.txtFlash1_Leave);
            this.txtFlash1.Enter += new System.EventHandler(this.txtFlash1_Enter);
        }
        private void Emp1()
        {
           
            if (txtGrn1.Text == "")
            {
                txtGrn1.ForeColor = Color.Gray;
                txtGrn1.Text = "Press F1 For Help";
                this.txtGrn1.Leave += new System.EventHandler(this.txtGrn1_Leave);
                this.txtGrn1.Enter += new System.EventHandler(this.txtGrn1_Enter);
            }
           
        }
      

        private void FrnFlashSC_Load(object sender, EventArgs e)
        {
            try
            {

                CodeGen();
                SW.SWGridColor(GrdSCFlash);
                //SW.SWGridColor(GrdSubCon);
                //SW.SWRowHeaderNo(GrdSubCon);
                SW.SWRowHeaderNo(GrdSCFlash);
                SW.SetFunctionalrights("Quality", "Flash Report");
                SW.SWFormButtonStatus(this, "");
                SW.SWFormColor(this);
                SW.SWLabelColor(this);
                FillGrid1();
                TxtPreBy.Text = MdlAuto.StrUserName;
                //TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                //TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                //if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                //{
                //    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                //}              
                Dpt1.Text = SW.SWDateNow().ToString("dd/MM/yyyy");

            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }
        private void FillGrid1()
        {
            try
            {
                DataTable DT = new DataTable();
                DT = BL.FlashRBTDelete("Fill", "", "", "", MdlAuto.StrAccYear, TxtLocationCode.Text, TxtInspNo.Text);
                //GrdSubCon.DataSource = DT;
                 if (DT.Rows.Count > 0)
                {
                    GrdSubCon.Rows.Count = 1;
                    for (int i = 0; i < DT.Rows.Count; i++)
                    {
                        GrdSubCon.Rows.Add();
                        //GrdSupplier[i + 1, 0] = dt.Rows[i]["SlNo"].ToString();
                        GrdSubCon[i + 1, 1] = DT.Rows[i]["LocationCode"].ToString();
                        GrdSubCon[i + 1, 2] = DT.Rows[i]["FlashNo"].ToString();
                        GrdSubCon[i + 1, 3] = DT.Rows[i]["InspNo"].ToString();
                        GrdSubCon[i + 1, 4] = DT.Rows[i]["GRNNo"].ToString();
                    }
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

        private void txtFlash1_TextChanged(object sender, EventArgs e)
        {

            try
            {

                //GrdRecp1.Rows.Clear();
                DataTable DT = new DataTable();
                DT = BL.FlashRBTDelete("TextChanged", txtFlash1.Text, TxtFrom.Text, TxtTo.Text, MdlAuto.StrAccYear, "", "");
                if (DT.Rows.Count > 0)
                {
                    GrdSubCon.Rows.Count = 1;
                    for (int i = 0; i < DT.Rows.Count; i++)
                    {
                        GrdSubCon.Rows.Add();
                        //GrdSupplier[i + 1, 0] = dt.Rows[i]["SlNo"].ToString();
                        GrdSubCon[i + 1, 1] = DT.Rows[i]["LocationCode"].ToString();
                        GrdSubCon[i + 1, 2] = DT.Rows[i]["FlashNo"].ToString();
                        GrdSubCon[i + 1, 3] = DT.Rows[i]["InspNo"].ToString();
                        GrdSubCon[i + 1, 4] = DT.Rows[i]["GRNNo"].ToString();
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

        private void FrnFlashSC_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar == 13)
                {
                    SW.SWFormKeyPress(this, e.KeyChar);
                }
                SW.EscapeEvent(this, e);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }
        public void ChangeRecord(String StrAction)
        {
            try
            {
                String Flagtype = "";
                if (StrAction == "Save")
                {
                    Flagtype = "Insert";
                    InsertTable(Flagtype);
                }
                else if (StrAction == "Update")
                {
                    Flagtype = "Update";
                    InsertTable(Flagtype);
                }
                else if (StrAction == "Delete")
                {
                    Flagtype = "Delete";
                    InsertTable(Flagtype);
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }
        private void CodeGen()
        {
            try
            {
                IntIncNo = SW.SWGetMaxCode("Tbl_FlashSCRbtHD", "IncNo", "", "", "", "");
                TxtFlashCode.Text = "F" + Convert.ToString(String.Format("{0:D3}", IntIncNo));
                TxtAccyear.Text = MdlAuto.StrAccYear;


                //if (TxtLocationCode.Text != "")
                //{
                //    IntIncNo = SW.SWGetMaxCode1("Tbl_FlashSCRbtHD", "IncNo", "LocationCode", TxtLocationCode.Text, "Accyr", SWOT_MFG.MdlAuto.StrAccYear);
                //    TxtFlashCode.Text = "SCIN" + Convert.ToString(String.Format("{0:D5}", IntIncNo));
                //    Dpt1.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                //    ////   DTP1.Value = DateTime.Now;
                //    if (SW.SWValidateDate(Convert.ToDateTime(Dpt1.Text).ToString("MM/dd/yyyy")) == false)
                //    {
                //        Dpt1.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                //    }
                //    TxtAccyear.Text = Convert.ToString(SW.STGenAccYear());
                //}
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }

        }
        private void InsertTable(String Flagtype)
        {
            try
            {
                if (StrAction == "Save")
                {
                    CodeGen();
                }              
                DataRow DRow = null;
                DataTable Dt2 = new DataTable();

                DataTable DtInsert = new DataTable();
                DataTable DtData = new DataTable();
                DataTable DtAllocate = new DataTable();
                DtAllocate.Rows.Clear();
                DtData.Columns.Add(new DataColumn("Problemdefectseen", typeof(String)));
                DtData.Columns.Add(new DataColumn("OCC", typeof(String)));
                DtData.Columns.Add(new DataColumn("SINO", typeof(int)));                          
                for (int i = 0; i < GrdSCFlash.RowCount - 1; i++)
                {
                    DRow = DtData.NewRow();
                    DRow["Problemdefectseen"] = Convert.ToString(GrdSCFlash.Rows[i].Cells[0].Value);
                    DRow["OCC"] = Convert.ToString(GrdSCFlash.Rows[i].Cells[1].Value);               
                    DRow["SINO"] = Convert.ToInt32(i + 1);
                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;
                }
            string ChkFlagnew;
            if (ChkNew1.Checked == true)
            {
                ChkFlagnew = "1";
            }
            else
            {
                ChkFlagnew = "0";                      
            }
            string ChkFlag;
           if (ChkRpt.Checked == true)
            {
                ChkFlag = "1";
            }
            else
            {
                ChkFlag = "0";                             
            }
          string ChkFlag1;
         if (ChkReptAI.Checked == true)
            {
                ChkFlag1 = "1";
            }
            else
            {
                ChkFlag1 = "0";                             
            }
       string ChkFlag2;
      if (ChkSendBack.Checked == true)
            {
                ChkFlag2 = "1";
            }
            else
            {
                ChkFlag2 = "0";                             
            }
                 string ChkFlag3;
         if (ChkPlease.Checked == true)
            {
                ChkFlag3 = "1";
            }
            else
            {
                ChkFlag3 = "0";                             
            }
                string ChkFlag4;
        if (ChkAccep.Checked == true)
            {
                ChkFlag4 = "1";
            }
            else
            {
                ChkFlag4 = "0";                             
            }
              string ChkFlag5;
         if (ChkRej.Checked == true)
            {
                ChkFlag5 = "1";
            }
            else
            {
                ChkFlag5 = "0";                             
            }
                string ChkFlag6 ;
         if (ChkRewk.Checked == true)
            {
                ChkFlag6 = "1";
            }
            else
            {
                ChkFlag6 = "0";                             
            }


                 DtInsert =BL.GetFlashRbt(TxtFlashCode.Text,Dpt1.Text,TxtLocationCode.Text,TxtLocationName.Text,TxtInspNo.Text,Dpt2.Text,SWOT_MFG.MdlAuto.StrAccYear,IntIncNo.ToString(),TxtGrnNo.Text,TxtGrnDt.Text,TxtSCCode.Text,
                     TxtSCName.Text, TxtCategory.Text,TxtPartCode.Text, TxtPartName.Text,TxtUom.Text,TxtRej.Text, TxtRew.Text, TxtSampQty.Text,TxtPreBy.Text,TxtAppBy.Text,ChkFlagnew,ChkFlag,ChkFlag1,ChkFlag2,ChkFlag3,
                      ChkFlag4,ChkFlag5,ChkFlag6,TxtRemarks.Text,SWOT_MFG.MdlAuto.StrUserName,(Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")),"","",Flagtype, DtAllocate,"");

                ErrorResult = BL.checkErrorinDatatable(DtInsert);
                if (ErrorResult == "No Error")
                {
                  MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                  
                    SW.SetFunctionalrights("Quality", "Flash Report");
                    SW.SWFormButtonStatus(this, StrAction);
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                    TxtFlashCode.ReadOnly = true;                 
                    DtData.Rows.Clear();
                    CodeGen();
                    GrdSCFlash.Rows.Clear();
                    SW.SWCntrlsClear(this);                
                }
                else
                {
                    MessageBox.Show("Error Result :" + ErrorResult.ToString());
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }                           
        }
        public void Callsearch(String _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "SCInsp":
                        SW.SWComSearch("select InspNo,GRNNo,SCCode,SCName,ProdCode,ProdName from Tbl_SCInspHD where Accyr='" + SWOT_MFG.MdlAuto.StrAccYear + "'", "SCInsp", "InspNo", "GRNNo", this, "where", "Inspection No", "GRN No", "Desc", "SCCode", "SubCotrator Code", "SCName", "SubCotrator Name", "ProdCode", "Prod Code", "ProdName", "Prod Name", "", "", "", 0, "");                  
                        break;

                    case "InsBy":
                        SW.SWComSearch("select DISTINCT EmployeeCode,EmployeeName  from Tbl_EmployeeMaster", "InsBy", "EmployeeCode", "EmployeeName", this, "", "Employee Code", "Employee Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "AppBy":
                        SW.SWComSearch("select DISTINCT EmployeeCode,EmployeeName  from Tbl_EmployeeMaster", "AppBy", "EmployeeCode", "EmployeeName", this, "", "Employee Code", "Employee Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "Location":
                        /// SW.SWComSearch("select distinct LocationCode,LocationName from Tbl_Location", "Location", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        String StrSql = "SELECT distinct A.LocationCode , B.LocationName FROM UserLocation A JOIN Tbl_Location B ON A.LocationCode = B.LocationCode WHERE A.UserName= '" + MdlAuto.StrUserName + "'";
                        SW.SWComSearch(StrSql,"Location", "A.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "ASC", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;  
                    case "FlashNo":
                                     
                       SW.SWComSearch("select Flashno,FlashDt,InspNo,GRNNo from Tbl_FlashSCRbtHD where FlashDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "FlashNo", "Flashno", "FlashDt", this, "where", "Flash Code", "FlashDate", "Desc", "InspNo", "Inspection No", "GRNNo", "GRN No", "", "", "", "", "", "", "", 0, "");                         
                       
                        break;

                    case "Grn1":
                        SW.SWComSearch("select distinct a.GRNNo,a.GRNDt from Tbl_FlashSCRbtHD a where a.Accyr='" + SWOT_MFG.MdlAuto.StrAccYear + "'  and a.FlashDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Grn1", "a.GRNNo", "a.GRNDt", this, "where", "GRN No", "GRN Date", "Desc", "", "", "", " ", "", "", "", " ", "", " ", "", 0, "");
                                      
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                    case "SCInsp":
                        TxtInspNo.Text = FrmView.listvar;
                        TxtGrnNo.Text = FrmView.ListSubVar;
                        TxtSCCode.Text = FrmView.ListSubVar1;
                        TxtSCName.Text = FrmView.ListSubVar2;
                        TxtPartCode.Text = FrmView.ListSubVar3;
                        TxtPartName.Text = FrmView.ListSubVar4;
                        //Dpt2.Text = FrmView.ListSubVar;
                        //GrdSCFlash.Rows.Count = 1;
                    DataTable dts=new DataTable();
                    dts = BL.FlashRBTDelete("Inspection", "", "", "", MdlAuto.StrAccYear, TxtLocationCode.Text, FrmView.listvar);
                    if (dts.Rows.Count > 0)
                    {

                                TxtRej.Text = dts.Rows[0]["RejctQty"].ToString();
                                TxtRew.Text = dts.Rows[0]["ReworkQty"].ToString();
                                TxtUom.Text = dts.Rows[0]["UOM"].ToString();
                                TxtCategory.Text = dts.Rows[0]["Category"].ToString();
                                //TxtPartName.Text = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", FrmViewNew.ListSubVar2);
                                //TxtSCName.Text = SW.SWGet_Name("PartyName", "Tbl_VendorHd", "PartyCode", FrmViewNew.ListSubVar1);
                                Dpt2.Text = dts.Rows[0]["InspDt"].ToString();
                                TxtGrnDt.Text = dts.Rows[0]["GRNDt"].ToString();
                                TxtSampQty.Text = dts.Rows[0]["SampleQty"].ToString(); 
                               
                    }
                        
                        break;

                    case "Location":
                        TxtLocationCode.Text = FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar;
                        TxtInspNo.Focus();
                        break;               
                              
                    case "InsBy":
                        TxtPreBy.Text = FrmView.ListSubVar;
                        TxtAppBy.Focus();
                        break;

                    case "AppBy":
                        TxtAppBy.Text = FrmView.ListSubVar;
                        TxtRemarks.Focus();
                        break;
                    //case "Location":
                    //    TxtLocationCode.Text = FrmView.listvar;
                    //    TxtLocationName.Text = FrmView.ListSubVar;
                    //    TxtGrnNo.Focus();
                    //    break;
                    case "FlashNo":
                        txtFlash1.Text = FrmView.listvar;                                        
                        break;                   
                    case "Grn1":
                        txtGrn1.Text = FrmView.listvar;
                        break; 
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
       
        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FlashSC");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_Enter(object sender, EventArgs e)
        {
            LabLocation.Visible = true;
        }

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FlashSC");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FlashSC");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            LabLocation.Visible = false;
            CodeGen();
        }

       
     

        private void TxtRew_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("SCQUT");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FlashSC");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtRew_Enter(object sender, EventArgs e)
        {
            //label16.Visible = true;
        }

        private void TxtRew_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("SCQUT");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FlashSC");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtRew_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("SCQUT");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FlashSC");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtRew_Leave(object sender, EventArgs e)
        {
            //label16.Visible = false;
        }

        private void TxtPreBy_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("InsBy");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FlashSC");
                FrmV.Show(this);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtPreBy_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int KeyDown = (int)Keys.F1;
                if ((int)e.KeyCode == KeyDown)
                {
                    Callsearch("InsBy");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FlashSC");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtPreBy_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                Callsearch("InsBy");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FlashSC");
                FrmV.Show(this);
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtPreBy_Enter(object sender, EventArgs e)
        {
            LblHelpApp.Visible = true;
        }

        private void TxtPreBy_Leave(object sender, EventArgs e)
        {
            LblHelpApp.Visible = false;
        }

        private void TxtAppBy_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("AppBy");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FlashSC");
                FrmV.Show(this);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtAppBy_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int KeyDown = (int)Keys.F1;
                if ((int)e.KeyCode == KeyDown)
                {
                    Callsearch("AppBy");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FlashSC");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtAppBy_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                Callsearch("AppBy");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FlashSC");
                FrmV.Show(this);
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void button1_Click(object sender, EventArgs e)
        {
            try
            {
               
                txtFlash1.Clear();
                txtGrn1.Clear();  
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                }              
                txtGrn1.ForeColor = Color.Gray;
                txtGrn1.Text = "Press F1 For Help";
                this.txtGrn1.Leave += new System.EventHandler(this.txtGrn1_Leave);
                this.txtGrn1.Enter += new System.EventHandler(this.txtGrn1_Enter);
                //txtFlash1.ForeColor = Color.Gray;
                //txtFlash1.Text = "Press F1 For Help";
                this.txtFlash1.Leave += new System.EventHandler(this.txtFlash1_Leave);
                this.txtFlash1.Enter += new System.EventHandler(this.txtFlash1_Enter);
                FillGrid1();
                txtFlash1.Focus();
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
                  StrAction = "Save";
               }
                                    
                else
                {
                    StrAction = "Update";                                    
                }
                if (TxtLocationCode.Text == "")
                {
                    MessageBox.Show("Location Code should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtLocationCode.Focus();
                }
                //if (SW.ValidateForm(this))
                //{
                if (SW.SWGridValidate(GrdSCFlash))
                {                      
                            if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                ChangeRecord(StrAction);
                            }
                        //}
                        else
                        {
                            //MessageBox.Show("Please Justify the Rejection Qty is Rework Qty or Scrab Qty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                            return;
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
                    SW.SetFunctionalrights("Quality", "Flash Report");
                    SW.SWFormButtonStatus(this, StrAction);
                    DtData1.Rows.Clear();
                    GrdSCFlash.Rows.Clear();                               
                    SW.SWCntrlsClear(this);                
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                  
                    TxtLocationCode.Focus();
                    CodeGen();
                    //digit();
                   //spBy.Text = MdlAuto.StrUserName;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtFlash1_Enter(object sender, EventArgs e)
        {
            if (txtFlash1.Text == "Press F1 For Help")
            {
                txtFlash1.Text = "";
                txtFlash1.ForeColor = Color.Black;
            }
        }

        private void txtFlash1_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("FlashNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FlashSC");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                  
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void txtFlash1_KeyUp(object sender, KeyEventArgs e)
        {

        }

        private void txtFlash1_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("FlashNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FlashSC");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                txtFlash1.Clear();
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void txtFlash1_Leave(object sender, EventArgs e)
        {
            if (txtFlash1.Text.Length == 0)
            {
                txtFlash1.Text = "Press F1 For Help";
                txtFlash1.ForeColor = Color.LightGray;
            }
        }


      
   

        private void txtGrn1_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Grn1");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FlashSC");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                    txtGrn1.Clear();
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void txtGrn1_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Grn1");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FlashSC");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                txtFlash1.Clear();
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void txtGrn1_Enter(object sender, EventArgs e)
        {
            if (txtGrn1.Text == "Press F1 For Help")
            {
                txtGrn1.Text = "";
                txtGrn1.ForeColor = Color.Black;
            }
        }

        private void txtGrn1_Leave(object sender, EventArgs e)
        {
            if (txtGrn1.Text.Length == 0)
            {
                txtGrn1.Text = "Press F1 For Help";
                txtGrn1.ForeColor = Color.LightGray;
            }
        }

        public void DisplayHeaderTable(String FlashNo)
        {
            try
            {
                int CurrentRow = GrdSubCon.Row;
                DataTable DT = new DataTable();
                DT = BL.FlashRBTDelete("SelectHD", FlashNo, "", "", "", "", "");
                if (DT.Rows.Count > 0)
                {
                    tbRec.SelectedTab = Add;
                    TxtLocationCode.Text = DT.Rows[0]["LocationCode"].ToString();
                    TxtLocationName.Text = DT.Rows[0]["LocationName"].ToString();
                    TxtFlashCode.Text = DT.Rows[0]["FlashNo"].ToString();
                    Dpt1.Text = (Convert.ToDateTime(DT.Rows[0]["FlashDt"]).ToString("dd/MM/yyyy"));
                    TxtInspNo.Text = DT.Rows[0]["InspNo"].ToString();
                    Dpt2.Text = DT.Rows[0]["InspDt"].ToString();
                    TxtGrnNo.Text = DT.Rows[0]["GRNNo"].ToString();                
                    TxtGrnDt.Text = DT.Rows[0]["GRNDt"].ToString();
                    TxtSCCode.Text = DT.Rows[0]["SCCode"].ToString();
                    TxtSCName.Text = DT.Rows[0]["SCName"].ToString();
                    TxtAccyear.Text = DT.Rows[0]["Accyr"].ToString();
                    TxtPartCode.Text = DT.Rows[0]["ProdCode"].ToString();
                    TxtPartName.Text = DT.Rows[0]["ProdName"].ToString();
                    TxtCategory.Text = DT.Rows[0]["Category"].ToString();
                    TxtUom.Text = DT.Rows[0]["UOM"].ToString();
                    TxtRej.Text = DT.Rows[0]["RejctQty"].ToString();
                    TxtRew.Text = DT.Rows[0]["ReworkQty"].ToString();
                    TxtSampQty.Text = DT.Rows[0]["SampleQty"].ToString();
                    TxtPreBy.Text = DT.Rows[0]["PreparedBy"].ToString();
                    TxtAppBy.Text = DT.Rows[0]["AccptBy"].ToString();
                    TxtRemarks.Text = DT.Rows[0]["Remarks"].ToString();
                    //TxtLocationCode.Text = DT.Rows[0]["LocationCode"].ToString();
                    //TxtLocationName.Text = DT.Rows[0]["LocationName"].ToString();
                    String ChkFlagnew;
                    ChkFlagnew = Convert.ToString(DT.Rows[0]["Chk1New"].ToString());
                    if (Convert.ToString(ChkFlagnew) == Convert.ToString("1"))
                    {
                        ChkNew1.Checked = true;
                    }
                    else
                    {
                        ChkNew1.Checked = false;
                    }
                    String ChkFlag;
                    ChkFlag = Convert.ToString(DT.Rows[0]["ChkRpt"].ToString());
                    if (Convert.ToString(ChkFlag) == Convert.ToString("1"))
                    {
                        ChkRpt.Checked = true;
                    }
                    else
                    {
                        ChkRpt.Checked = false;
                    }
                    String ChkFlag1;
                    ChkFlag1=Convert.ToString(DT.Rows[0]["ChkReptAI"].ToString());
                    if (Convert.ToString(ChkFlag1) == Convert.ToString("1"))
                    {
                        ChkReptAI.Checked = true;
                    }
                    else
                    {
                        ChkReptAI.Checked = false;
                    }                                  
                    String ChkFlag2;
                    ChkFlag2 = Convert.ToString(DT.Rows[0]["ChkSendBack"].ToString());
                    if (Convert.ToString(ChkFlag2) == Convert.ToString("1"))
                    {
                        ChkSendBack.Checked = true;
                    }
                    else
                    {
                        ChkSendBack.Checked = false;
                    }
                    String ChkFlag3;
                    ChkFlag3 = Convert.ToString(DT.Rows[0]["ChkPlease"].ToString());
                    if (Convert.ToString(ChkFlag3) == Convert.ToString("1"))
                    {
                        ChkPlease.Checked = true;
                    }
                    else
                    {
                        ChkPlease.Checked = false;
                    }
                    String ChkFlag4;
                    ChkFlag4 = Convert.ToString(DT.Rows[0]["ChkAccep"].ToString());
                    if (Convert.ToString(ChkFlag4) == Convert.ToString("1"))
                    {
                        ChkAccep.Checked = true;
                    }
                    else
                    {
                        ChkAccep.Checked = false;
                    }
                    String ChkFlag5;
                    ChkFlag5 = Convert.ToString(DT.Rows[0]["ChkRej"].ToString());
                    if (Convert.ToString(ChkFlag5) == Convert.ToString("1"))
                    {
                        ChkRej.Checked = true;
                    }
                    else
                    {
                        ChkRej.Checked = false;
                    }
                    String ChkFlag6;
                    ChkFlag6 = Convert.ToString(DT.Rows[0]["ChkRewk"].ToString());
                    if (Convert.ToString(ChkFlag6) == Convert.ToString("1"))
                    {
                        ChkRewk.Checked = true;
                    }
                    else
                    {
                        ChkRewk.Checked = false;
                    } 
                   
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void DisplayDtTable(String FlashNo)
        {
            try
            {
                int CurrentRow = GrdSubCon.Row;
                DataTable dt = new DataTable();
                dt = BL.FlashRBTDelete("SelectDt", FlashNo, "", "", "", "", "");
                int row = dt.Rows.Count;
                if (row > 0)
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdSCFlash.Rows.Add();
                        GrdSCFlash.Rows[i].Cells[0].Value = dt.Rows[i]["Problem/defect seen"].ToString();
                        GrdSCFlash.Rows[i].Cells[1].Value = dt.Rows[i]["OCC"].ToString();
                       
                    }
                    //GrdSCFlash.Rows[i].Cells[0].ReadOnly = true;
                    //GrdSCFlash.Rows[i].Cells[1].ReadOnly = true;
                }   
                    }                
            
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdEFlash_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            //try
            //{
            //    if (Convert.ToString(GrdEFlash.CurrentRow.Cells["FlashNo"].Value) != "" || Convert.ToString(GrdEFlash.CurrentRow.Cells["FlashNo"].Value) != null)
            //    {
            //        if (GrdEFlash.CurrentCell.ColumnIndex == 7)
            //        {
                     
            //            StrAction = "Update";
            //            BtnSubmit.Text = "&Update";

            //            SW.SetFunctionalrights("Quality", "Flash Report");
            //            SW.SWFormButtonStatus(this, StrAction);
            //            string sp = Convert.ToString(GrdEFlash.CurrentRow.Cells["FlashNo"].Value);
            //            string[] sps;
            //            sps = sp.Split("/".ToCharArray());
            //            TxtInspNo.Text = sps[0].Substring(Convert.ToInt32(TxtLocationCode.Text.Length));
            //            //TxtAccYear.Text = sps[1];
            //            DisplayHeaderTable(Convert.ToString(GrdEFlash.CurrentRow.Cells["FlashNo"].Value));
            //            DisplayDtTable(Convert.ToString(GrdEFlash.CurrentRow.Cells["FlashNo"].Value));                   
            //            tbRec.SelectedTab = Add;
            //            TxtInspNo.Focus();
            //        }
            //        else if (GrdEFlash.CurrentCell.ColumnIndex == 8)
            //        {
                        
            //            StrAction = "Delete";

            //            SW.SetFunctionalrights("Quality", "Flash Report");
            //            SW.SWFormButtonStatus(this, StrAction);
            //            if (MdlAuto.StrDelete == "0")
            //            {
            //                MessageBox.Show("Delete Not Allowed", SW.strCompanyName);
            //                return;
            //            }

            //            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
            //            {


            //                String StrDeleteErrorResult;
            //                DataTable DeleteDtData = new DataTable();
            //                DeleteDtData = BL.FlashRBTDelete("Delete", Convert.ToString(GrdEFlash.CurrentRow.Cells["FlashNo"].Value), "", "", "");
            //                StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
            //                if (StrDeleteErrorResult == "547")
            //                {
            //                    MessageBox.Show("Referance Key Error", SW.strCompanyName);
            //                }
            //                else if (StrDeleteErrorResult == "No Error")
            //                {
            //                    MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
            //                    FillGrid1();
            //                }
            //                else
            //                {
            //                    MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
            //                }

            //                SW.SWCntrlsClear(this);
            //                if (TxtLocationCode.Text == "")
            //                {
            //                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
            //                }
            //                //TxtInspBy.Text = MdlAuto.StrUserName;
            //                FillGrid1();
            //                CodeGen();

            //            }

            //        }
            //    }
            //}
            //catch (Exception ex)
            //{
            //    System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            //    System.Diagnostics.StackFrame sf = st.GetFrame(0);
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void button2_Click(object sender, EventArgs e)
        {
            Emp();
            SFill();
            Emp1();
        }
        private void Emp()
        {
           
            if (txtFlash1.Text == "Press F1 For Help")
            {
                txtFlash1.Text = "";
            }
            
            if (txtGrn1.Text == "Press F1 For Help")
            {
                txtGrn1.Text = "";
            }
          
        }
        private void SFill()
        {
            try
            {

                //GrdRecp1.Rows.Clear();
                DataTable DT = new DataTable();
                DT = BL.FlashRBTDelete("TextChanged", txtFlash1.Text, TxtFrom.Text, TxtTo.Text, MdlAuto.StrAccYear, "", "");
                if (DT.Rows.Count > 0)
                {
                    GrdSubCon.Rows.Count = 1;
                    for (int i = 0; i < DT.Rows.Count; i++)
                    {
                        GrdSubCon.Rows.Add();
                        //GrdSupplier[i + 1, 0] = dt.Rows[i]["SlNo"].ToString();
                        GrdSubCon[i + 1, 1] = DT.Rows[i]["LocationCode"].ToString();
                        GrdSubCon[i + 1, 2] = DT.Rows[i]["FlashNo"].ToString();
                        GrdSubCon[i + 1, 3] = DT.Rows[i]["InspNo"].ToString();
                        GrdSubCon[i + 1, 4] = DT.Rows[i]["GRNNo"].ToString();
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

       

        private void TxtInspNo_DoubleClick_1(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("SCInsp");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FlashSC");
                    FrmV.Show(this);
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtInspNo_Enter_1(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(LblS4, LblDate, 0);
                LblIns.Visible = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtInspNo_KeyDown_1(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("SCInsp");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FlashSC");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                    e.Handled = true;
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtInspNo_KeyPress_1(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("SCInsp");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FlashSC");
                    FrmV.Show(this);
                    e.Handled = true;

                    e.Handled = true;
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtInspNo_Leave_1(object sender, EventArgs e)
        {
            try
            {
                LblIns.Visible = false;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtGrnNo_DoubleClick_1(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("SCGrn");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FlashSC");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtGrnNo_Enter_1(object sender, EventArgs e)
        {
            LblHelp.Visible = true;
        }

        private void TxtGrnNo_KeyDown_1(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("SCGrn");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FlashSC");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtGrnNo_KeyPress_1(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("SCGrn");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FlashSC");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtGrnNo_Leave_1(object sender, EventArgs e)
        {
            LblHelp.Visible = false;
        }

        private void TxtPartCode_DoubleClick_1(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("SCItem");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FlashSC");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPartCode_Enter_1(object sender, EventArgs e)
        {
            //label11.Visible = true;
        }

        private void TxtPartCode_KeyDown_1(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("SCItem");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FlashSC");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPartCode_KeyPress_1(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("SCItem");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FlashSC");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPartCode_Leave_1(object sender, EventArgs e)
        {
            //label11.Visible = false;
        }

        private void GrdSCFlash_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdSCFlash.RowCount > 1)
                {
                    LblDelRow.Visible = true;
                }
                else
                {
                    LblDelRow.Visible = false;
                }
                LblInsRow.Visible = true;
                GrdSCFlash.ReadOnly = false;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void GrdSCFlash_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdSCFlash.RowCount > 1)
                {
                    LblDelRow.Visible = true;
                }
                else
                {
                    LblDelRow.Visible = false;
                }
                LblInsRow.Visible = false;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void GrdSCFlash_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.F2)
                {
                    SW.STRowDelete(GrdSCFlash);
                }
                if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdSCFlash.Rows.Insert(GrdSCFlash.CurrentRow.Index, DataGrid);
                }
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdSCFlash, 0, 13);
                }
                SW.SWRowHeaderNo(GrdSCFlash);
                SW.CopyAndPaste(GrdSCFlash, e);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void GrdSCFlash_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            //try
            //{
            //    SW.SWRowHeaderNo(GrdSCFlash);
            //}
            //catch (Exception Ex)
            //{
            //    MessageBox.Show(Ex.Message.ToString());
            //}
        }

       

        private void GrdSubCon_Click_1(object sender, EventArgs e)
        {
            int selectedRow = GrdSubCon.Row;
            if (GrdSubCon.MouseRow > 0)
            {
                if (Convert.ToString(GrdSubCon[selectedRow, 2]) != "")
                {
                    if (GrdSubCon.ColSel == 5)
                    {

                        string sp = (Convert.ToString(GrdSubCon[selectedRow, 2]));
                        string[] no = sp.Split('/');
                        txtFlash1.Text = no[0].Substring(no[0].Length - 3, 3);
                        //TxtAccyear.Text = no[1];
                        DisplayHeaderTable(sp);
                        DisplayDtTable(sp);
                        BtnSubmit.Text = "&Update";
                        tbRec.SelectedTab = Add;
                        SW.SWFormButtonStatus(this, "Update");


                    }

                    else if (GrdSubCon.ColSel == 6)
                    {
                        GrdSubCon.Col = 1;

                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.FlashRBTDelete("Delete", GrdSubCon[selectedRow, 2].ToString(), "", "", "", "", "");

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

                            FillGrid1();
                            SW.SWCntrlsClear(this);
                            SW.SWFormButtonStatus(this, "Save");
                            BtnSubmit.Text = "&Submit";
                            StrAction = "Save";

                        }
                    }


                }
                SW.SWRowHeaderNocomp(GrdSubCon);
            }

        }

        private void TxtLocationCode_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtLocationCode_DoubleClick_1(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FlashSC");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_KeyDown_1(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FlashSC");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_KeyPress_1(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FlashSC");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_Enter_1(object sender, EventArgs e)
        {
            LabLocation.Visible = true;
        }

        private void TxtLocationCode_Leave_1(object sender, EventArgs e)
        {
            LabLocation.Visible = false;
            CodeGen();
        }

        private void TxtInspNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("SCInsp");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FlashSC");
                    FrmV.Show(this);
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtInspNo_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(LblS4, LblDate, 0);
                LblIns.Visible = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtInspNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("SCInsp");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FlashSC");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                    e.Handled = true;
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtInspNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("SCInsp");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FlashSC");
                    FrmV.Show(this);
                    e.Handled = true;

                    e.Handled = true;
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtInspNo_Leave(object sender, EventArgs e)
        {
            try
            {
                LblIns.Visible = false;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void BtnSubmit_Click_1(object sender, EventArgs e)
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
                }
                if (TxtLocationCode.Text == "")
                {
                    MessageBox.Show("Location Code should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtLocationCode.Focus();
                }
                if (TxtInspNo.Text == "")
                {
                    MessageBox.Show("InspectionNo should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtInspNo.Focus();
                    return;
                }
                if (TxtAppBy.Text == "")
                {
                    MessageBox.Show("Approved By should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtAppBy.Focus();
                    return;
                }
                if (TxtPreBy.Text == "")
                {
                    MessageBox.Show("Prepared By should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtPreBy.Focus();
                    return;
                }
                if (TxtGrnNo.Text == "")
                {
                    MessageBox.Show("GrnNo should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtGrnNo.Focus();
                    return;
                }
                if (TxtSCCode.Text == "")
                {
                    MessageBox.Show("Suppliercode should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtSCCode.Focus();
                    return;
                }
                if (TxtPartCode.Text == "")
                {
                    MessageBox.Show("ProductCode should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtPartCode.Focus();
                    return;
                }
                if (Dpt1.Text == "")
                {
                    MessageBox.Show("FlashDate should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    Dpt1.Focus();
                    return;
                }
                else
                {

                    //if (SW.ValidateForm(this))
                    //{
                       
                            if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                ChangeRecord(StrAction);
                            }                  
                        
                    }
                //}

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnCancel_Click_1(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SetFunctionalrights("Quality", "Flash Report");
                    SW.SWFormButtonStatus(this, StrAction);
                    DtData1.Rows.Clear();
                    GrdSCFlash.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";

                    TxtLocationCode.Focus();
                    CodeGen();
                    //digit();
                    //spBy.Text = MdlAuto.StrUserName;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtFlash1_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("FlashNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FlashSC");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtFlash1_Enter_1(object sender, EventArgs e)
        {
            if (txtFlash1.Text == "Press F1 For Help")
            {
                txtFlash1.Text = "";
                txtFlash1.ForeColor = Color.Black;
            }
        }

        private void txtFlash1_KeyDown_1(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("FlashNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FlashSC");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;

                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void txtFlash1_KeyPress_1(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("FlashNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FlashSC");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                txtFlash1.Clear();
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void txtFlash1_Leave_1(object sender, EventArgs e)
        {
            if (txtFlash1.Text.Length == 0)
            {
                txtFlash1.Text = "Press F1 For Help";
                txtFlash1.ForeColor = Color.LightGray;
            }
        }

        private void txtGrn1_KeyDown_1(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Grn1");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FlashSC");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                    txtGrn1.Clear();
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void txtGrn1_KeyPress_1(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Grn1");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FlashSC");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                txtFlash1.Clear();
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void txtGrn1_Enter_1(object sender, EventArgs e)
        {
            if (txtGrn1.Text == "Press F1 For Help")
            {
                txtGrn1.Text = "";
                txtGrn1.ForeColor = Color.Black;
            }
        }

        private void txtGrn1_Leave_1(object sender, EventArgs e)
        {
            if (txtGrn1.Text.Length == 0)
            {
                txtGrn1.Text = "Press F1 For Help";
                txtGrn1.ForeColor = Color.LightGray;
            }
        }

        private void tbRec_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (tbRec.SelectedTab.Text == "Edit")
                {
                    SW.SWCntrlsClear(this);
                    SW.SWRowHeaderNocomp(GrdSubCon);
                    GrdSubCon.Rows.Count = 1;
                    FillGrid1();
                    if (Convert.ToDouble(GrdSubCon.Rows.Count) > 1)
                    {
                        txtFlash1.Clear();
                        FillGrid1();
                    }
                    else
                    {

                        FillGrid1();
                    }
                    CodeGen();
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        //GrdTDSEstimation.Rows.Clear();
                        SW.SWCntrlsClear(this);
                        StrAction = "Save";
                        CodeGen();
                    }
                }
                SW.SWRowHeaderNocomp(GrdSubCon);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), Convert.ToString(SW.UserName));
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSubCon_Click(object sender, EventArgs e)
        {
            //int selectedRow = GrdSubCon.Row;
            //if (GrdSubCon.MouseRow > 0)
            //{
            //    if (Convert.ToString(GrdSubCon[selectedRow, 2]) != "")
            //    {
            //        if (GrdSubCon.ColSel == 5)
            //        {

            //            string sp = (Convert.ToString(GrdSubCon[selectedRow, 2]));
            //            string[] no = sp.Split('/');
            //            txtFlash1.Text = no[0].Substring(no[0].Length - 3, 3);
            //            //TxtAccyear.Text = no[1];
            //            DisplayHeaderTable(sp);
            //            DisplayDtTable(sp);
            //            BtnSubmit.Text = "&Update";
            //            tbRec.SelectedTab = Add;
            //            SW.SWFormButtonStatus(this, "Update");


            //        }

            //        else if (GrdSubCon.ColSel == 6)
            //        {
            //            GrdSubCon.Col = 1;

            //            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
            //            {
            //                String StrDeleteErrorResult;
            //                DataTable DeleteDtData = new DataTable();
            //                DeleteDtData = BL.FlashRBTDelete("Delete", GrdSubCon[selectedRow, 2].ToString(), "", "", "", "", "");

            //                StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
            //                if (StrDeleteErrorResult == "547")
            //                {
            //                    MessageBox.Show("Referance Key Error", SW.strCompanyName);
            //                }
            //                else if (StrDeleteErrorResult == "No Error")
            //                {
            //                    MessageBox.Show("Deleted Successfully", SW.strCompanyName);
            //                }
            //                else
            //                {
            //                    MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
            //                }

            //                FillGrid1();
            //                SW.SWCntrlsClear(this);
            //                SW.SWFormButtonStatus(this, "Save");
            //                BtnSubmit.Text = "&Submit";
            //                StrAction = "Save";

            //            }
            //        }


            //    }
            //    SW.SWRowHeaderNocomp(GrdSubCon);
            //}
        }

        private void button1_Click_1(object sender, EventArgs e)
        {
            try
            {

                txtFlash1.Clear();
                txtGrn1.Clear();
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                }
                txtGrn1.ForeColor = Color.Gray;
                txtGrn1.Text = "Press F1 For Help";
                this.txtGrn1.Leave += new System.EventHandler(this.txtGrn1_Leave);
                this.txtGrn1.Enter += new System.EventHandler(this.txtGrn1_Enter);
                //txtFlash1.ForeColor = Color.Gray;
                //txtFlash1.Text = "Press F1 For Help";
                this.txtFlash1.Leave += new System.EventHandler(this.txtFlash1_Leave);
                this.txtFlash1.Enter += new System.EventHandler(this.txtFlash1_Enter);
                FillGrid1();
                txtFlash1.Focus();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void button2_Click_1(object sender, EventArgs e)
        {
            Emp();
            SFill();
            Emp1();
        }

        private void txtGrn1_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Grn1");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FlashSC");
                FrmV.Show(this);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void GrdSubCon_MouseClick(object sender, MouseEventArgs e)
        {
            int selectedRow = GrdSubCon.Row;
            if (GrdSubCon.MouseRow > 0)
            {
                if (Convert.ToString(GrdSubCon[selectedRow, 2]) != "")
                {
                    if (GrdSubCon.ColSel == 5)
                    {

                        string sp = (Convert.ToString(GrdSubCon[selectedRow, 2]));
                        string[] no = sp.Split('/');
                        txtFlash1.Text = no[0].Substring(no[0].Length - 3, 3);
                        //TxtAccyear.Text = no[1];
                        DisplayHeaderTable(sp);
                        DisplayDtTable(sp);
                        BtnSubmit.Text = "&Update";
                        tbRec.SelectedTab = Add;
                        SW.SWFormButtonStatus(this, "Update");


                    }

                    else if (GrdSubCon.ColSel == 6)
                    {
                        GrdSubCon.Col = 1;

                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.FlashRBTDelete("Delete", GrdSubCon[selectedRow, 2].ToString(), "", "", "", "", "");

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

                            FillGrid1();
                            SW.SWCntrlsClear(this);
                            SW.SWFormButtonStatus(this, "Save");
                            BtnSubmit.Text = "&Submit";
                            StrAction = "Save";

                        }
                    }


                }
                SW.SWRowHeaderNocomp(GrdSubCon);
            }

        }

        private void TxtAppBy_DoubleClick_1(object sender, EventArgs e)
        {
            try
            {
                Callsearch("AppBy");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FlashSC");
                FrmV.Show(this);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtAppBy_Enter(object sender, EventArgs e)
        {

        }

        private void TxtAppBy_KeyDown_1(object sender, KeyEventArgs e)
        {
            try
            {
                int KeyDown = (int)Keys.F1;
                if ((int)e.KeyCode == KeyDown)
                {
                    Callsearch("AppBy");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FlashSC");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtAppBy_KeyPress_1(object sender, KeyPressEventArgs e)
        {

            try
            {
                Callsearch("AppBy");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FlashSC");
                FrmV.Show(this);
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtAppBy_Leave(object sender, EventArgs e)
        {

        }
          
        }



    }

