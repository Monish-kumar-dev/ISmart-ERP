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
    public partial class FrmPartSubmissionWarranty : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction;
        DataTable dt = new DataTable();

        int i;
        
        string ErrorResult, StrErrorResult;
        int IncNo;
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
        public FrmPartSubmissionWarranty()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private void FrmPartSubmissionWarrant_Load(object sender, EventArgs e)
        {
            SW.SWGridColor(GrdPartSubWarrant);
            SW.SWRowHeaderNo(GrdPartSubWarrant);
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");
            TxtLocationCode.Focus();
            FillGrid();
            //CodeGen();
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            //try
            //{
            //    if (BtnSubmit.Text == "&Submit")
            //    {
            //        StrAction = "Save";
            //    }
            //    else
            //    {
            //        StrAction = "Update";
            //    }
            //    if (TxtLocationCode.Text == "")
            //    {
            //        MessageBox.Show("Location Should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
            //        TxtLocationCode.Focus();
            //    }
            //    else
            //    {
            //        if (SW.ValidateForm(this))
            //        {
                       
            //                if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
            //                {
            //                    ChangeRecord(StrAction);
            //                }
                        
            //        }
            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }
        private void CodeGen()
        {
            if (BtnSubmit.Text == "&Submit")
            {
                IncNo = SW.SWGetMaxCode("Tbl_PartSubWarranty", "IncNo", "LocationCode", "AccYear", MdlAuto.StrAccYear,TxtLocationCode.Text);
                TxtEntryNo.Text = Convert.ToString(String.Format("{0:D5}", IncNo));
                TxtEntryDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                TxtAccYear.Text = MdlAuto.StrAccYear;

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

        private void InsertTable(string FlagType)
        {
           int SafetyYes = 0, SafetyNo = 0, Dimensional = 0, Material = 0, Appearance = 0, InitialSub = 0, EnggChanges = 0, Tooling=0,
           Correction = 0, ToolingInactive = 0, CnangeToOption = 0, SubSupplier = 0, ChangeInPart = 0, PartsProduced = 0, Others = 0, NoteYes=0,
           NoteNo = 0, NoteYes1 = 0, NoteNo1 = 0, DimenMeasure = 0, MaterialFunction = 0, AppearCriteria = 0, Statistical = 0, SubYes = 0, SubNo=0,
           Level1 = 0, Level2 = 0, Level3 = 0, Level4 = 0, Level5 = 0, Approval = 0, Rejected = 0, Other = 0, intrim=0;
            DataTable DtInsert = new DataTable();
           string com = TxtLocationCode.Text + TxtEntryNo.Text + '/' + TxtAccYear.Text;
            if (CbxSafetyYes.Checked == true)
            {
                SafetyYes = 1;
            }
            if (CbxSafetyNo.Checked == true)
            {
                SafetyNo = 1;
            }
            if (CbxDimensional.Checked == true)
            {
                Dimensional = 1;
            }         
            if (CbxMaterial.Checked == true)
            {
                Material = 1;
            }
            if (CbxAppearance.Checked == true)
            {
                Appearance = 1;
            }           
            if (CbxInitialSub.Checked == true)
            {
                InitialSub = 1;
            }
            if (CbxEnggChanges.Checked == true)
            {
                EnggChanges = 1;
            }
            if (CbxTooling.Checked == true)
            {
                Tooling = 1;
            }
            if (CbxCorrection.Checked == true)
            {
                Correction = 1;
            }
            if (CbxToolingInactive.Checked == true)
            {
                ToolingInactive = 1;
            }
            if (CbxCnangeToOption.Checked == true)
            {
                CnangeToOption = 1;
            }
            if (CbxSubSupplier.Checked == true)
            {
                SubSupplier = 1;
            }
              if (CbxChangeInPart.Checked == true)
            {
                ChangeInPart = 1;
            }
            if (CbxPartsProduced.Checked == true)
            {
                PartsProduced = 1;
            }
            if (CbxOthers.Checked == true)
            {
                Others = 1;
            }
            if (CbxNoteYes.Checked == true)
            {
                NoteYes = 1;
            }
            if (CbxNoteNo.Checked == true)
            {
                NoteNo = 1;
            }
            if (CbxNoteYes1.Checked == true)
            {
                NoteYes1 = 1;
            }
            if (CbxNoteNo1.Checked == true)
            {
                NoteNo1 = 1;
            }
            if (CbxDimenMeasure.Checked == true)
            {
                DimenMeasure = 1;
            }
            if (CbxMaterialFunction.Checked == true)
            {
                MaterialFunction = 1;
            }
            if (CbxAppearCriteria.Checked == true)
            {
                AppearCriteria = 1;
            }
            if (CbxStatistical.Checked == true)
            {
                Statistical = 1;
            }
            if (CbxSubYes.Checked == true)
            {
                SubYes = 1;
            }
             if (CbxSubNo.Checked == true)
            {
                SubNo = 1;
            }
             if (CbxLevel1.Checked == true)
             {
                 Level1 = 1;
             }
             if (CbxLevel2.Checked == true)
             {
                 Level2 = 1;
             } 
            if (CbxLevel3.Checked == true)
             {
                 Level3 = 1;
             }
             if (CbxLevel4.Checked == true)
             {
                 Level4 = 1;
             }
             if (CbxLevel5.Checked == true)
             {
                 Level5 = 1;
             }


             if (ChkApproval.Checked == true)
             {
                 Approval = 1;
             }
             if (ChkRejected.Checked == true)
             {
               Rejected = 1;
             }
             if (ChkOther.Checked == true)
             {
                 Other = 1;
             }
             if (Chkintrim.Checked == true)
             {
                 intrim = 1;
             }

             DtInsert = BL.PartSubWarranty(TxtLocationCode.Text +""+ TxtEntryNo.Text + '/' + TxtAccYear.Text,Convert.ToInt16(TxtEntryNo.Text), TxtAccYear.Text, TxtEntryDate.Text, TxtPartNo.Text, TxtPartName.Text,
                 TxtAddEnggChange.Text,TxtShownDarwNo.Text,TxtCheckAidNo.Text,TxtEnggDrawLevel.Text,TxtPurOrderNo.Text,TxtEnggChangeLevel.Text,TxtSafetyDated.Text,
                 TxtEnggDated.Text,TxtWeight.Text,TxtAidDated.Text,TxtSuppName.Text,TxtSuppAddress.Text,TxtCity.Text,TxtState.Text,TxtZip.Text,TxtCustName.Text,
                 TxtBuyerCode.Text,TxtApplication.Text,TxtMold.Text,RtbExplanation.Text,TxtPrintName.Text,Txttitle.Text,TxtPhoneNo.Text,TxtFaxNo.Text,
                 SafetyYes , SafetyNo , Dimensional, Material, Appearance , InitialSub , EnggChanges , Tooling ,
                 Correction , ToolingInactive , CnangeToOption, SubSupplier , ChangeInPart , PartsProduced , Others , NoteYes ,
                 NoteNo , NoteYes1 , NoteNo1 , DimenMeasure , MaterialFunction , AppearCriteria , Statistical , SubYes , SubNo ,
                 Level1, Level2, Level3, Level4, Level5, SWOT_MFG.MdlAuto.StrUserName, FlagType, TxtLocationCode.Text, Approval, Rejected, Other,
                 intrim, TxtCustPrintName.Text, TxtCustomerDate.Text);

            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                TxtPartNo.Focus();
                FillGrid();
                CodeGen();
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }

        private void FillGrid()
        {
            GrdPartSubWarrant.Rows.Clear();
            DataSet DS = new DataSet();
            DS = BL.SelectPartSubWarranty("", "EditFill");
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GrdPartSubWarrant.Rows.Add();
                    GrdPartSubWarrant.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["EntryNo"].ToString();
                    GrdPartSubWarrant.Rows[i].Cells[1].Value = DS.Tables[0].Rows[i]["EntryDate"].ToString();
                    GrdPartSubWarrant.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["PartNo"].ToString();
                    GrdPartSubWarrant.Rows[i].Cells[3].Value = DS.Tables[0].Rows[i]["PartName"].ToString();
                }
            }
        }


        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {

                    case "Part":
                        SW.SWComSearch("Select distinct b.ItemCode,a.ItemName,b.CustomerCode,c.CustomerName from Tbl_ItemHd a,Tbl_NpdPartMaster b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and b.CustomerCode=c.CustomerCode and b.ItemCode not in (select distinct d.PartNo from Tbl_PartSubWarranty d where b.ItemCode=d.PartNo)", "Part", "b.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Asc", "b.CustomerCode", "Customer Code", "c.CustomerName", "Customer Name", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "EditEntryNo":
                        SW.SWComSearch("select distinct EntryNo,EntryDate,PartNo,PartName from Tbl_PartSubWarranty", "EditEntryNo", "EntryNo", "EntryDate", this, "", "Entry No", "Entry Date", "Asc", "PartNo", "Part No", "PartName", "Part Name", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Supplier":
                        SW.SWComSearch("select distinct PartyCode,PartyName from Tbl_VendorHd ", "Supplier", "PartyCode", "PartyName", this, "", "Supplier Code", "Supplier Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "Location":
                        SW.SWComSearch("select distinct LocationCode,LocationName from Tbl_Location", "Location", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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
                    case "Part":
                        TxtPartNo.Text = FrmView.listvar;
                        TxtPartName.Text = FrmView.ListSubVar;
                        break;
                    case "EditEntryNo":
                        //TxtSEntryno.Text = FrmView.listvar;
                        TxtEntryno1.Text = FrmView.listvar;

                        break;
                    case "Supplier":

                        TxtSuppName.Text = FrmView.ListSubVar;
                        break;
                    case "Location":
                        TxtLocationCode.Text = FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar;
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
    

        public void DisplayHeaderTable(String EntryNo)
        {
            DataSet DS = new DataSet();
            DS = BL.SelectPartSubWarranty(EntryNo, "SelectHd");
            if (DS.Tables[0].Rows.Count > 0)
            {

                TxtLocationCode.Text = DS.Tables[0].Rows[0]["LocationCode"].ToString();
                TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                TxtEntryDate.Text = Convert.ToDateTime(DS.Tables[0].Rows[0]["EntryDate"]).ToString("dd/MM/yyyy");
               TxtPartNo.Text =DS.Tables[0].Rows[0]["PartNo"].ToString();
               TxtPartName.Text=DS.Tables[0].Rows[0]["PartName"].ToString();
               TxtAddEnggChange.Text = DS.Tables[0].Rows[0]["AddEnggChange"].ToString();
               TxtShownDarwNo.Text = DS.Tables[0].Rows[0]["ShownDarwNo"].ToString();
               TxtCheckAidNo.Text = DS.Tables[0].Rows[0]["CheckAidNo"].ToString();
               TxtEnggDrawLevel.Text = DS.Tables[0].Rows[0]["EnggDrawLevel"].ToString();
               TxtPurOrderNo.Text = DS.Tables[0].Rows[0]["PurOrderNo"].ToString();
               TxtEnggChangeLevel.Text = DS.Tables[0].Rows[0]["EnggChangeLevel"].ToString();
               TxtSafetyDated.Text = Convert.ToDateTime(DS.Tables[0].Rows[0]["SafetyDated"]).ToString("dd/MM/yyyy");
               TxtEnggDated.Text = Convert.ToDateTime(DS.Tables[0].Rows[0]["EnggDated"]).ToString("dd/MM/yyyy");
               TxtWeight.Text = DS.Tables[0].Rows[0]["Weight"].ToString();
               TxtAidDated.Text = Convert.ToDateTime(DS.Tables[0].Rows[0]["AidDated"]).ToString("dd/MM/yyyy");
               TxtSuppName.Text = DS.Tables[0].Rows[0]["SuppName"].ToString();
               TxtSuppAddress.Text = DS.Tables[0].Rows[0]["SuppAddress"].ToString();
                TxtCity.Text =DS.Tables[0].Rows[0]["City"].ToString();
                TxtState.Text =DS.Tables[0].Rows[0]["State"].ToString();
                TxtZip.Text =DS.Tables[0].Rows[0]["Zip"].ToString();
                TxtCustName.Text = DS.Tables[0].Rows[0]["CustName"].ToString();
                TxtBuyerCode.Text = DS.Tables[0].Rows[0]["BuyerCode"].ToString();
                TxtApplication.Text = DS.Tables[0].Rows[0]["Application"].ToString();
                TxtMold.Text = DS.Tables[0].Rows[0]["Mold"].ToString();
                RtbExplanation.Text = DS.Tables[0].Rows[0]["Explanation"].ToString();
                TxtPrintName.Text = DS.Tables[0].Rows[0]["PrintName"].ToString();
                Txttitle.Text = DS.Tables[0].Rows[0]["title"].ToString();
                TxtPhoneNo.Text = DS.Tables[0].Rows[0]["PhoneNo"].ToString();
                TxtFaxNo.Text = DS.Tables[0].Rows[0]["FaxNo"].ToString();
                TxtCustPrintName.Text = DS.Tables[0].Rows[0]["PrintCustomer"].ToString();
                TxtCustomerDate.Text = Convert.ToDateTime(DS.Tables[0].Rows[0]["CustomerDate"]).ToString("dd/MM/yyyy");
                if (DS.Tables[0].Rows[0]["SafetyYes"].ToString() == "1")
                {
                    CbxSafetyYes.Checked = true;
                }
                if (DS.Tables[0].Rows[0]["SafetyNo"].ToString() == "1")
                {
                    CbxSafetyNo.Checked = true;
                     
                }
                if (DS.Tables[0].Rows[0]["Dimensional"].ToString() == "1")
                {
                    CbxDimensional.Checked = true;
                     
                }
                if (DS.Tables[0].Rows[0]["Material"].ToString() == "1")
                {
                    CbxMaterial.Checked = true;
                     
                }
                if (DS.Tables[0].Rows[0]["Appearance"].ToString() == "1")
                {
                    CbxAppearance.Checked = true;              
                }
                if (DS.Tables[0].Rows[0]["InitialSub"].ToString() == "1")
                {
                    CbxInitialSub.Checked = true;

                }
                if (DS.Tables[0].Rows[0]["EnggChanges"].ToString() == "1")
                {
                    CbxEnggChanges.Checked = true;

                }
                if (DS.Tables[0].Rows[0]["Tooling"].ToString() == "1")
                {
                    CbxTooling.Checked = true;

                }
                if (DS.Tables[0].Rows[0]["Correction"].ToString() == "1")
                {
                    CbxCorrection.Checked= true;
      
                }
                if (DS.Tables[0].Rows[0]["ToolingInactive"].ToString() == "1")
                {
                    CbxToolingInactive.Checked = true;
                
                }
                if (DS.Tables[0].Rows[0]["CnangeToOption"].ToString() == "1")
                {
                    CbxCnangeToOption.Checked = true;
             
                }
                if (DS.Tables[0].Rows[0]["SubSupplier"].ToString() == "1")
                {
                    CbxSubSupplier.Checked = true;
             
                }
                if (DS.Tables[0].Rows[0]["ChangeInPart"].ToString() == "1")
                {
                    CbxChangeInPart.Checked = true;
               
                }
                if (DS.Tables[0].Rows[0]["PartsProduced"].ToString() == "1")
                {
                    CbxPartsProduced.Checked = true;
         
                }
                if (DS.Tables[0].Rows[0]["Others"].ToString() == "1")
                {
                    CbxOthers.Checked = true;
                     
                }
                if (DS.Tables[0].Rows[0]["NoteYes"].ToString() == "1")
                {
                    CbxNoteYes.Checked = true;
                   
                }
                if (DS.Tables[0].Rows[0]["NoteNo"].ToString() == "1")
                {
                    CbxNoteNo.Checked = true;
                     
                }
                if (DS.Tables[0].Rows[0]["NoteYes1"].ToString() == "1")
                {
                    CbxNoteYes1.Checked = true;
                   
                }
                if (DS.Tables[0].Rows[0]["NoteNo1"].ToString() == "1")
                {
                    CbxNoteNo1.Checked = true;
                 
                }
                if (DS.Tables[0].Rows[0]["DimenMeasure"].ToString() == "1")
                {
                    CbxDimenMeasure.Checked = true;
                  
                }
                if (DS.Tables[0].Rows[0]["MaterialFunction"].ToString() == "1")
                {
                    CbxMaterialFunction.Checked = true;
                
                }
                if (DS.Tables[0].Rows[0]["AppearCriteria"].ToString() == "1")
                {
                    CbxAppearCriteria.Checked = true;
                  
                }
                if (DS.Tables[0].Rows[0]["Statistical"].ToString() == "1")
                {
                    CbxStatistical.Checked = true;
                  
                }
                if (DS.Tables[0].Rows[0]["SubYes"].ToString() == "1")
                {
                    CbxSubYes.Checked = true;
                  
                }
                if (DS.Tables[0].Rows[0]["SubNo"].ToString() == "1")
                {
                    CbxSubNo.Checked = true;
                 
                }
                if (DS.Tables[0].Rows[0]["Level1"].ToString() == "1")
                {
                    CbxLevel1.Checked = true;
                  
                }
                if (DS.Tables[0].Rows[0]["Level2"].ToString() == "1")
                {
                    CbxLevel2.Checked = true;
                 
                }
                if (DS.Tables[0].Rows[0]["Level3"].ToString() == "1")
                {
                    CbxLevel3.Checked = true;
                 
                }
                if (DS.Tables[0].Rows[0]["Level4"].ToString() == "1")
                {
                    CbxLevel4.Checked = true;
                  
                }
                if (DS.Tables[0].Rows[0]["Level5"].ToString() == "1")
                {
                    CbxLevel5.Checked = true;
                
                }



                if (DS.Tables[0].Rows[0]["Rejected"].ToString() == "1")
                {
                    ChkRejected.Checked = true;

                }
                if (DS.Tables[0].Rows[0]["Other"].ToString() == "1")
                {
                    ChkOther.Checked = true;

                }
                if (DS.Tables[0].Rows[0]["intrim"].ToString() == "1")
                {
                    Chkintrim.Checked = true;

                }
                if (DS.Tables[0].Rows[0]["Approval"].ToString() == "1")
                {
                    ChkApproval.Checked = true;

                }
               

            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            //try
            //{
            //    StrAction = "Cancel";
            //    if (SW.SWCallSave(this, StrAction))
            //    {
            //        StrAction = "Cancel";
            //        SW.SWFormButtonStatus(this, StrAction);
            //        SW.SWCntrlsClear(this);
            //        StrAction = "Save";
            //        TxtPartNo.Focus();
            //        FillGrid();
            //       // CodeGen();
            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                //TxtSEntryno.Clear();
                TxtEntryno1.Clear();
                FillGrid(); 
                //TxtSEntryno.Focus();
                TxtEntryno1.Focus();

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdPartSubWarrant_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdPartSubWarrant.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdPartSubWarrant.CurrentCell.ColumnIndex == 4)
                    {
                        FrmPartSubmissionWarrant_Activated("", e);
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        String[] Sps = Convert.ToString(GrdPartSubWarrant.CurrentRow.Cells[0].Value).Split('/');
                        //TxtEntryNo.Text = Sps[0];
                        TxtAccYear.Text = Sps[1];
                        TxtEntryNo.Text = Sps[0].Substring(Sps[0].Length - 5, 5); ;
                        DisplayHeaderTable(Convert.ToString(GrdPartSubWarrant.CurrentRow.Cells[0].Value));
                        TblPartSubWarrant.SelectedTab = Add;
                       

                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GrdPartSubWarrant.CurrentCell.ColumnIndex == 5)
                    {
                        FrmPartSubmissionWarrant_Activated("", e);
                        //if (MdlAuto.StrDelete == "0")
                        //{
                        //    MessageBox.Show("Delete not allow", CompanyName);
                        //    return;
                        //}

                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.DeletePartSubWarranty(Convert.ToString(GrdPartSubWarrant.CurrentRow.Cells[0].Value), "Delete");
                            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                            if (StrDeleteErrorResult == "547")
                            {
                                MessageBox.Show("Referance Key Error", SW.strCompanyName);
                            }
                            else if (StrDeleteErrorResult == "No Error")
                            {
                                MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                //TxtSEntryno.Clear();
                                TxtEntryno1.Clear();

                                FillGrid();
                            }
                            else
                            {
                                MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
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

        private void GrdPartSubWarrant_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdPartSubWarrant);
        }

        private void GrdPartSubWarrant_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdPartSubWarrant);
        }

        private void FrmPartSubmissionWarrant_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                e.Cancel = true;
                BtnCancel_Click("Cancel", e);
                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmPartSubmissionWarrant_KeyPress(object sender, KeyPressEventArgs e)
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

        private void FrmPartSubmissionWarrant_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
             //   Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsTIS", "Parent", "Part Submission Warrant", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
             //   Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsTIS", "Parent", "Part Submission Warrant", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp1 == "")
                {
                    MdlAuto.StrDelete = "0";
                }
                else
                {
                    MdlAuto.StrDelete = "1";
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
               // TxtEntryDate.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void dateTimePicker1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtSafetyDated.Text = Convert.ToDateTime(dateTimePicker1.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void dateTimePicker2_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtEnggDated.Text = Convert.ToDateTime(dateTimePicker2.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void dateTimePicker3_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtAidDated.Text = Convert.ToDateTime(dateTimePicker3.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPartNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Part");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PartSubWarranty");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPartNo_Enter(object sender, EventArgs e)
        {
            try
            {
                if (StrAction == "Save")
                {
                    lblhelp.Visible = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPartNo_Leave(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    TxtPartNo.ReadOnly = true;
                }
                else
                {
                    TxtPartNo.ReadOnly = true;
                }

                lblhelp.Visible = false;
              
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
           
        }

        private void TxtPartNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (TxtLocationCode.Text != "")
                    {
                        Callsearch("Part");
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("Part");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PartSubWarranty");
                            FrmV.Show(this);
                        }
                    }
                    else
                    {
                        MessageBox.Show("Location Should not be empty");
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPartNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (TxtLocationCode.Text != "")
                    {
                        if (BtnSubmit.Text == "&Submit")
                        {

                            {
                                Callsearch("Part");
                                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PartSubWarranty");
                                FrmV.Show(this);
                            }
                        }
                    }
                }
                else
                {
                    MessageBox.Show("Location Should not be empty");

                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEntryno_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                Callsearch("EditEntryNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PartSubWarranty");
                FrmV.Show(this);

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEntryno_Enter(object sender, EventArgs e)
        {
            try
            {

                LblSHelp.Visible = true;

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEntryno_Leave(object sender, EventArgs e)
        {
            try
            {

                LblSHelp.Visible = false;

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEntryno_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {

                Callsearch("EditEntryNo");
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("EditEntryNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PartSubWarranty");
                    FrmV.Show(this);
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

        private void TxtSEntryno_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {

                Callsearch("EditEntryNo");
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("EditVendor");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PartSubWarranty");
                    FrmV.Show(this);
                }

                else
                {
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEntryno_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSEntryno.Text != "")
                {

                    GrdPartSubWarrant.Rows.Clear();
                    DataSet DS = new DataSet();
                    string Search = Convert.ToString(TxtSEntryno.Text);
                    DS = BL.SelectPartSubWarranty(Search, "SelectHd");
                    int row = DS.Tables[0].Rows.Count;
                    if (row > 0)
                    {
                        for (int i = 0; i < row; i++)
                        {
                            GrdPartSubWarrant.Rows.Add();
                            GrdPartSubWarrant.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["EntryNo"].ToString();
                            GrdPartSubWarrant.Rows[i].Cells[1].Value = Convert.ToDateTime(DS.Tables[0].Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                            GrdPartSubWarrant.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["PartNo"].ToString();
                            GrdPartSubWarrant.Rows[i].Cells[3].Value = DS.Tables[0].Rows[i]["PartName"].ToString();

                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
      

        private void TblPartSubWarrant_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TblPartSubWarrant.SelectedTab.Text == "Edit")
                {

                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    FillGrid();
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
                    }
                    CodeGen();
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
         
        }

        private void Add_Click(object sender, EventArgs e)
        {

        }

        private void TxtAidDated_KeyPress(object sender, KeyPressEventArgs e)
        {
           // SW.AllowNumeric(TxtAidDated,e);
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        SW.SWDate(keyascii, TxtAidDated);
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
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtFaxNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                string txtValue = "[0123456789-,/\\ +]";
                if (txtValue.Contains(e.KeyChar.ToString()))
                {

                }
                else if ((int)e.KeyChar == 8 || (int)e.KeyChar == 13)
                {
                    e.Handled = false;
                }
                else
                {
                    e.Handled = true;
                    MessageBox.Show("Allow Only [0-9-,/\\ ]", SW.strCompanyName);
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

        private void TxtPhoneNo_KeyPress(object sender, KeyPressEventArgs e)
        {

            try
            {
                string txtValue = "[0123456789-,/\\ +]";
                if (txtValue.Contains(e.KeyChar.ToString()))
                {

                }
                else if ((int)e.KeyChar == 8 || (int)e.KeyChar == 13)
                {
                    e.Handled = false;
                }
                else
                {
                    e.Handled = true;
                    MessageBox.Show("Must Type 10 Character");
                  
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

        private void TxtPurOrderNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                string txtValue = "[0123456789-,/\\ +]";
                if (txtValue.Contains(e.KeyChar.ToString()))
                {

                }
                else if ((int)e.KeyChar == 8 || (int)e.KeyChar == 13)
                {
                    e.Handled = false;
                }
                else
                {
                    e.Handled = true;
                    MessageBox.Show("Allow Only [0-9-,/\\ ]", SW.strCompanyName);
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

        private void TxtWeight_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.AllowNumeric(TxtWeight, e);
        }

        private void TxtSuppName_DoubleClick(object sender, EventArgs e)
        {
        }

        private void TxtSuppName_KeyDown(object sender, KeyEventArgs e)
        {
           
        }

        private void TxtSuppName_KeyPress(object sender, KeyPressEventArgs e)
        {
            
        }

        private void TxtSuppName_Enter(object sender, EventArgs e)
        {
            
        }

        private void TxtSuppName_Leave(object sender, EventArgs e)
        {

           
        }

        private void TxtLocationCode_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {

        }

        private void TxtLocationCode_Enter(object sender, EventArgs e)
        {

        }

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {

        }

        private void TxtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {

        }

        private void TxtLocationCode_DoubleClick_1(object sender, EventArgs e)
        {

            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PartSubWarranty");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_Enter_1(object sender, EventArgs e)
        {
            label26.Visible = true;
        }

        private void TxtLocationCode_KeyDown_1(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Location");
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PartSubWarranty");
                        FrmV.Show(this);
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_KeyPress_1(object sender, KeyPressEventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PartSubWarranty");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            }
        }

        private void TxtLocationCode_TextChanged_1(object sender, EventArgs e)
        {
            try
            {
                CodeGen();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            label26.Visible = false;
        }

        private void label10_Click(object sender, EventArgs e)
        {

        }

        private void TxtPhoneNo_Leave(object sender, EventArgs e)
        {

            if (TxtPhoneNo.Text != "")
            {
                if (TxtPhoneNo.Text.Length < 10)
                {
                    MessageBox.Show("Must Type 10 Character");
                }
            }
                  
            
        }

        private void TxtPhoneNo_Enter(object sender, EventArgs e)
        {

            //if (TxtPhoneNo.Text.Length <= 10)
            //{
            //    MessageBox.Show("Must Type 10 Digit Character");
            //}
        }

        private void GrdPartSubWarrant_Sorted(object sender, EventArgs e)
        {
            SW.SWRowHeaderNo(GrdPartSubWarrant);
        }

        private void TxtZip_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(TxtZip.Text, e);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtSafetyDated_Validated(object sender, EventArgs e)
        {
            //if (TxtSafetyDated.Text.Length == 10)
            //{
            //    if (Convert.ToDateTime(TxtSafetyDated.Text) > SW.SWDateNow())
            //    {
            //        MessageBox.Show("Date should not be greater then current date", SW.strCompanyName);
            //        TxtSafetyDated.Clear();
            //    }


            //}
        }

        private void TxtEnggDated_Validated(object sender, EventArgs e)
        {
            //if (TxtEnggDated.Text.Length == 10)
            //{
            //    if (Convert.ToDateTime(TxtEnggDated.Text) > SW.SWDateNow())
            //    {
            //        MessageBox.Show("Date should not be greater then current date", SW.strCompanyName);
            //        TxtEnggDated.Clear();
            //    }


            //}
        }

        private void TxtSafetyDated_KeyPress(object sender, KeyPressEventArgs e)
        {

            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        SW.SWDate(keyascii, TxtSafetyDated);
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
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEnggDated_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        SW.SWDate(keyascii, TxtEnggDated);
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
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void dateTimePicker4_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                Txtcustomerdt.Text = Convert.ToDateTime(dateTimePicker4.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void Txtcustomerdt_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        SW.SWDate(keyascii, TxtAidDated);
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
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void button1_Click(object sender, EventArgs e)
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
                    MessageBox.Show("Location Should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtLocationCode.Focus();
                    return;
                }
                if (TxtPartNo.Text == "")
                {
                    MessageBox.Show("PartNo Should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtPartNo.Focus();
                    return;
                }
                if (TxtPurOrderNo.Text == "")
                {
                    MessageBox.Show("PurchaseOrderNo Should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtPurOrderNo.Focus();
                    return;
                }
                if (TxtEntryDate.Text == "")
                {
                    MessageBox.Show("EntryDate Should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtEntryDate.Focus();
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
                }
            //}
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void button2_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    TxtPartNo.Focus();
                    FillGrid();
                    // CodeGen();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void dateTimePicker5_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtCustomerDate.Text = Convert.ToDateTime(dateTimePicker5.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEntryno1_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                Callsearch("EditEntryNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PartSubWarranty");
                FrmV.Show(this);

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void TxtEntryno1_Enter(object sender, EventArgs e)
        {
            try
            {

                LblSHelp.Visible = true;

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void TxtEntryno1_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {

                Callsearch("EditEntryNo");
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("EditEntryNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PartSubWarranty");
                    FrmV.Show(this);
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

        private void TxtEntryno1_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {

                Callsearch("EditEntryNo");
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("EditVendor");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PartSubWarranty");
                    FrmV.Show(this);
                }

                else
                {
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEntryno1_Leave(object sender, EventArgs e)
        {
             try
            {

                LblSHelp.Visible = false;

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEntryno1_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSEntryno.Text != "")
                {

                    GrdPartSubWarrant.Rows.Clear();
                    DataSet DS = new DataSet();
                    string Search = Convert.ToString(TxtSEntryno.Text);
                    DS = BL.SelectPartSubWarranty(Search, "SelectHd");
                    int row = DS.Tables[0].Rows.Count;
                    if (row > 0)
                    {
                        for (int i = 0; i < row; i++)
                        {
                            GrdPartSubWarrant.Rows.Add();
                            GrdPartSubWarrant.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["EntryNo"].ToString();
                            GrdPartSubWarrant.Rows[i].Cells[1].Value = Convert.ToDateTime(DS.Tables[0].Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                            GrdPartSubWarrant.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["PartNo"].ToString();
                            GrdPartSubWarrant.Rows[i].Cells[3].Value = DS.Tables[0].Rows[i]["PartName"].ToString();

                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
    }
}
