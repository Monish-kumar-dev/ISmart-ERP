using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Reflection;
using System.Resources;
using System.Data.SqlClient;
using System.Configuration;
using C1.Win.C1FlexGrid;


namespace SWOT_MFG
{
    public partial class ContractorRateCard : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        DataTable dt = new DataTable();
        String StrAction, ErrorResult;
        string MainCode1 = "";
        SqlConnection con;
        private int CurrentPageIndex = 1;
        private int TotalPage = 0;

        public ContractorRateCard(string Vendor = "")
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
            SW.SWFormColor(this);
            SW.SWLabelColor(this);
            WaterMark();
            if (!String.IsNullOrEmpty(Vendor))
            {
                string sp = (Convert.ToString(Vendor));
                TxtSupCode.Text = Vendor;
                TxtSupName.Text = SW.SWGet_Name("VendorName", "Tbl_ContRateCard", "VendorCode", Vendor);
               // GrdflxSuppPrice.Cols[7].Visible = true;
                DisplayDt(Vendor);
            }
        }

        private void FrmVendorItemMap_Load(object sender, EventArgs e)
        {
            new FormBorderizer(this.Controls);
            SW.SWFormColor(this);
            SW.SWRowHeaderNocomp(GrdSSuppMap);
            SW.SWRowHeaderNocomp(GrdflxSuppPrice);
            // GrdflxSuppPrice.Rows.Count = 2;
            SW.SetFunctionalrights("HR", "ContractorRateCard");
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");
            TxtSupCode.Focus();
            LblS3.Visible = false;
            LblHelp.Visible = true;
            CmbPageSize.SelectedIndex = 0;
            TxtPageNo.Text = "1";
            this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
            Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
            //  FillGrid1();
            TxtSupCode.Focus();
            LblHelp1.Visible = true;
            LblRowIns.Visible = true;
            LblDelRow.Visible = true;
            //GrdflxSuppPrice.Cols[1].Editor = this.textBox1;
            //c1NumericEdit1.Hide();
            //GrdflxSuppPrice.Cols[2].AllowEditing = true;
          // AutoComplete();


        }


        public void AutoComplete()
        {


            DataTable dt1 = new DataTable();
            dt1 = BL.SelectSupMat1("", "AutoCompleteNo", 0, "", "");
            if (dt1.Rows.Count > 0)
            {
               
                SW.SWSetAutoCompleteGridColumn(GrdflxSuppPrice, dt1, GrdflxSuppPrice.Cols[1].Index);
            }

            //int targetColumnIndex = GrdflxSuppPrice.Cols[1].Index;

            //SW.SWSetAutoCompleteGridColumn(GrdflxSuppPrice, dt1, GrdflxSuppPrice.Cols[1].Index);

        }

        public void call()
        {
            StrAction = "Update";
            BtnSubmit.Text = "&Update";
            BtnSubmit.Enabled = false;
        }

        private void FillGrid()
        {
         //   SW.ApplicationLog("1/Vendor Vs Item Mapping/FillGrid/15");
            //GrdSSuppMap.Rows.Count=1;
            DataTable DT = new DataTable();
            DT = BL.SelectSupMat1("", "FillGrid", 0, "", "");
            int row = DT.Rows.Count;
            if (row > 0)
            {
                //for(int i=0;i<row;i++)
                //{
                //    GrdSSuppMap.Rows.Add();
                //    GrdSSuppMap[i+1,1] = DT.Rows[i]["SupplierCode"].ToString();
                //    GrdSSuppMap[i+1,2] = SW.SWGetTblFld("PartyName", "Tbl_VendorHd", "PartyCode", DT.Rows[i]["SupplierCode"].ToString(), "", "", "", "");
                //    GrdSSuppMap[i+1,3] = DT.Rows[i]["RevNo"].ToString();
                //}
                GrdSSuppMap.DataSource = dt;
                SW.SWRowHeaderNocomp(GrdSSuppMap);
            }

         /*   if (row > 0)
            {
                //for(int i=0;i<row;i++)
                //{
                //    GrdSSuppMap.Rows.Add();
                //    GrdSSuppMap[i+1,1] = DT.Rows[i]["SupplierCode"].ToString();
                //    GrdSSuppMap[i+1,2] = SW.SWGetTblFld("PartyName", "Tbl_VendorHd", "PartyCode", DT.Rows[i]["SupplierCode"].ToString(), "", "", "", "");
                //    GrdSSuppMap[i+1,3] = DT.Rows[i]["RevNo"].ToString();
                //}
                GrdSkill.DataSource = dt;
                SW.SWRowHeaderNo(GrdSkill);
            } */
            else
            {
                GrdSSuppMap.DataSource = dt;
                GrdSSuppMap.Refresh();
            }
           // SW.ApplicationLog("1/Vendor Vs Item Mapping/FillGrid/16");
        }
        private void FillGrid1()
        {
           // SW.ApplicationLog("1/MainGroupMaster/FillGrid/15");
            //GrdSSuppMap.Rows.Count = 1;
            con = SW.SwotConnection();
            con.Open();
            DataTable dt = new DataTable();
            dt = BL.SelectSupMat1("", "Fill1", 0, CurrentPageIndex.ToString(), CmbPageSize.Text);
            if (dt.Rows.Count > 0)
            {
                //for (int i = 0; i < dt.Rows.Count; i++)
                //{
                //    GrdSSuppMap.Rows.Add();
                //    GrdSSuppMap[i + 1, 0] = dt.Rows[i]["RowNumber"].ToString();
                //    GrdSSuppMap[i + 1, 1] = dt.Rows[i]["SupplierCode"].ToString();
                //    GrdSSuppMap[i + 1, 2] = SW.SWGetTblFld("PartyName", "Tbl_VendorHd", "PartyCode", dt.Rows[i]["SupplierCode"].ToString(), "", "", "", "");
                //    GrdSSuppMap[i + 1, 3] = dt.Rows[i]["RevNo"].ToString();

                //}
                GrdSSuppMap.DataSource = dt;
                SW.SWRowHeaderNocomp(GrdSSuppMap);
                
            }
            else
            {
                GrdSSuppMap.DataSource = dt;
                GrdSSuppMap.Refresh();
            }

        }

        private void FillData(DataTable dt)
        {
           // SW.ApplicationLog("1/Vendor Vs Item Mapping/FillData/15");
            //GrdSSuppMap.Rows.Count = 1;
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdSSuppMap.Rows.Add();

                    GrdSSuppMap[i + 1, 1] = dt.Rows[i]["SupplierCode"].ToString();
                    GrdSSuppMap[i + 1, 2] = SW.SWGetTblFld("PartyName", "Tbl_VendorHd", "PartyCode", dt.Rows[i]["SupplierCode"].ToString(), "", "", "", "");
                  //  GrdSSuppMap[i + 1, 3] = SW.SWGet_MaxName("RevNo", "Tbl_SupMat", "SupplierCode", dt.Rows[i]["SupplierCode"].ToString());

                }
                SW.SWRowHeaderNocomp(GrdSSuppMap);
              //  SW.ApplicationLog("1/Vendor Vs Item Mapping/FillData/16");
            }
        }

        private void CalculateTotalPages(int PageSize)
        {
            dt = BL.SelectSupMat1("", "FillGrid", 0, "", "");
            int rowCount = dt.Rows.Count;
            this.TotalPage = rowCount / PageSize;
            if (rowCount % PageSize > 0) // if remainder is more than  zero 
            {
                this.TotalPage += 1;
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

        private void InsertTable(string Type)
        {
            //  SW.ApplicationLog("1/Vendor Vs Item Mapping/InsertTable/15");
            DataTable dt = new DataTable();
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();

            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("VendorCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("VendorName", typeof(String)));
            DtData.Columns.Add(new DataColumn("SkillParticulars", typeof(String)));
            DtData.Columns.Add(new DataColumn("Rate", typeof(String)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));
            DtData.Columns.Add(new DataColumn("UserId", typeof(String)));
            DtData.Columns.Add(new DataColumn("EntryDate", typeof(String)));
            DtData.Columns.Add(new DataColumn("ValidTill", typeof(String)));
            DtData.Columns.Add(new DataColumn("RevFlag", typeof(String)));
            DtData.Columns.Add(new DataColumn("RevNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("RevDate", typeof(String)));
            DtData.Columns.Add(new DataColumn("RevReason", typeof(String)));
            DtData.Columns.Add(new DataColumn("Type", typeof(String)));


            String EntryDate = SW.SWDateNow().ToString();
            /* for (int i = 1; i < GrdflxSuppPrice.Rows.Count; i++)
             {
                 DRow = DtData.NewRow();
                 DRow["VendorCode"] = TxtSupCode.Text;
                 DRow["VendorName"] = TxtSupName.Text;
                 DRow["RevNo"] = txtCustRev.Text;
                 DRow["RevDate"] = txtRevDt.Text;
                 DRow["RevReason"] = TxtRevRec.Text;
                 DRow["SkillParticulars"] = Convert.ToString(GrdflxSuppPrice[i, 1]);
                 DRow["Rate"] = Convert.ToString(GrdflxSuppPrice[i, 2]);
                 DRow["SINO"] = Convert.ToInt32(i + 1);
                 DRow["UserId"] = SWOT_MFG.MdlAuto.StrUserName;
                 DRow["EntryDate"] = EntryDate;

                 DtData.Rows.Add(DRow);
                 DtAllocate = DtData;

             }*/

            for (int i = 0; i < GrdSkill.Rows.Count - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["VendorCode"] = TxtSupCode.Text;
                DRow["VendorName"] = TxtSupName.Text;
                DRow["RevNo"] = txtCustRev.Text;
                DRow["RevReason"] = txtRevDt.Text;
                DRow["SkillParticulars"] = GrdSkill.Rows[i].Cells[0].Value;
                DRow["Rate"] = GrdSkill.Rows[i].Cells[1].Value;

               // DRow["SkillParticulars"] = Convert.ToString(GrdSkill[i, 1]);
               // DRow["Rate"] = Convert.ToString(GrdSkill[i, 2]);
                DRow["SINO"] = Convert.ToInt32(i + 1);
                DRow["UserId"] = SWOT_MFG.MdlAuto.StrUserName;
                DRow["EntryDate"] = EntryDate;
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;

            }
                if (dt.Rows.Count == 0)
                {
                    string Srevflag = "";
                    if (ChkRev.Checked == true)
                    {
                        Srevflag = "1";
                    }
                    else
                    {
                        Srevflag = "0";
                    }

                    DtInsert = BL.InsertSupMat1(TxtSupCode.Text, Type, DtAllocate, Srevflag, txtCustRev.Text,
                    txtRevDt.Text, TxtRevRec.Text, MdlAuto.StrUserName);

                    ErrorResult = BL.checkErrorinDatatable(DtInsert);
                    if (ErrorResult == "No Error" || ErrorResult == "No Records")
                    {
                        MessageBox.Show(TxtSupCode.Text + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                        GrdflxSuppPrice.Rows.Count = 1;

                         GrdSkill.Rows.Clear();
                        SW.SWCntrlsClear(this);
                        SW.SetFunctionalrights("HR", "ContractorRateCard");
                        StrAction = "Save";
                        SW.SWFormButtonStatus(this, "Save");
                        TxtSupCode.Focus();
                        LblHelp.Visible = true;
                        FillGrid();
                        GrdflxSuppPrice.Rows.Count = 2;
                        ChkRev.Visible = false;
                        //label1.Visible = false;



                    }
                    else
                    {
                        MessageBox.Show("Error Result :" + ErrorResult.ToString());
                    }

                    // SW.ApplicationLog("1/Vendor Vs Item Mapping/InsertTable/16");
                }
            }
   

        public void Callsearch(string _strOpt)
        {
          //  SW.ApplicationLog("1/Vendor Vs Item Mapping/Callsearch/15");
            switch (_strOpt)
            {

                case "Supplier":
                    SW.SWComSearch("select distinct VendorCode,VendorName from Tbl_ContractWorker", "Supplier", "VendorCode", "VendorName", this, "", "Vendor Code", "Vendor Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "SupplierMat":
                    SW.SWComSearch("select distinct VendorCode,VendorName from Tbl_ContRateCard", "SupplierMat", "VendorCode", "VendorName", this, "", "Vendor Code", "Vendor Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                    case "Skill":
                    SW.SWComSearch("select distinct SkillParticulars from Tbl_ContRateCard", "Skill", "SkillParticulars", "", this, "", "SkillParticulars", "", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
               
            }
           // SW.ApplicationLog("1/Vendor Vs Item Mapping/Callsearch/16");
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
          //  SW.ApplicationLog("1/Vendor Vs Item Mapping/ShowRecords/15");
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "SupplierMat":
                    TxtSSupplierCode.Text = FrmView.listvar;
                    TxtSSupplierCode.ForeColor = Color.Black;
                    break;

                case "Supplier":
                    TxtSupCode.Text = FrmView.listvar;
                    TxtSupName.Text = FrmView.ListSubVar;
                    // GrdflxSuppPrice.Focus();
                    break;

                case "Skill":



                    int RowCount = GrdSkill.RowCount;

                    if ((GrdSkill.CurrentCell.RowIndex + 1) == RowCount)
                            {
                                if (SW.SWGridCheckReapted(GrdSkill, FrmView.listvar, 0))
                                {
                                    GrdSkill.Rows.Add();
                                    GrdSkill.Rows[RowCount - 1].Cells[0].Value = FrmView.listvar;
                                  //  GrdSkill.Rows[RowCount - 1].Cells[1].Value = FrmView.ListSubVar;
                        
                                    //GrdCustGrn.Rows[RowCount - 1].Cells[2].Selected = true;
                                    //GrdCustGrn.CurrentCell = GrdCustGrn.Rows[RowCount - 1].Cells[2];
                                }
                                else
                                {
                                    MessageBox.Show("Item Code Already Exists", SW.strCompanyName);
                                }
                            }

                    break;

                //case "Skill":
             
                //        int CurRow = GrdflxSuppPrice.RowSel;
                //       if (SW.SWFlexGridCheckReapted(GrdflxSuppPrice, FrmView.listvar, 1))
                //       {

                //           GrdflxSuppPrice[CurRow, 1] = FrmView.listvar;
                //           //GrdflxSuppPrice[CurRow, 2] = FrmView.ListSubVar;
                //       }

                //        else
                //           {
                //               MessageBox.Show("This Name Already Exist", SW.strCompanyName);
                //           }
                //           SW.SWRowHeaderNocomp(GrdflxSuppPrice);
              
                //    break;


               
               // case "ItemCode":
                    //int CurRow11 = GrdflxSuppPrice.RowSel;
                    //if (SW.SWFlexGridCheckReapted(GrdflxSuppPrice, FrmView.listvar, 3))
                    //{
                    //    // GrdflxSuppPrice.Rows.Add();
                    //    GrdflxSuppPrice[CurRow11, 3] = FrmView.listvar;
                    //    GrdflxSuppPrice[CurRow11, 4] = FrmView.ListSubVar;
                    //    GrdflxSuppPrice[CurRow11, 5] = FrmView.ListSubVar3;
                    //    String Grade = SW.SWGet_Name("Grade", "Tbl_ItemHd", "ItemCode", FrmView.listvar);
                    //    GrdflxSuppPrice[CurRow11, 6] = SW.SWGet_Name("GradeName", "Tbl_grademaster", "GradeCode", Grade);
                    //    GrdflxSuppPrice[CurRow11, 7] = FrmView.ListSubVar1;
                    //    GrdflxSuppPrice[CurRow11, 9] = FrmView.ListSubVar2;
                    //    GrdflxSuppPrice[CurRow11, 11] = SW.SWGet_Name("PurchaseUom", "Tbl_ItemHd", "ItemCode", FrmView.listvar);
                    //    //GrdflxSuppPrice[CurRow, 9] = FrmViewNew.ListSubVar3;
                    //    GrdflxSuppPrice[CurRow11, 1] = SW.SWGet_Name("SubGroup", "Tbl_ItemHd", "ItemCode", FrmView.listvar);
                    //    String Standard = SW.SWGet_Name("Standard", "Tbl_ItemHd", "ItemCode", FrmView.listvar);
                    //    GrdflxSuppPrice[CurRow11, 13] = SW.SWGet_Name("StandardName", "Tbl_standardmaster", "StandardCode", Standard);
                    //    GrdflxSuppPrice[CurRow11, 14] = SW.SWGet_Name("Make", "Tbl_ItemHd", "ItemCode", FrmView.listvar);
                    //    if (Convert.ToString(GrdflxSuppPrice[CurRow11, 1]) == "SF")
                    //    {
                    //        GrdflxSuppPrice[CurRow11, 2] = "Semi Finished";
                    //    }
                    //    else
                    //    {
                    //        String Maingroup = SW.SWGet_Name("MainGroup", "Tbl_ItemHd", "ItemCode", FrmView.listvar);
                    //        GrdflxSuppPrice[CurRow11, 2] = SW.SWGet_NameTwo("subGroupName", "Tbl_ItemSubGroup", "SubGroupCode", Convert.ToString(GrdflxSuppPrice[CurRow11, 1]), " MainGroupCode", Maingroup);
                    //    }
                    //    GrdflxSuppPrice[CurRow11, 15] = SW.SWGet_Name("Make", "Tbl_ItemHd", "ItemCode", Convert.ToString(GrdflxSuppPrice[CurRow11, 1]));
                    //    //GrdflxSuppPrice[CurRow, 9] = FrmViewNew.ListSubVar3;
                    //   // GrdflxSuppPrice[CurRow11, 10] = SW.SWGet_Name("PurchaseUom", "Tbl_ItemHd", "ItemCode", FrmViewNew.listvar);
                    //    GrdflxSuppPrice.Cols[9].AllowEditing = true;
                    //    // GrdflxSuppPrice.CurrentCell = GrdflxSuppPrice.CurrentRow.Cells[3];

                    //}
                    //else
                    //{
                    //    MessageBox.Show("This Item Already Exist", SW.strCompanyName);
                    //}
                    //SW.SWRowHeaderNocomp(GrdflxSuppPrice);
                  //  break;

              //  case "Skill":


                    /*   int RowCount1 = GrdSkill.Rows.Count;

                   if ((GrdSkill.CurrentCell.RowIndex + 1) == RowCount1)
                     {
                         if (SW.SWGridCheckReapted(GrdSkill, FrmView.listvar, 0))
                         {
                             RowCount1 = GrdSkill.RowCount;
                             GrdSkill.Rows.Add();

                             GrdSkill.Rows[RowCount1 - 1].Cells[0].Value = FrmView.listvar;
                             GrdSkill.Rows[RowCount1 - 1].Cells[1].Value = FrmView.ListSubVar;

                            
                         }
                         else
                         {
                             MessageBox.Show(" Already Exist", SW.strCompanyName);
                         }
                     } */
                    

                     
                  //    int RowCount1 = GrdflxSuppPrice.Rows.Count;
                  //    if ((GrdflxSuppPrice.Row + 1) == RowCount1)
                  //  {
                  //      if (SW.SWFlexGridCheckReapted(GrdflxSuppPrice, FrmView.listvar, 1))
                  //      {
                  //          RowCount1 = GrdflxSuppPrice.Rows.Count;
                  //          GrdflxSuppPrice[RowCount1 - 1, 1] = FrmView.listvar;
                            
                  //      }




                  //   int CurRow = GrdflxSuppPrice.RowSel;
                  //  if (SW.SWFlexGridCheckReapted(GrdflxSuppPrice, FrmView.listvar, 1))
                  //  {

                  //      GrdflxSuppPrice[CurRow, 1] = FrmView.listvar;
                  //      //GrdflxSuppPrice[CurRow, 2] = FrmView.ListSubVar;
                  //  }
                  


                  //      else
                  //      {
                  //          MessageBox.Show("This Name Already Exist", SW.strCompanyName);
                  //      }
                  //      SW.SWRowHeaderNocomp(GrdflxSuppPrice);
                  //}
                  
                //    break;

                //case "SupplierSCode":
                //    TxtPartScode.Text = FrmViewNew.listvar;
                //    break;
            }
           // SW.ApplicationLog("1/Vendor Vs Item Mapping/ShowRecords/16");
       }

        private void TxtSupCode_KeyDown(object sender, KeyEventArgs e)
        {
            if (StrAction == "Save")
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Supplier");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ContractorRateCard");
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

        private void TxtSupCode_DoubleClick(object sender, EventArgs e)
        {
            if (StrAction == "Save")
            {
                Callsearch("Supplier");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ContractorRateCard");
                FrmV.ShowDialog(this);
            }
        }

        public void DisplayDt(String SupplierCode)
        {
           GrdSkill.Rows.Clear();
            DataTable DT = new DataTable();
            DataTable dt1 = new DataTable();
            DataTable dt2 = new DataTable();
            DT = BL.SelectSupMat1(SupplierCode, "SelectDt", 0, "", "");
            dt1 = BL.SelectSupMat1(SupplierCode, "SelectDifference", 0, "", "");
            dt2 = BL.SelectSupMat1(SupplierCode, "SelectPreRev", 0, "", "");
            int row = DT.Rows.Count;
          if (row > 0)
            {
               
                for (int i = 0; i < row; i++)
                {
                    //GrdflxSuppPrice.Rows.Add();
                    //GrdflxSuppPrice[i + 1, 1] = DT.Rows[i]["SkillParticulars"].ToString();
                    //GrdflxSuppPrice[i + 1, 2] = DT.Rows[i]["Rate"].ToString();

                    GrdSkill.Rows.Add();
                    GrdSkill.Rows[i].Cells[0].Value = DT.Rows[i]["SkillParticulars"].ToString();
                    GrdSkill.Rows[i].Cells[1].Value = DT.Rows[i]["Rate"].ToString();


                  
                  
                }

            }           

            SW.SWRowHeaderNo(GrdSkill);
           // SW.SWRowHeaderNocomp(GrdflxSuppPrice);
         
        }

        private void TxtSupName_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtSupCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if ((StrAction == "Save") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Supplier");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ContractorRateCard");
                FrmV.Show(this);
                e.Handled = true;
            }
            e.Handled = true;
        }

        private void TxtSupCode_Enter(object sender, EventArgs e)
        {
            if (StrAction == "Save")
            {
                // SW.VisibleF1Hlp(lbls1, LblHelp, 0);
                LblHelp.Visible = true;
            }
        }

        private void TxtSupCode_Leave(object sender, EventArgs e)
        {
            LblHelp.Visible = false;
        }

        private void FrmVendorItemMap_KeyPress(object sender, KeyPressEventArgs e)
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

        private void FrmVendorItemMap_FormClosing(object sender, FormClosingEventArgs e)
        {
            e.Cancel = true;
            SW.SetFunctionalrights("HR", "ContractorRateCard");
            SW.SWCallSave(this, "EXIT");
            SW.SWFormButtonStatus(this, "Exit");
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            int selectedRow = GrdSSuppMap.Row;
            if (BtnSubmit.Text == "&Submit")
            {
                StrAction = "Save";
                //DeleteLastRow();
            }
            else
            {
                StrAction = "Update";
               // String PONO = SW.SWGet_Name("")
                if (ChkRev.Checked == false)
                {
                    if (check() == true)
                    {
                        MessageBox.Show("Please click the Revision", SW.strCompanyName);
                        return;
                    }
                }

                if (ChkRev.Text == "0")
                {
                    if (SW.ChkReverseData("This Vendor ", "Tbl_ContractWorker", "VendorCode", Convert.ToString(GrdSSuppMap[selectedRow, 1]), "", "", "ContractorRateCard"))
                    {
                        return;
                    }
                   
                }
            }

            if (ChkRev.Checked == true && TxtRevRec.Text == "")
            {
                MessageBox.Show("Revision Reason Should Be Must", SW.strCompanyName);
                TxtRevRec.Focus();
                return;
            }

            if (TxtSupCode.Text == "")
            {
                MessageBox.Show("Vendor Code should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                TxtSupCode.Focus();
            }
            else
            {
                if (SW.ValidateForm(this))
                {
                    //if (SW.SWFlxGridValidate(GrdflxSuppPrice))
                    //{
                        //if (GrdflxSuppPrice.Rows.Count == 2)
                        //{
                        //    int CurRow = GrdflxSuppPrice.RowSel;
                        //    if (Convert.ToString(GrdflxSuppPrice[CurRow, 8]) == "Direct")
                        //    {
                        //        GrdflxSuppPrice.Tag = "SSSSONSOOODO";
                        //    }
                        //    else
                        //    {
                        //        GrdflxSuppPrice.Tag = "SSSSONSOONDO";
                        //    }
                        //}
                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            ChangeRecord(StrAction);
                        }
                   // }
                }
            }
        }


        //private void DeleteLastRow()
        //{
        //    if (GrdSkill.Rows.Count > 1) // Ensure there's more than the fixed row
        //    {
        //       // GrdSkill.Rows.Remove(GrdSkill.Rows.Count - 1);
        //    }
        //}
        private void BtnCancel_Click(object sender, EventArgs e)
        {
            StrAction = "Cancel";
            if (SW.SWCallSave(this, StrAction))
            {
                SW.SetFunctionalrights("HR", "ContractorRateCard");
                StrAction = "Cancel";
                SW.SWFormButtonStatus(this, StrAction);
                GrdflxSuppPrice.Rows.Count = 1;
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                TxtSupCode.Focus();
                ChkRev.Visible = false;
                LblHelp.Visible = true;
                LblHelp1.Visible = true;
                GrdflxSuppPrice.Rows.Count = 2;
                GrdSkill.Rows.Clear();
            }
        }

        private void FrmVendorItemMap_Activated(object sender, EventArgs e)
        {
            String Temp = "";
            // Temp = SW.SWGetTblFldExa("Parent", "UserMenuDetailsPurchase", "Parent", "Supplier Vs Material Mapping", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
            if (Temp == "")
            {
                MdlAuto.StrUpate = "1";
            }
            else
            {
                MdlAuto.StrUpate = "1";
            }
            String Temp1 = "";
            // Temp1 = SW.SWGetTblFldExa("Parent", "UserMenuDetailsPurchase", "Parent", "Supplier Vs Material Mapping", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
            if (Temp1 == "")
            {
                MdlAuto.StrDelete = "1";
            }
            else
            {
                MdlAuto.StrDelete = "1";
            }
        }

        private void TxtSSupplierCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("SupplierMat");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ContractorRateCard");
            FrmV.ShowDialog(this);
        }

        private void TxtSSupplierCode_Enter(object sender, EventArgs e)
        {
            if (TxtSSupplierCode.Text == "Press F1 For Choose")
            {
                TxtSSupplierCode.Text = "";
                TxtSSupplierCode.ForeColor = Color.Black;
            }
        }

        private void TxtSSupplierCode_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("SupplierMat");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ContractorRateCard");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }
            }
            e.Handled = true;
        }

        private void TxtSSupplierCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("SupplierMat");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ContractorRateCard");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
            e.Handled = true;
        }

        private void TxtSSupplierCode_Leave(object sender, EventArgs e)
        {
            if (TxtSSupplierCode.Text.Length == 0)
            {
                TxtSSupplierCode.Text = "Press F1 For Choose";
                TxtSSupplierCode.ForeColor = Color.LightGray;
            }
        }

        private void TxtSSupplierCode_TextChanged(object sender, EventArgs e)
        {


        }
        private void BtnShowAll_Click(object sender, EventArgs e)
        {

            TxtSSupplierCode.Clear();
            TxtSSupplierCode.Focus();
            WaterMark();
            FillGrid();

        }

        private void TbCtrlSuppMatMap_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (TbCtrlSuppMatMap.SelectedTab.Text == "Edit")
            {

                FillGrid1();
                if (Convert.ToDouble(GrdSSuppMap.Rows.Count) > 1)
                {
                    TxtPageNo.ReadOnly = false; ;
                    CmbPageSize.SelectedIndex = 0;
                    SW.SWCntrlsClear(this);
                    GrdSkill.Rows.Clear();
                    this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                    Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                    FillGrid1();
                    TxtPageNo.Text = "1";
                    LblHelp.Visible = true;
                    LblHelp1.Visible = true;
                    TxtSSupplierCode.Focus();
                    WaterMark();
                    if (GrdSSuppMap.Rows.Count > 1)
                    {
                        TxtPageNo.Text = "1";
                        TxtPageNo.ReadOnly = false;
                    }
                    else
                    {
                        TxtPageNo.Text = "1";
                        TxtPageNo.ReadOnly = true;
                        BtnFirst.Visible = false;
                        BtnLast.Visible = false;
                        BtnPrevious.Visible = false;
                        BtnNext.Visible = false;
                    }
                  
                }
                else
                {
                    LblHelp.Visible = true;
                    FillGrid();
                    TxtPageNo.ReadOnly = true;
                    TxtPageNo.Text = "1";
                    BtnFirst.Visible = false;
                    BtnLast.Visible = false;
                    BtnPrevious.Visible = false;
                    BtnNext.Visible = false;
                    FillGrid1();
                    LblHelp1.Visible = true;
                    TxtSSupplierCode.Focus();
                    WaterMark();
                   
                }

            }
            else
            {
                LblRowIns.Visible = true;
                LblDelRow.Visible = true;
              //  SW.SWCntrlsClear(this);
                if (StrAction == "Cancel")
                {
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                    LblHelp.Visible = true;
                    LblHelp1.Visible = true;
                }
            }
        }

        private void ChkRev_CheckedChanged(object sender, EventArgs e)
        {
           // SW.ApplicationLog("1/Vendor Vs Item Mapping/ChkRev_CheckedChanged/15");
            //DataTable dtH = new DataTable();
            //dtH = BL.SelectSupMat1(TxtSupCode.Text, "ApprovalPending", 0, "", "");
            //if (dtH.Rows.Count > 0 && ChkRev.Checked == true)
            //{
            //    if (Convert.ToString(dtH.Rows[0]["VendorCode"]) == "1")
            //    {
            //        MessageBox.Show("This Supplier Is Approval Pending", SW.strCompanyName);
            //        ChkRev.Checked = false;
            //        return;
            //    }
          //  }
            if (ChkRev.Checked == true)
            {
                //CodeGen();
                LblRevNo.Visible = true;
                txtCustRev.Visible = true;
                LblRevDate.Visible = true;
                txtRevDt.Visible = true;
                TxtRevRec.Visible = true;
                LblRevRec.Visible = true;
                LblS3.Visible = true;

                DTP1.Visible = true;
                txtRevDt.Visible = true;
                int count = 0;
                SqlConnection con;
                con = SW.SwotConnection();
                con.Open();
                SqlCommand cmd = new SqlCommand("Select Max(RevNo) as 'RevNo' From Tbl_ContRateCard Where VendorCode='" + TxtSupCode.Text + "'", con);
                SqlDataReader dr;
                dr = cmd.ExecuteReader();

                while (dr.Read())
                {
                    if (dr["RevNo"] == DBNull.Value)
                    {
                        count = 1;
                    }
                    else
                    {
                        count = Convert.ToInt32(dr["RevNo"].ToString());
                        count += 1;
                    }
                }
                txtCustRev.Text = count.ToString();
                dr.Close();
                con.Close();
                txtRevDt.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
            }

            else
            {
                LblRevNo.Visible = false;
                txtCustRev.Visible = false;
                LblRevDate.Visible = false;
                txtRevDt.Visible = false;
                DTP1.Visible = false;
                txtRevDt.Visible = false;
                TxtRevRec.Visible = false;
                LblRevRec.Visible = false;
                LblS3.Visible = false;
            }
          //  SW.ApplicationLog("1/Vendor Vs Item Mapping/ChkRev_CheckedChanged/16");
        }

        //private void GrdflxSuppPrice_DoubleClick(object sender, EventArgs e)
        //{
        //    //if (GrdflxSuppPrice.Rows.Fixed == 1)
            //{
            //    if (GrdflxSuppPrice.ColSel == 1)
            //    {
            //        Callsearch("Group");
            //        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ContractorRateCard");
            //        FrmV.ShowDialog(this);
            //    }
            //    if (GrdflxSuppPrice.ColSel == 3)
            //    {
            //        Callsearch("ItemCode");
            //        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ContractorRateCard");
            //        FrmV.ShowDialog(this);
            //    }
            //    if (GrdflxSuppPrice.ColSel == 10)
            //    {
            //        Callsearch("PurchaseUom");
            //        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ContractorRateCard");
            //        FrmV.ShowDialog(this);
            //    }
            //}
       // }

        private void GrdflxSuppPrice_Enter(object sender, EventArgs e)
        {
            if (GrdflxSuppPrice.ColSel == 1)
            {
                LblHelp1.Visible = true;
            }
            else
            {
                LblHelp1.Visible = false;
            }
            if (GrdflxSuppPrice.Rows.Count > 1)
            {
                LblDelRow.Visible = true;
            }
            LblRowIns.Visible = true;
        }

        private void GrdflxSuppPrice_Leave(object sender, EventArgs e)
        {
            if (GrdflxSuppPrice.ColSel == 1)
            {
                // LblHelp1.Visible = true;
            }
            else
            {
                //LblHelp1.Visible = false;
            }
            LblRowIns.Visible = false;
            if (GrdflxSuppPrice.Rows.Count > 1)
            {
                LblDelRow.Visible = true;
            }

            else
            {
                LblDelRow.Visible = false;
            }
            //if (GrdflxSuppPrice.ColSel == 12)
            //{
            //    //int CurRow = GrdflxSuppPrice.RowSel;
            //    //if (Convert.ToString(GrdflxSuppPrice[CurRow, 9]) == "Conversion" && Convert.ToString(GrdflxSuppPrice[CurRow, 11]) == "")
            //    //{
            //    //    MessageBox.Show("Conversion qty should not be empty", SW.strCompanyName);
            //    //    return;
            //    //}

            //}
        }

        private void GrdflxSuppPrice_KeyDown(object sender, KeyEventArgs e)
        {
            if (GrdflxSuppPrice.ColSel == 1)
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Skill");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ContractorRateCard");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }
                e.Handled = true;
            }
            //if (GrdflxSuppPrice.ColSel == 3)
            //{
            //     if (e.KeyCode != Keys.Escape)
            //    {
            //        int keyCode = (int)Keys.F1;
            //        if ((int)e.KeyCode == keyCode)
            //        {
            //            Callsearch("ItemCode");
            //            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ContractorRateCard");
            //            FrmV.ShowDialog(this);
            //        }
            //        else
            //        {
            //            //e.SuppressKeyPress = false;
            //            //e.Handled = true;
            //        }
            //    }
            //}
            //if (GrdflxSuppPrice.ColSel == 10)
            //{
            //    if (e.KeyCode != Keys.Escape)
            //    {
            //        int keyCode = (int)Keys.F1;
            //        if ((int)e.KeyCode == keyCode)
            //        {
            //            Callsearch("PurchaseUom");
            //            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ContractorRateCard");
            //            FrmV.ShowDialog(this);
            //        }
            //        else
            //        {
            //            //e.SuppressKeyPress = false;
            //            //e.Handled = true;
            //        }
            //    }
                // e.Handled = true;
            //}


            if (e.KeyCode == Keys.F2)
            {
                if (GrdflxSuppPrice.Rows.Count > 1)
                {
                    SW.C1RowDelete(GrdflxSuppPrice);
                    SW.SWRowHeaderNocomp(GrdflxSuppPrice);
                }
            }
            if (GrdflxSuppPrice.ColSel == 10)
            {
                if (e.KeyCode == Keys.Delete)
                {
                    int Row = GrdflxSuppPrice.RowSel;
                    int Col = GrdflxSuppPrice.ColSel;

                    GrdflxSuppPrice.Clear(ClearFlags.Content, Row, Col);

                }
            }


            else if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(GrdflxSuppPrice);
                SW.SWRowHeaderNocomp(GrdflxSuppPrice);

                int newRow = GrdflxSuppPrice.Rows.Count - 1;
                GrdflxSuppPrice.RowSel = newRow;  // Select the newly inserted row
                GrdflxSuppPrice.ColSel = 0;  // Optionally, set focus to the first column
                GrdflxSuppPrice.Focus();  // Ensure the grid has focus for typing

               

                //  int CurRow = GrdflxSuppPrice.RowSel;
                // if(Convert.ToString(GrdflxSuppPrice[CurRow, 8])=="Direct")
                //{
                //    GrdflxSuppPrice.Tag = "SSSSONSOOODO";
                //}
                //else
                //{
                //    GrdflxSuppPrice.Tag = "SSSSONSOONDO";
                //}

                
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                //int CurRow = GrdflxSuppPrice.RowSel;
                //if (Convert.ToString(GrdflxSuppPrice[CurRow, 8]) == "Direct")
                //{
                //    GrdflxSuppPrice.Tag = "SSSSONSOOODO";
                //}
                //else
                //{
                //    GrdflxSuppPrice.Tag = "SSSSONSOONDO";
                //}
                SW.SWFlexLastColRowGen(GrdflxSuppPrice, GrdflxSuppPrice.Cols.Count, 13);
            }


        }

        private void GrdflxSuppPrice_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (GrdflxSuppPrice.ColSel == 1)
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    Callsearch("Skill");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ContractorRateCard");
                    FrmV.ShowDialog(this);

                }


            //}
            //if (GrdflxSuppPrice.ColSel == 3)
            //{
            //    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
            //    {
            //        Callsearch("ItemCode");
            //        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ContractorRateCard");
            //        FrmV.ShowDialog(this);
            //    }
            //}
            //if (GrdflxSuppPrice.ColSel == 10)
            //{
            //    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
            //    {
            //        Callsearch("PurchaseUom");
            //        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ContractorRateCard");
            //        FrmV.ShowDialog(this);

            //    }


            }



        }

        private void GrdSSuppMap_Click(object sender, EventArgs e)
        {

        }


        private void BtnPrevious_Click(object sender, EventArgs e)
        {
            this.CurrentPageIndex = 1;
            TxtPageNo.Text = CurrentPageIndex.ToString();
            FillGrid1();

        }

        private void BtnFirst_Click(object sender, EventArgs e)
        {
            if (this.CurrentPageIndex > 1)
            {
                this.CurrentPageIndex--;
                TxtPageNo.Text = CurrentPageIndex.ToString();
                FillGrid1();
            }

        }

        private void BtnNext_Click(object sender, EventArgs e)
        {
            if (this.CurrentPageIndex < this.TotalPage)
            {
                this.CurrentPageIndex++;
                TxtPageNo.Text = CurrentPageIndex.ToString();
                FillGrid1();

            }

        }

        private void BtnLast_Click(object sender, EventArgs e)
        {
            this.CurrentPageIndex = TotalPage;
            TxtPageNo.Text = CurrentPageIndex.ToString();
            FillGrid1();

        }

        private void TxtPageNo_Validated(object sender, EventArgs e)
        {
            if (GrdSSuppMap.Rows.Count != 1)
            {
                if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
                {
                    SW.PageNovalidate(TxtPageNo, TotalPage, BtnPrevious, BtnFirst, BtnNext, BtnLast);
                }
            }
        }

        private void TxtPageNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.PageNoNumeric(TxtPageNo, e);
        }

        private void TxtPageNo_TextChanged(object sender, EventArgs e)
        {
            if (GrdSSuppMap.Rows.Count != 1)
            {
                if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
                {
                    SW.PageNovalidate(TxtPageNo, TotalPage, BtnPrevious, BtnFirst, BtnNext, BtnLast);

                    if (Convert.ToInt32(TxtPageNo.Text) > TotalPage)
                    {
                        MessageBox.Show(" Maximum pages are " + TotalPage + "");
                        if (this.TotalPage > 0)
                        {
                            this.CurrentPageIndex = 1;
                            TxtPageNo.Text = CurrentPageIndex.ToString();
                        }
                    }

                }
                else
                {
                    TxtPageNo.Clear();
                    TxtPageNo.Focus();
                }
            }

        }

        private void BtnGo_Click(object sender, EventArgs e)
        {
            if (GrdSSuppMap.Rows.Count != 1)
            {
                if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
                {
                    if (Convert.ToInt32(TxtPageNo.Text) - 1 < this.TotalPage)
                    {
                        CurrentPageIndex = Convert.ToInt32(TxtPageNo.Text);
                        FillGrid1();
                    }
                }
                else
                {
                    MessageBox.Show("Page Number Should Not be Empty");
                    TxtPageNo.Text = "1";
                }
            }
        }

        private void txtPageSize_KeyPress(object sender, KeyPressEventArgs e)
        {

        }

        private void txtPageSize_TextChanged(object sender, EventArgs e)
        {


        }

        private void CmbPageSize_SelectedIndexChanged(object sender, EventArgs e)
        {
            CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
            this.CurrentPageIndex = 1;
            Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
            if (this.TotalPage > 0)
            {
                TxtPageNo.Text = "1";
            }
            FillGrid1();
            TxtPageNo_Validated("", e);
            TxtSSupplierCode.Focus();
            WaterMark();

        }

        private void GrdflxSuppPrice_Click(object sender, EventArgs e)
        {
            LblHelp1.Visible = true;
        }

        private void WaterMark()
        {

            TxtSSupplierCode.ForeColor = Color.LightGray;
            TxtSSupplierCode.Text = "Press F1 For Choose";
            this.TxtSSupplierCode.Leave += new System.EventHandler(this.TxtSSupplierCode_Leave);
            this.TxtSSupplierCode.Enter += new System.EventHandler(this.TxtSSupplierCode_Enter);
        }

        private void button2_Click(object sender, EventArgs e)
        {
         //   SW.ApplicationLog("1/Vendor Vs Item Mapping/TxtSSupplierCode_TextChanged/15");
            if (TxtSSupplierCode.Text != "Press F1 For Choose")
            {
                SqlConnection con;
                con = SW.SwotConnection();
                //GrdSSuppMap.Rows.Count = 1;
                DataTable DT = new DataTable();
                DT = BL.SelectSupMat1(TxtSSupplierCode.Text, "text", 0, "", "");
                int row = DT.Rows.Count;
                if (row > 0)
                {
                    //for (int i = 0; i < row; i++)
                    //{
                    //    GrdSSuppMap.Rows.Add();
                    //    GrdSSuppMap[i + 1, 1] = DT.Rows[i]["SupplierCode"].ToString();
                    //    GrdSSuppMap[i + 1, 2] = SW.SWGetTblFld("PartyName", "Tbl_VendorHd", "PartyCode", DT.Rows[i]["SupplierCode"].ToString(), "", "", "", "");
                    //    GrdSSuppMap[i + 1, 3] = DT.Rows[i]["RevNo"].ToString();
                    //}
                    GrdSSuppMap.DataSource = DT;
                    SW.SWRowHeaderNocomp(GrdSSuppMap);
                }

            }
          //  SW.ApplicationLog("1/Vendor Vs Item Mapping/TxtSSupplierCode_TextChanged/15");
        }

        private void GrdSSuppMap_MouseClick(object sender, MouseEventArgs e)
        {
            //if (GrdSSuppMap.MouseRow > 0)
            //{
               int selectedRow = GrdSSuppMap.Row;
                if (selectedRow != -2)
                {
                    if (Convert.ToString(GrdSSuppMap[selectedRow, 1]) != "")
                    {
                  //      SW.ApplicationLog("1/Vendor Vs Item Mapping/GrdSSuppMap_Click/update/15");
                        FrmVendorItemMap_Activated("", e);
                        if (GrdSSuppMap.ColSel == 4)
                        {
                            SW.SetFunctionalrights("HR", "ContractorRateCard");
                            StrAction = "Update";
                            TxtSupCode.Text = Convert.ToString(GrdSSuppMap[selectedRow, 1]);
                            TxtSupName.Text = Convert.ToString(GrdSSuppMap[selectedRow, 2]);
                            DisplayDt(Convert.ToString(GrdSSuppMap[selectedRow, 1]));
                            if (TxtSupCode.Text != "")
                            {
                                ChkRev.Visible = true;
                            }
                            SW.SWFormButtonStatus(this, "Update");
                            TxtSupCode.Focus();
                            TbCtrlSuppMatMap.SelectedTab = Add;
                            GrdSSuppMap.Col = 1;
                    //        SW.ApplicationLog("1/Vendor Vs Item Mapping/GrdSSuppMap_Click/update/16");
                        }
                        else if (GrdSSuppMap.ColSel == 5)
                        {
                     //       SW.ApplicationLog("1/Vendor Vs Item Mapping/GrdSSuppMap_Click/Delete/15");
                            SW.SetFunctionalrights("HR", "ContractorRateCard");
                            //if (MdlAuto.StrDelete == "0")
                            //{
                            //    MessageBox.Show("Delete not allowed", CompanyName);
                            //    return;
                            //}
                            GrdSSuppMap.Col = 1;
                            //if (SW.ChkReverseData("This vendor ", "Tbl_PricePanelApproval", "VendorCode", Convert.ToString(GrdSSuppMap[selectedRow, 1]), "RevNo", Convert.ToString(GrdSSuppMap[selectedRow, 3]), "Price Panel Approval"))
                            //{
                            //    if (SW.ChkReverseData("This Supplier ", "Tbl_POSupplierHd", "SupCode", Convert.ToString(GrdSSuppMap[selectedRow, 1]), "", "", "Supplier PO"))
                            //    {
                            //        if (SW.ChkReverseData("This Supplier ", "Tbl_SupGrnHd", "SupplierCode", Convert.ToString(GrdSSuppMap[selectedRow, 1]), "", "", "Supplier GRN"))
                            //        {
                                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                        {
                                            if (StrAction != "Update")
                                            {
                                            }
                                            SW.SWCntrlsClear(this);
                                            StrAction = "Save";
                                            SW.SWFormButtonStatus(this, "Save");
                                            GrdflxSuppPrice.Rows.Count = 1;
                                            GrdSkill.Rows.Clear();
                                            TxtSupCode.Focus();
                                            String StrDeleteErrorResult;
                                            DataTable DeleteDtData = new DataTable();
                                            DeleteDtData = BL.InsertSupMat1(Convert.ToString(GrdSSuppMap[selectedRow, 1]), "Delete", DeleteDtData, "", "", "", "", "");
                                            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                            if (StrDeleteErrorResult == "547")
                                            {
                                                MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                            }
                                            else if (StrDeleteErrorResult == "No Error")
                                            {
                                                MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                                TxtSSupplierCode.Clear();
                                                GrdflxSuppPrice.Rows.Count = 2;
                                                GrdSkill.Rows.Clear();
                                                FillGrid();
                                                CmbPageSize.SelectedIndex = 0;
                                                this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                                                Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                                                FillGrid1();
                                                if (GrdSSuppMap.Rows.Count > 1)
                                                {
                                                    TxtPageNo.Text = "1";
                                                    TxtPageNo.ReadOnly = false;
                                                }
                                                else
                                                {
                                                    TxtPageNo.Text = "1";
                                                    TxtPageNo.ReadOnly = true;

                                                }


                                            }
                                            else
                                            {
                                                MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                                            }
                                        }
                                   //     SW.ApplicationLog("1/Vendor Vs Item Mapping/GrdSSuppMap_Click/Delete/16");
                                    }
                               // }
                            //}
                       // }
                   // }
                }
            }
        }

        private void GrdflxSuppPrice_MouseDoubleClick(object sender, MouseEventArgs e)
        {
            if (StrAction == "Save" || StrAction == "Update")
            {
                if (GrdflxSuppPrice.ColSel == 1)
                {
                    Callsearch("Skill");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ContractorRateCard");
                    FrmV.ShowDialog(this);

                  

                }
           }
        }

        private void GrdflxSuppPrice_MouseClick(object sender, MouseEventArgs e)
        {
           // AutoComplete();
          
        }

        private void textBox1_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.FlexAllowNumeric(textBox1, e);
        }

        private void textBox1_Validated(object sender, EventArgs e)
        {
            SW.NumberFormat(textBox1);
        }

        private void GrdflxSuppPrice_SetupEditor(object sender, RowColEventArgs e)
        {
           // GrdflxSuppPrice.Cols[1].Editor = this.textBox1;

            
           
        }

        private void Stringcheck()
        {
            for (int i = 0; i < GrdflxSuppPrice.Rows.Count - 1; i++)
            {
                if (Convert.ToString(GrdflxSuppPrice[i + 1, 2]) == "")
                {
                    GrdflxSuppPrice[i + 1, 2] = "0.00";
                }


            }
        }

        private void GrdflxSuppPrice_AfterEdit(object sender, RowColEventArgs e)
        {
            
            Stringcheck();

        }

        private void TxtSupCode_TextChanged(object sender, EventArgs e)
        {

        }


        private bool check()
        {

            bool Chk = false;
            DataTable CheckDtData = new DataTable();
            if (ChkReverseData("This Vendor ", "Tbl_ContractWorker", "VendorCode", TxtSupCode.Text, "", "", "ContractorRateCard") == false)
            {
                Chk = true;
                return true;

            }
            return Chk;
        }
        public bool ChkReverseData(String Msg, string strTblName, string strFieldName, string strData, string strFieldName1, string strData1, String Msg1)
        {
            bool _retChk = false;
            string _sql;
            SWOTCommon SW = new SWOTCommon();
            SqlConnection vmCon = SW.SwotConnection();
            if (strData1 != "" && strData != "")
            {
                _sql = "select count(*) Counts from " + strTblName + " where " + strFieldName + "='" + strData + "' and " + strFieldName1 + "='" + strData1 + "' ";
            }
            else
            {
                _sql = "select count(*) Counts from " + strTblName + " where " + strFieldName + "='" + strData + "' ";
            }
            SqlCommand vmcmd = new SqlCommand(_sql, vmCon);
            vmCon.Open();
            int _Counts = Convert.ToInt32(vmcmd.ExecuteScalar());
            if (_Counts > 0)
            {
                _retChk = false;

            }
            else
            {
                _retChk = true;
            }
            vmCon.Close();
            return _retChk;
        }

        private void TxtPartScode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("SupplierSCode");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ContractorRateCard");
            FrmV.ShowDialog(this);
        }

        private void TxtPartScode_KeyDown(object sender, KeyEventArgs e)
        {

            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("SupplierSCode");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ContractorRateCard");
                FrmV.Show(this);
            }
            else
            {
                e.SuppressKeyPress = false;
                e.Handled = true;
            }

            e.Handled = true;
        }

        private void TxtPartScode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("SupplierSCode");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ContractorRateCard");
                FrmV.Show(this);
                e.Handled = true;
            }
            e.Handled = true;
        }

        private void TxtPartScode_Leave(object sender, EventArgs e)
        {
            //try
            //{
            //    String PartNo, Partno1, OrderNo;
            //    int count = 0;
            //    for (int i = 0; i < GrdflxSuppPrice.Rows.Count - 1; i++)
            //    {
            //        PartNo = Convert.ToString(GrdflxSuppPrice[i + 1, 3]);
            //        if ((PartNo).ToUpper() == (TxtPartScode.Text).ToUpper())
            //        {
            //            //GrdflxSuppPrice.Select(i + 1, 3);
            //            //count = count + 1;
            //            CellStyle cs = GrdflxSuppPrice.Styles.Add("First");
            //            cs.BackColor = Color.Tomato;
            //            GrdflxSuppPrice.Rows[i + 1].Style = cs;
            //            /* GrdflxSuppPrice.SetCellStyle(i + 1, 1, NewStyle2);
            //             NewStyle2.BackColor = System.Drawing.Color.Tomato;*/
            //            return;
            //        }

            //    }

            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void GrdSSuppMap_MouseDoubleClick(object sender, MouseEventArgs e)
        {

        }

        private void GrdflxSuppPrice_AfterAddRow(object sender, RowColEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNocomp(GrdflxSuppPrice);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSkill_DoubleClick(object sender, EventArgs e)
        {
            if (GrdSkill.CurrentCell.ColumnIndex == 0)
            {
                Callsearch("Skill");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ContractorRateCard");
                FrmV.ShowDialog(this);
            }
        }

        private void GrdSkill_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if ((StrAction == "Save" || StrAction == "Update") && e.KeyCode != Keys.Escape)
               /* {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Skill");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ContractorRateCard");
                        FrmV.ShowDialog(this);
                    }
                    if (e.KeyCode == Keys.F2)
                    {
                        if (GrdflxSuppPrice.Rows.Count > 1)
                        {
                            SW.C1RowDelete(GrdflxSuppPrice);
                            SW.SWRowHeaderNocomp(GrdflxSuppPrice);
                        }
                    }
                  

                    else if (e.KeyCode == Keys.F3)
                    {
                        SW.C1RowInsert(GrdflxSuppPrice);
                        SW.SWRowHeaderNocomp(GrdflxSuppPrice);

                        int newRow = GrdflxSuppPrice.Rows.Count - 1;
                        GrdflxSuppPrice.RowSel = newRow;  // Select the newly inserted row
                        GrdflxSuppPrice.ColSel = 0;  // Optionally, set focus to the first column
                        GrdflxSuppPrice.Focus();  // Ensure the grid has focus for typing

                    }
                    if (e.KeyCode == Keys.Enter)
                    {
                        e.SuppressKeyPress = true;
                     
                        SW.SWFlexLastColRowGen(GrdflxSuppPrice, GrdflxSuppPrice.Cols.Count, 13);
                    }

                     
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }
                e.Handled = true;
            } */


                    if (e.KeyCode == Keys.Enter)
                    {
                        e.SuppressKeyPress = true;
                        SW.SWGridLastColRowGen(GrdSkill, 0, 13);
                    }
                if (e.KeyCode == Keys.F2)
                {
                    SW.STRowDelete(GrdSkill);
                   
                }

                if (e.KeyCode == Keys.F1)
                {
                    if (GrdSkill.CurrentCell.ColumnIndex == 0)
                    {

                        Callsearch("Skill");
                           SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ContractorRateCard");
                            FrmV.Show(this);
                      

                    }
                }

                //int keyCode = (int)Keys.F1;
                //if ((int)e.KeyCode == keyCode)
                //{
                //    Callsearch("Skill");
                //    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ContractorRateCard");
                //    FrmV.ShowDialog(this);
                //}


                if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdSkill.Rows.Insert(GrdSkill.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GrdSkill);
            }

            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSkill_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if ((StrAction == "Save" || StrAction == "Update") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Skill");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ContractorRateCard");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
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

        private void GrdSkill_CellValidated(object sender, DataGridViewCellEventArgs e)
        {
            
        }

    }
}
