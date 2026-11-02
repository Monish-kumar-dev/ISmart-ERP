using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using C1.Win.C1FlexGrid;
using System.Drawing.Printing;
using System.Xml;
using System.IO;
using System.Collections;
using System.Diagnostics;

namespace SWOT_MFG
{
    public partial class FrmLedgerMapping : Form
    {
        List<int> clickableRows = new List<int>();
        C1.Win.C1FlexGrid.CellRange cRange;
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        DataTable dt = new DataTable();
        DataSet DS = new DataSet();
    
        int _intIncNo;
        String StrAction, ErrorResult;
        public FrmLedgerMapping()
        {
            InitializeComponent();
        }

        private void FrmTrialBalance_Load(object sender, EventArgs e)
        {
           SW.SWRowHeaderNoComp(GrdTrial);
           SW.SetFunctionalrights("Accounts", "Ledger Mapping");
           StrAction = "Save";
           SW.SWFormButtonStatus(this, "Save");
           TxtPreparedByCode.Text = MdlAuto.StrUserName;
           TxtPreparedByName.Text = MdlAuto.StrUserName;
           TxtAccountYear.Text = SW.AccountYear();
           TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
           TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
           if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
           {
               TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);

           }
         //  CodeGen();
          // FillGrid("ShowAll");
           CmbType.Text = "Location";
        }
        private void CodeGen()
        {
            _intIncNo = SW.SWGetMaxCode("Tbl_LedgerMappingHd", "incno", "", "", "", "");
            TxtCode.Text = Convert.ToString(string.Format("{0:D3}", _intIncNo));
            TxtAccyear.Text = MdlAuto.StrAccYear;
        }

        private void ComboFill()
        {
            try
            {
                DataTable DtState = new DataTable();
                CmbCostCentercategory.Items.Clear();
                DtState = BL.SelectLedgerMapping("", "", "", "CostCenterCategry", "", "", "","","","","");
                if (DtState.Rows.Count > 0)
                {

                    //CmbCostCentercategory.Items.Add("SELECT");
                    for (int i = 0; i < DtState.Rows.Count; i++)
                    {
                        CmbCostCentercategory.Items.Add(DtState.Rows[i]["CostCategoryName"].ToString());
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "Location":
                        SW.SWComSearch("select distinct  LocationCode,LocationName from  Tbl_Location ", "Location", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "CostCenter":
                       
                            SW.SWComSearch("select distinct    CostCenterCode,CostCenterName from Tbl_CostCenter where CostCategoryName='" + CmbCostCentercategory.Text + "' ", "CostCenter", "CostCenterCode", "CostCenterName", this, "where", "CostCenter Code", "CostCenter Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                          break;
                    //case "Code":

                    //      SW.SWComSearch("select distinct    LedgerMapCode,CostCenterCategoryCode,CostCenterCode from Tbl_LedgerMappingHd ", "Code", "LedgerMapCode", "CostCenterCategoryCode", this, "", "Code", "CostCenterCategory ", "Asc", "CostCenterCode", "Cost Center", "", "", "", "", "", "", "", "", "", 0, "");
                    //      break;

                    case "SLocation":
                          string str = " select Distinct a.LocationCode,d.LocationName from  Tbl_LedgerMappingHd a,Tbl_CostCenter b ,Tbl_CostCategory c,tbl_Location d where a.CostCenterCode=b.CostCenterCode   and a.CostCenterCategoryCode =c.CostCategoryName and a.locationCode=d.LocationCode  and a.AccYear='" + MdlAuto.StrAccYear + "' ";
                          if (TxtSRoleCode.Text != "")
                          {
                              str = str + "and" + " " + "a.CostCenterCategoryCode=" + "'" + TxtSRoleCode.Text + "'";
                          }
                          if (TxtSCostCenterName.Text != "")
                          {
                              str = str + "and" + " " + "a.CostCenterCode=" + "'" + TxtsCostcenteCode.Text + "'";
                          }

                          SW.SWComSearch(str, "SLocation", " a.LocationCode", "d.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                          break;
                    case "EditCostCenter":
                          string str1 = " select Distinct a.CostCenterCode,b.CostCenterName from  Tbl_LedgerMappingHd a,Tbl_CostCenter b ,Tbl_CostCategory c,tbl_Location d where a.CostCenterCode=b.CostCenterCode   and a.CostCenterCategoryCode =c.CostCategoryName and a.locationCode=d.LocationCode  and a.AccYear='" + MdlAuto.StrAccYear + "' ";
                          if (TxtSLocationName.Text != "")
                          {
                              str1 = str1 + "and" + " " + "a.LocationCode=" + "'" + TxtsLocationCode.Text + "'";
                          }
                          if (TxtSRoleCode.Text != "")
                          {
                              str1 = str1 + "and" + " " + "a.CostCenterCategoryCode=" + "'" + TxtSRoleCode.Text + "'";
                          }

                          SW.SWComSearch(str1, "EditCostCenter", " a.CostCenterCode", "b.CostCenterName", this, "where", "CostCenter Code ", "CostCenter Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                          break;
                    case "Code":
                          string str2 = "  select Distinct c.CostCategoryCode,a.CostCenterCategoryCode from  Tbl_LedgerMappingHd a,Tbl_CostCenter b ,Tbl_CostCategory c,tbl_Location d where a.CostCenterCode=b.CostCenterCode   and a.CostCenterCategoryCode =c.CostCategoryName and a.locationCode=d.LocationCode  and a.AccYear='" + MdlAuto.StrAccYear + "' ";
                          if (TxtsLocationCode.Text != "")
                          {
                              str2 = str2 + "and" + " " + "a.LocationCode=" + "'" + TxtsLocationCode.Text + "'";
                          }
                          if (TxtSCostCenterName.Text != "")
                          {
                              str2 = str2 + "and" + " " + "a.CostCenterCode=" + "'" + TxtsCostcenteCode.Text + "'";
                          }

                          SW.SWComSearch(str2, "Code", "c.CostCategoryCode", "a.CostCenterCategoryCode", this, "where", "CostCenterCategory Code ", "CostCenterCategory Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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
                    case "Location":

                        TxtlocationCode.Text = FrmView.listvar;
                        Txtlocationname.Text = FrmView.ListSubVar;
                         break;
                    case "CostCenter":
                         TxtCostcenterCode.Text = FrmView.listvar;
                         TxtCostcenterName.Text = FrmView.ListSubVar;
                         break;
                    case "Code":
                         TxtSRoleCode.Text = FrmView.ListSubVar;
                         TxtsMainCateCode.Text = FrmView.listvar;
                         break;
                    case "EditCostCenter":
                         TxtsCostcenteCode.Text = FrmView.listvar;
                         TxtSCostCenterName.Text = FrmView.ListSubVar;
                         break;
                    case "SLocation":
                         TxtsLocationCode.Text = FrmView.listvar;
                         TxtSLocationName.Text = FrmView.ListSubVar;
                         break;


                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

      

        


        private void FrmTrialBalance_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                if (e.CloseReason == CloseReason.TaskManagerClosing)
                {
                    //SqlConnection con = SW.SwotConnection();
                    //con.Open();
                    //SqlCommand cmd = new SqlCommand("Update Tbl_LoginDetails Set LoginStatus=0 Where UserName='" + MdlAuto.StrUserName + "'", con);
                    //SqlDataReader TheReader = cmd.ExecuteReader();
                    //TheReader.Close();
                    //con.Close();
                    Environment.Exit(0);
                }
                e.Cancel = true;
                SW.SWCallSave(this, "EXIT");
                SW.SetFunctionalrights("Accounts", "Ledger Mapping");
                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmTrialBalance_KeyPress(object sender, KeyPressEventArgs e)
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
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

       

        private void BtnExport_Click(object sender, EventArgs e)
        {
            if (CmbPrint.Text == "Export To Excel")
            {
                SaveFileDialog sfd = new SaveFileDialog();
                
                sfd.Filter = "Excel (*.xls)|*.xls";

                if (sfd.ShowDialog() == DialogResult.OK)
                {
                    GrdTrial.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                    System.Diagnostics.Process.Start(sfd.FileName);
                }
            }
        }

        private void CmbPrint_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void CmbPrint_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
       }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if (CmbType.Text == "Location")
                {
                    if (TxtlocationCode.Text == "")
                    {
                        MessageBox.Show("Location should not be empty");
                        return;
                    }
                    CmbCostCentercategory.Enabled = false;
                    TxtCostcenterName.Text = "";
                    CmbCostCentercategory.SelectedIndex = -1;
                    if (!SW.ChkRepeatData("Tbl_LedgerMappinghd", "LocationCode", TxtlocationCode.Text))
                    {
                        //  MessageBox.Show(TxtlocationCode.Text + " is already Exist", SW.strCompanyName);
                        return;
                    }
                }
                else if (CmbType.Text == "Cost Center")
                {
                    if (CmbCostCentercategory.Text == "")
                    {
                        MessageBox.Show("Cost Center Category should not be empty");
                        return;
                    }
                    if (TxtCostcenterName.Text == "")
                    {
                        MessageBox.Show("Cost Center should not be empty");
                        return;
                    }
                    if (!SW.ChkRepeatData("Tbl_LedgerMappinghd", "CostCenterCode", TxtCostcenterCode.Text))
                    {
                        // MessageBox.Show(TxtCostcenterCode.Text + " is already Exist", SW.strCompanyName);
                        return;
                    }
                }

                if (BtnSubmit.Text == "&Submit")
                {
                    Process("", "");
                }

            }
            else
            {
                if (CmbType.Text == "Location")
                {
                    
                    Process("Location", TxtlocationCode.Text);
                }
                else if (CmbType.Text == "Cost Center")
                {
                    
                    Process("Cost Center", TxtCostcenterCode.Text);
                } 
            }
        }

        private void Process(string Type,string Code)
        {
            String mainGroupName = "";
            bool readonlyFlag = false;
            clickableRows = new List<int>();
            GrdTrial.Rows = 1;
            DataTable DtMainGroup = new DataTable();
            DtMainGroup.Rows.Clear();
            if (ChkShowAll.Checked == true)
            {
                DtMainGroup = BL.SelectLedgerMapping("", "", "", "CostCenterMainGroup", MdlAuto.StrAccYear, "", "", "", "", "", "");
            }
            else
            {
                DtMainGroup = BL.SelectLedgerMapping("", "", "", "CostCenterMainGroupShow", MdlAuto.StrAccYear, "", "", "", "", "", "");
            }

            if (DtMainGroup.Rows.Count > 0)
            {
                DataTable DtSchCategory = new DataTable();
                DataTable DtSchCategoryAll = new DataTable();
                DataTable DtGroupHead = new DataTable();
                DataTable DtAccHead = new DataTable();
                DataTable DtAccCode = new DataTable();
                DtSchCategoryAll = BL.SelectLedgerMapping("", "", "", "viwAccountList", MdlAuto.StrAccYear, "", "", "", "", "", "");
                DataTable DtCheckUpdate = new DataTable();
                if (Type == "Location")
                {
                    DtCheckUpdate = BL.SelectLedgerMapping("", "", "", "SelectDtLoc", "", "", "", Code, "", "", "");
                }
                else if (Type == "Cost Center")
                {
                    DtCheckUpdate = BL.SelectLedgerMapping("", "", "", "SelectDtCos", "", "", "", Code, "", "", "");
                }

                GrdTrial.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                GrdTrial.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, GrdTrial.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                GrdTrial.Tree.Style = TreeStyleFlags.Simple;
                GrdTrial.Tree.Column = 0;
                //  set merging, dragging and freezing permissions
                GrdTrial.AllowMerging = AllowMergingEnum.RestrictCols;
                GrdTrial.AllowDragging = AllowDraggingEnum.None;
                GrdTrial.AllowFreezing = AllowFreezingEnum.None;
                GrdTrial.AllowSorting = AllowSortingEnum.None;

                GrdTrial[0, 0] = "Account Code";
                GrdTrial[0, 1] = "Account Name";
                GrdTrial[0, 2] = "Select";
              //  GrdTrial[0, 3] = "CostCenter Applicable";


                GrdTrial.set_ColWidth(0, 200);
                GrdTrial.set_ColWidth(1, 300);
                GrdTrial.set_ColWidth(2, 150);
              //  GrdTrial.set_ColWidth(3, 150);
                GrdTrial.OutlineCol = 0;
                int j = 0;
                for (int w = 0; w < DtMainGroup.Rows.Count; w++)
                {
                    GrdTrial.Rows = GrdTrial.Rows + 1;
                    GrdTrial[GrdTrial.Rows - 1, 0] = DtMainGroup.Rows[w]["MainGroup"].ToString();
                    mainGroupName = DtMainGroup.Rows[w]["MainGroup"].ToString();
                    if (mainGroupName == "INDIRECT EXPENSES" || mainGroupName == "DIRECT EXPENSES")
                    {
                        clickableRows.Add(GrdTrial.Rows - 1);
                        readonlyFlag = false;
                    }
                    else
                    {
                        readonlyFlag = true;
                    }
                    GrdTrial[GrdTrial.Rows - 1, 1] = "Select All";
                    GrdTrial.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, GrdTrial.Rows - 1, 0, GrdTrial.Rows - 1, GrdTrial.Cols - 1, true);
                    GrdTrial.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GrdTrial.Rows - 1, 0, GrdTrial.Rows - 1, GrdTrial.Cols - 1, Color.LightCoral);
                    GrdTrial.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, GrdTrial.Rows - 1, 0, GrdTrial.Rows - 1, GrdTrial.Cols - 1, Color.Black);
                    DtSchCategory.Rows.Clear();
                    DtSchCategory.Columns.Clear();

                    if (ChkShowAll.Checked == true)
                    {
                        var Results1 = (from row in DtSchCategoryAll.AsEnumerable()
                                        where ((row.Field<string>("MainGroup") == Convert.ToString(DtMainGroup.Rows[w]["MainGroup"])))
                                        select new
                                        {
                                            SchCategory = row.Field<string>("SchCategory")
                                        }).Distinct();
                        if (Results1.Any())
                        {
                            DtSchCategory.Columns.Add("SchCategory", typeof(string));
                            foreach (var item in Results1)
                            {
                                DtSchCategory.Rows.Add(item.SchCategory);
                            }
                        }
                      //  DtSchCategory = BL.SelectLedgerMapping("", "", "", "CostCenterSchCategory", MdlAuto.StrAccYear, "", "", DtMainGroup.Rows[w]["MainGroup"].ToString(), "", "", "");
                    }
                    else
                    {
                        if (Convert.ToString(DtMainGroup.Rows[w]["MainGroup"]) == "INDIRECT EXPENSES" || Convert.ToString(DtMainGroup.Rows[w]["MainGroup"]) == "DIRECT EXPENSES")
                        {
                            var Results1 = (from row in DtSchCategoryAll.AsEnumerable()
                                           where ((row.Field<string>("MainGroup") == Convert.ToString(DtMainGroup.Rows[w]["MainGroup"])))
                                           select new 
                                           {
                                               SchCategory =row.Field<string>("SchCategory")
                                           }).Distinct();
                            if (Results1.Any())
                            {
                                DtSchCategory.Columns.Add("SchCategory", typeof(string));
                                foreach (var item in Results1)
                                {
                                    DtSchCategory.Rows.Add(item.SchCategory);
                                }
                            }
                        }
                       // DtSchCategory = BL.SelectLedgerMapping("", "", "", "CostCenterSchCategoryShow", MdlAuto.StrAccYear, "", "", DtMainGroup.Rows[w]["MainGroup"].ToString(), "", "", "");
                    }
                    //*** Level One ***//
                    if (DtSchCategory.Rows.Count > 0)
                    {
                        for (int i = 0; i < DtSchCategory.Rows.Count; i++)
                        {
                            if (readonlyFlag == false) clickableRows.Add(GrdTrial.Rows);
                            GrdTrial.Rows = GrdTrial.Rows + 1;
                            // GrdComSF.set_IsSubtotal(GrdComSF.Rows - 1, false);
                            GrdTrial[GrdTrial.Rows - 1, 0] = "I" + " " + DtSchCategory.Rows[i]["SchCategory"].ToString();
                            GrdTrial.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GrdTrial.Rows - 1, 0, GrdTrial.Rows - 1, GrdTrial.Cols - 1, Color.Khaki);

                            DtGroupHead.Rows.Clear();
                            DtGroupHead.Columns.Clear();
                            if (ChkShowAll.Checked == true)
                            {
                                var Results1 = (from row in DtSchCategoryAll.AsEnumerable()
                                                where ((row.Field<string>("MainGroup") == Convert.ToString(DtMainGroup.Rows[w]["MainGroup"]) && row.Field<string>("SchCategory") == Convert.ToString(DtSchCategory.Rows[i]["SchCategory"])))
                                                select new
                                                {
                                                    UnderGroupHeaderName = row.Field<string>("UnderGroupHeaderName")
                                                }).Distinct();
                                if (Results1.Any())
                                {
                                    DtGroupHead.Columns.Add("UnderGroupHeaderName", typeof(string));
                                    foreach (var item in Results1)
                                    {
                                        DtGroupHead.Rows.Add(item.UnderGroupHeaderName);
                                    }
                                }

                               // DtGroupHead = BL.SelectLedgerMapping("", "", "", "CostCenterGroupHeadName", MdlAuto.StrAccYear, "", "", DtMainGroup.Rows[w]["MainGroup"].ToString(), DtSchCategory.Rows[i]["SchCategory"].ToString(), "", "");
                            }
                            else
                            {
                                if (Convert.ToString(DtMainGroup.Rows[w]["MainGroup"]) == "INDIRECT EXPENSES" || Convert.ToString(DtMainGroup.Rows[w]["MainGroup"]) == "DIRECT EXPENSES")
                                {
                                    var Results1 = (from row in DtSchCategoryAll.AsEnumerable()
                                                    where ((row.Field<string>("MainGroup") == Convert.ToString(DtMainGroup.Rows[w]["MainGroup"]) && row.Field<string>("SchCategory") == Convert.ToString(DtSchCategory.Rows[i]["SchCategory"])))
                                                    select new
                                                    {
                                                        UnderGroupHeaderName = row.Field<string>("UnderGroupHeaderName")
                                                    }).Distinct();
                                    if (Results1.Any())
                                    {
                                        DtGroupHead.Columns.Add("UnderGroupHeaderName", typeof(string));
                                        foreach (var item in Results1)
                                        {
                                            DtGroupHead.Rows.Add(item.UnderGroupHeaderName);
                                        }
                                    }
                                }

                                //DtGroupHead = BL.SelectLedgerMapping("", "", "", "CostCenterGroupHeadNameShow", MdlAuto.StrAccYear, "", "", DtMainGroup.Rows[w]["MainGroup"].ToString(), DtSchCategory.Rows[i]["SchCategory"].ToString(), "", "");
                            }
                            if (DtGroupHead.Rows.Count > 0)
                            {
                                for (int n = 0; n < DtGroupHead.Rows.Count; n++)
                                {
                                    if (readonlyFlag == false) clickableRows.Add(GrdTrial.Rows);
                                    GrdTrial.Rows = GrdTrial.Rows + 1;
                                    GrdTrial[GrdTrial.Rows - 1, 0] = "II" + " " + DtGroupHead.Rows[n]["UnderGroupHeaderName"].ToString();
                                    GrdTrial.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GrdTrial.Rows - 1, 0, GrdTrial.Rows - 1, GrdTrial.Cols - 1, Color.Yellow);

                                    DtAccHead.Rows.Clear();
                                    DtAccHead.Columns.Clear();
                                    if (ChkShowAll.Checked == true)
                                    {
                                        var Results1 = (from row in DtSchCategoryAll.AsEnumerable()
                                                        where ((row.Field<string>("MainGroup") == Convert.ToString(DtMainGroup.Rows[w]["MainGroup"]) && row.Field<string>("SchCategory") == Convert.ToString(DtSchCategory.Rows[i]["SchCategory"])
                                                        && row.Field<string>("UnderGroupHeaderName") == Convert.ToString(DtGroupHead.Rows[n]["UnderGroupHeaderName"])))
                                                        select new
                                                        {
                                                            AccHead = row.Field<string>("AccHead")
                                                        }).Distinct();
                                        if (Results1.Any())
                                        {
                                            DtAccHead.Columns.Add("AccHead", typeof(string));
                                            foreach (var item in Results1)
                                            {
                                                DtAccHead.Rows.Add(item.AccHead);
                                            }
                                        }

                                      //  DtAccHead = BL.SelectLedgerMapping("", "", "", "CostCenterAccHead", MdlAuto.StrAccYear, "", "", DtMainGroup.Rows[w]["MainGroup"].ToString(), DtSchCategory.Rows[i]["SchCategory"].ToString(), DtGroupHead.Rows[n]["UnderGroupHeaderName"].ToString(), "");
                                    }
                                    else
                                    {
                                        if (Convert.ToString(DtMainGroup.Rows[w]["MainGroup"]) == "INDIRECT EXPENSES" || Convert.ToString(DtMainGroup.Rows[w]["MainGroup"]) == "DIRECT EXPENSES")
                                        {
                                            var Results1 = (from row in DtSchCategoryAll.AsEnumerable()
                                                            where ((row.Field<string>("MainGroup") == Convert.ToString(DtMainGroup.Rows[w]["MainGroup"]) && row.Field<string>("SchCategory") == Convert.ToString(DtSchCategory.Rows[i]["SchCategory"])
                                                            && row.Field<string>("UnderGroupHeaderName") == Convert.ToString(DtGroupHead.Rows[n]["UnderGroupHeaderName"])))
                                                            select new
                                                            {
                                                                AccHead = row.Field<string>("AccHead")
                                                            }).Distinct();
                                            if (Results1.Any())
                                            {
                                                DtAccHead.Columns.Add("AccHead", typeof(string));
                                                foreach (var item in Results1)
                                                {
                                                    DtAccHead.Rows.Add(item.AccHead);
                                                }
                                            }
                                        }

                                        //DtAccHead = BL.SelectLedgerMapping("", "", "", "CostCenterAccHeadShow", MdlAuto.StrAccYear, "", "", DtMainGroup.Rows[w]["MainGroup"].ToString(), DtSchCategory.Rows[i]["SchCategory"].ToString(), DtGroupHead.Rows[n]["UnderGroupHeaderName"].ToString(), "");
                                    }
                                    if (DtAccHead.Rows.Count > 0)
                                    {
                                        for (int k = 0; k < DtAccHead.Rows.Count; k++)
                                        {
                                            if (readonlyFlag == false) clickableRows.Add(GrdTrial.Rows);
                                            GrdTrial.Rows = GrdTrial.Rows + 1;
                                            GrdTrial[GrdTrial.Rows - 1, 0] = "III" + " " + DtAccHead.Rows[k]["AccHead"].ToString();
                                            GrdTrial.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GrdTrial.Rows - 1, 0, GrdTrial.Rows - 1, GrdTrial.Cols - 1, Color.Green);
                                            DtAccCode.Rows.Clear();
                                            if (ChkShowAll.Checked == true)
                                            {
                                                var Results1 = from row in DtSchCategoryAll.AsEnumerable()
                                                               where ((row.Field<string>("MainGroup") == Convert.ToString(DtMainGroup.Rows[w]["MainGroup"]) && row.Field<string>("SchCategory") == Convert.ToString(DtSchCategory.Rows[i]["SchCategory"])
                                                               && row.Field<string>("UnderGroupHeaderName") == Convert.ToString(DtGroupHead.Rows[n]["UnderGroupHeaderName"])
                                                               && row.Field<string>("AccHead") == Convert.ToString(DtAccHead.Rows[k]["AccHead"])))
                                                               select row;

                                                if (Results1.Any())
                                                {
                                                    DtAccCode = Results1.CopyToDataTable();
                                                }

                                                //DtAccCode = BL.SelectLedgerMapping("", "", "", "CostCenterAccCode", MdlAuto.StrAccYear, "", "", DtMainGroup.Rows[w]["MainGroup"].ToString(), DtSchCategory.Rows[i]["SchCategory"].ToString(), DtGroupHead.Rows[n]["UnderGroupHeaderName"].ToString(), DtAccHead.Rows[k]["AccHead"].ToString());
                                            }
                                            else
                                            {
                                                if (Convert.ToString(DtMainGroup.Rows[w]["MainGroup"]) == "INDIRECT EXPENSES" || Convert.ToString(DtMainGroup.Rows[w]["MainGroup"]) == "DIRECT EXPENSES")
                                                {
                                                    var Results1 = from row in DtSchCategoryAll.AsEnumerable()
                                                                   where ((row.Field<string>("MainGroup") == Convert.ToString(DtMainGroup.Rows[w]["MainGroup"]) && row.Field<string>("SchCategory") == Convert.ToString(DtSchCategory.Rows[i]["SchCategory"])
                                                                   && row.Field<string>("UnderGroupHeaderName") == Convert.ToString(DtGroupHead.Rows[n]["UnderGroupHeaderName"])
                                                                     && row.Field<string>("AccHead") == Convert.ToString(DtAccHead.Rows[k]["AccHead"])))
                                                                   select row;

                                                    if (Results1.Any())
                                                    {
                                                        DtAccCode = Results1.CopyToDataTable();
                                                    }
                                                }

                                               // DtAccCode = BL.SelectLedgerMapping("", "", "", "CostCenterAccCodeShow", MdlAuto.StrAccYear, "", "", DtMainGroup.Rows[w]["MainGroup"].ToString(), DtSchCategory.Rows[i]["SchCategory"].ToString(), DtGroupHead.Rows[n]["UnderGroupHeaderName"].ToString(), DtAccHead.Rows[k]["AccHead"].ToString());
                                            }
                                            if (DtAccCode.Rows.Count > 0)
                                            {
                                                for (int S = 0; S < DtAccCode.Rows.Count; S++)
                                                {
                                                    if (readonlyFlag == false) clickableRows.Add(GrdTrial.Rows);
                                                    GrdTrial.Rows = GrdTrial.Rows + 1;
                                                    if (BtnSubmit.Text == "&Update")
                                                    {
                                                        if (DtCheckUpdate.Rows.Count > 0)
                                                        {
                                                            var Results1 = from row in DtCheckUpdate.AsEnumerable()
                                                                           where ((row.Field<string>("AccCode") == Convert.ToString(DtAccCode.Rows[S]["AccCode"])))
                                                                           select row;
                                                            DataTable Final = new DataTable();
                                                            if (Results1.Any())
                                                            {
                                                                Final = Results1.CopyToDataTable();
                                                            }

                                                            //for (int u = 0; u < Final.Rows.Count; u++)
                                                            //{
                                                            if (Final.Rows.Count > 0)
                                                            {
                                                                GrdTrial[GrdTrial.Rows - 1, 0] = DtAccCode.Rows[S]["AccCode"].ToString();
                                                                GrdTrial[GrdTrial.Rows - 1, 1] = DtAccCode.Rows[S]["AccName"].ToString();
                                                                if (Type == "Location")
                                                                {
                                                                    if (Convert.ToString(Final.Rows[0]["LocationAccess"]) != "")
                                                                    {
                                                                        GrdTrial[GrdTrial.Rows - 1, 2] = true;
                                                                    }
                                                                    else
                                                                    {
                                                                        GrdTrial[GrdTrial.Rows - 1, 2] = false;
                                                                    }
                                                                }
                                                                else if (Type == "Cost Center")
                                                                {
                                                                    if (Convert.ToString(Final.Rows[0]["CostCenterAccess"]) != "")
                                                                    {
                                                                        GrdTrial[GrdTrial.Rows - 1, 2] = true;
                                                                    }
                                                                    else
                                                                    {
                                                                        GrdTrial[GrdTrial.Rows - 1, 2] = false;
                                                                    }
                                                                }
                                                                GrdTrial[GrdTrial.Rows - 1, 4] = "Applicable";
                                                            }
                                                            else
                                                            {
                                                                GrdTrial[GrdTrial.Rows - 1, 0] = DtAccCode.Rows[S]["AccCode"].ToString();
                                                                GrdTrial[GrdTrial.Rows - 1, 1] = DtAccCode.Rows[S]["AccName"].ToString();
                                                                GrdTrial[GrdTrial.Rows - 1, 4] = "Applicable";
                                                                GrdTrial.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GrdTrial.Rows - 1, 0, GrdTrial.Rows - 1, GrdTrial.Cols - 1, Color.White);
                                                            }
                                                           // }
                                                        }
                                                        else
                                                        {

                                                            GrdTrial[GrdTrial.Rows - 1, 0] = DtAccCode.Rows[S]["AccCode"].ToString();
                                                            GrdTrial[GrdTrial.Rows - 1, 1] = DtAccCode.Rows[S]["AccName"].ToString();
                                                            GrdTrial[GrdTrial.Rows - 1, 4] = "Applicable";
                                                            GrdTrial.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GrdTrial.Rows - 1, 0, GrdTrial.Rows - 1, GrdTrial.Cols - 1, Color.White);
                                                        }

                                                    }
                                                    else
                                                    {
                                                        GrdTrial[GrdTrial.Rows - 1, 0] = DtAccCode.Rows[S]["AccCode"].ToString();
                                                        GrdTrial[GrdTrial.Rows - 1, 1] = DtAccCode.Rows[S]["AccName"].ToString();
                                                        GrdTrial[GrdTrial.Rows - 1, 4] = "Applicable";
                                                        GrdTrial.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GrdTrial.Rows - 1, 0, GrdTrial.Rows - 1, GrdTrial.Cols - 1, Color.White);
                                                    }

                                                }
                                            }

                                        }
                                    }
                                }
                            }
                            else
                            {
                                DtAccHead.Rows.Clear();
                                DtAccHead.Columns.Clear();
                                if (ChkShowAll.Checked == true)
                                {
                                    var Results1 = (from row in DtSchCategoryAll.AsEnumerable()
                                                    where ((row.Field<string>("MainGroup") == Convert.ToString(DtMainGroup.Rows[w]["MainGroup"]) && row.Field<string>("SchCategory") == Convert.ToString(DtSchCategory.Rows[i]["SchCategory"])
                                                    && row.Field<string>("UnderGroupHeaderName") == ""))
                                                    select new
                                                    {
                                                        AccHead = row.Field<string>("AccHead")
                                                    }).Distinct();
                                    if (Results1.Any())
                                    {
                                        DtAccHead.Columns.Add("AccHead", typeof(string));
                                        foreach (var item in Results1)
                                        {
                                            DtAccHead.Rows.Add(item.AccHead);
                                        }
                                    }
                                   // DtAccHead = BL.SelectLedgerMapping("", "", "", "CostCenterAccHead1", MdlAuto.StrAccYear, "", "", DtMainGroup.Rows[w]["MainGroup"].ToString(), DtSchCategory.Rows[i]["SchCategory"].ToString(), "", "");
                                }
                                else
                                {
                                    if (Convert.ToString(DtMainGroup.Rows[w]["MainGroup"]) == "INDIRECT EXPENSES" || Convert.ToString(DtMainGroup.Rows[w]["MainGroup"]) == "DIRECT EXPENSES")
                                    {
                                        var Results1 = (from row in DtSchCategoryAll.AsEnumerable()
                                                        where ((row.Field<string>("MainGroup") == Convert.ToString(DtMainGroup.Rows[w]["MainGroup"]) && row.Field<string>("SchCategory") == Convert.ToString(DtSchCategory.Rows[i]["SchCategory"])
                                                        && row.Field<string>("UnderGroupHeaderName") == ""))
                                                        select new
                                                        {
                                                            AccHead = row.Field<string>("AccHead")
                                                        }).Distinct();
                                        if (Results1.Any())
                                        {
                                            DtAccHead.Columns.Add("AccHead", typeof(string));
                                            foreach (var item in Results1)
                                            {
                                                DtAccHead.Rows.Add(item.AccHead);
                                            }
                                        }
                                    }

                                   // DtAccHead = BL.SelectLedgerMapping("", "", "", "CostCenterAccHead1Show", MdlAuto.StrAccYear, "", "", DtMainGroup.Rows[w]["MainGroup"].ToString(), DtSchCategory.Rows[i]["SchCategory"].ToString(), "", "");
                                }
                                if (DtAccHead.Rows.Count > 0)
                                {
                                    for (int k = 0; k < DtAccHead.Rows.Count; k++)
                                    {
                                        if (readonlyFlag == false) clickableRows.Add(GrdTrial.Rows);
                                        GrdTrial.Rows = GrdTrial.Rows + 1;
                                        GrdTrial[GrdTrial.Rows - 1, 0] = "II" + " " + DtAccHead.Rows[k]["AccHead"].ToString();
                                        GrdTrial.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GrdTrial.Rows - 1, 0, GrdTrial.Rows - 1, GrdTrial.Cols - 1, Color.Green);
                                        DtAccCode.Rows.Clear();
                                        if (ChkShowAll.Checked == true)
                                        {
                                            var Results1 = from row in DtSchCategoryAll.AsEnumerable()
                                                           where ((row.Field<string>("MainGroup") == Convert.ToString(DtMainGroup.Rows[w]["MainGroup"]) && row.Field<string>("SchCategory") == Convert.ToString(DtSchCategory.Rows[i]["SchCategory"])
                                                           && row.Field<string>("UnderGroupHeaderName") == ""
                                                             && row.Field<string>("AccHead") == Convert.ToString(DtAccHead.Rows[k]["AccHead"])))
                                                           select row;

                                            if (Results1.Any())
                                            {
                                                DtAccCode = Results1.CopyToDataTable();
                                            }
                                           // DtAccCode = BL.SelectLedgerMapping("", "", "", "CostCenterAccCode1", MdlAuto.StrAccYear, "", "", DtMainGroup.Rows[w]["MainGroup"].ToString(), DtSchCategory.Rows[i]["SchCategory"].ToString(), "", DtAccHead.Rows[k]["AccHead"].ToString());
                                        }
                                        else
                                        {
                                            if (Convert.ToString(DtMainGroup.Rows[w]["MainGroup"]) == "INDIRECT EXPENSES" || Convert.ToString(DtMainGroup.Rows[w]["MainGroup"]) == "DIRECT EXPENSES")
                                            {
                                                var Results1 = from row in DtSchCategoryAll.AsEnumerable()
                                                               where ((row.Field<string>("MainGroup") == Convert.ToString(DtMainGroup.Rows[w]["MainGroup"]) && row.Field<string>("SchCategory") == Convert.ToString(DtSchCategory.Rows[i]["SchCategory"])
                                                               && row.Field<string>("UnderGroupHeaderName") == ""
                                                                 && row.Field<string>("AccHead") == Convert.ToString(DtAccHead.Rows[k]["AccHead"])))
                                                               select row;

                                                if (Results1.Any())
                                                {
                                                    DtAccCode = Results1.CopyToDataTable();
                                                }
                                            }

                                           // DtAccCode = BL.SelectLedgerMapping("", "", "", "CostCenterAccCode1Show", MdlAuto.StrAccYear, "", "", DtMainGroup.Rows[w]["MainGroup"].ToString(), DtSchCategory.Rows[i]["SchCategory"].ToString(), "", DtAccHead.Rows[k]["AccHead"].ToString());
                                        }
                                        if (DtAccCode.Rows.Count > 0)
                                        {
                                            for (int S = 0; S < DtAccCode.Rows.Count; S++)
                                            {

                                                if (readonlyFlag == false) clickableRows.Add(GrdTrial.Rows);
                                                GrdTrial.Rows = GrdTrial.Rows + 1;
                                                if (BtnSubmit.Text == "&Update")
                                                {
                                                    if (DtCheckUpdate.Rows.Count > 0)
                                                    {
                                                        var Results1 = from row in DtCheckUpdate.AsEnumerable()
                                                                       where ((row.Field<string>("AccCode") == Convert.ToString(DtAccCode.Rows[S]["AccCode"])))
                                                                       select row;
                                                        DataTable Final = new DataTable();
                                                        if (Results1.Any())
                                                        {
                                                            Final = Results1.CopyToDataTable();
                                                        }

                                                        //for (int u = 0; u < DtCheckUpdate.Rows.Count; u++)
                                                        //{
                                                        if (Final.Rows.Count > 0)
                                                        {
                                                            GrdTrial[GrdTrial.Rows - 1, 0] = DtAccCode.Rows[S]["AccCode"].ToString();
                                                            GrdTrial[GrdTrial.Rows - 1, 1] = DtAccCode.Rows[S]["AccName"].ToString();
                                                            if (Type == "Location")
                                                            {
                                                                if (Convert.ToString(Final.Rows[0]["LocationAccess"]) != "")
                                                                {
                                                                    GrdTrial[GrdTrial.Rows - 1, 2] = true;
                                                                }
                                                                else
                                                                {
                                                                    GrdTrial[GrdTrial.Rows - 1, 2] = false;
                                                                }
                                                            }
                                                            else if (Type == "Cost Center")
                                                            {
                                                                if (Convert.ToString(Final.Rows[0]["CostCenterAccess"]) != "")
                                                                {
                                                                    GrdTrial[GrdTrial.Rows - 1, 2] = true;
                                                                }
                                                                else
                                                                {
                                                                    GrdTrial[GrdTrial.Rows - 1, 2] = false;
                                                                }
                                                            }
                                                            GrdTrial[GrdTrial.Rows - 1, 4] = "Applicable";
                                                        }
                                                        else
                                                        {
                                                            GrdTrial[GrdTrial.Rows - 1, 0] = DtAccCode.Rows[S]["AccCode"].ToString();
                                                            GrdTrial[GrdTrial.Rows - 1, 1] = DtAccCode.Rows[S]["AccName"].ToString();
                                                            GrdTrial[GrdTrial.Rows - 1, 4] = "Applicable";
                                                            GrdTrial.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GrdTrial.Rows - 1, 0, GrdTrial.Rows - 1, GrdTrial.Cols - 1, Color.White);
                                                        }
                                                     //   }


                                                    }
                                                    else
                                                    {
                                                        GrdTrial[GrdTrial.Rows - 1, 0] = DtAccCode.Rows[S]["AccCode"].ToString();
                                                        GrdTrial[GrdTrial.Rows - 1, 1] = DtAccCode.Rows[S]["AccName"].ToString();
                                                        GrdTrial[GrdTrial.Rows - 1, 4] = "Applicable";
                                                        GrdTrial.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GrdTrial.Rows - 1, 0, GrdTrial.Rows - 1, GrdTrial.Cols - 1, Color.White);
                                                    }
                                                }
                                                else
                                                {
                                                    GrdTrial[GrdTrial.Rows - 1, 0] = DtAccCode.Rows[S]["AccCode"].ToString();
                                                    GrdTrial[GrdTrial.Rows - 1, 1] = DtAccCode.Rows[S]["AccName"].ToString();
                                                    GrdTrial[GrdTrial.Rows - 1, 4] = "Applicable";
                                                    GrdTrial.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GrdTrial.Rows - 1, 0, GrdTrial.Rows - 1, GrdTrial.Cols - 1, Color.White);
                                                }

                                            }
                                        }
                                    }
                                }
                            }
                            //GrdTrial.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, GrdTrial.Rows - 1, 0, GrdTrial.Rows - 1, GrdTrial.Cols - 1, Color.DarkBlue);
                        }
                    }
                    //GrdTrial.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, GrdTrial.Rows - 1, 0, GrdTrial.Rows - 1, GrdTrial.Cols - 1, Color.DarkBlue);
                }

            }

        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            SW.SWCntrlsClear(this);
            dt.Rows.Clear();
        }

        private void BtnPrint_Click(object sender, EventArgs e)
        {
            PrintDocument pd = GrdTrial.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            GrdTrial.PrintGrid("Subtotals",
                PrintGridFlags.ShowPreviewDialog |
                PrintGridFlags.ActualSize);
        }

        private void GrdTrial_Click(object sender, EventArgs e)
        {

        }

        private void dateTimePicker1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                {
                    TxtFrom.Text = Convert.ToDateTime(dateTimePicker1.Text).ToString("dd/MM/yyyy");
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

        private void dateTimePicker2_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                {
                    TxtTo.Text = Convert.ToDateTime(dateTimePicker2.Text).ToString("dd/MM/yyyy");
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

        private void dateTimePicker2_KeyPress(object sender, KeyPressEventArgs e)
        {

        }

        private void TxtFrom_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        SW.SWDate(keyascii, TxtFrom);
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
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTo_Leave(object sender, EventArgs e)
        {
            try
            {
                
                if (TxtFrom.Text != "")
                {
                    if (TxtFrom.Text.Length < 10)
                    {
                        SW.IsDate(TxtFrom.Text);
                        TxtFrom.Clear();
                        TxtFrom.Focus();
                    }
                    else
                    {
                        if (TxtTo.Text != "")
                        {
                            if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                            {
                                TxtFrom.Text = "";
                                TxtFrom.Focus();
                            }
                        }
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

        private void TxtTo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        SW.SWDate(keyascii, TxtTo);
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
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtlocationCode_Enter(object sender, EventArgs e)
        {
            label7.Visible = true;
        }

        private void TxtlocationCode_Leave(object sender, EventArgs e)
        {
            label7.Visible = false;
        }

        private void TxtlocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
               
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "LedgerMapping");
                    FrmV.ShowDialog(this);
               
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtlocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
               
                    if (e.KeyCode != Keys.Escape)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("Location");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "LedgerMapping");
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
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtlocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
               
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "LedgerMapping");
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

        private void TxtCostcenterName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {

                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        if (CmbCostCentercategory.Text != "")
                        {
                            Callsearch("CostCenter");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "LedgerMapping");
                            FrmV.ShowDialog(this);
                        }
                        else
                        {
                            MessageBox.Show("Please select the CostCenter Category", SW.strCompanyName);
                            return;
                        }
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
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCostcenterName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {

                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (CmbCostCentercategory.Text != "")
                    {
                        Callsearch("CostCenter");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "LedgerMapping");
                        FrmV.ShowDialog(this);
                        e.Handled = true;
                    }
                    else
                    {
                        MessageBox.Show("Please select the CostCenter Category", SW.strCompanyName);
                        return;
                    }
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

        private void TxtCostcenterName_DoubleClick(object sender, EventArgs e)
        {
            if (CmbCostCentercategory.Text != "")
            {
                Callsearch("CostCenter");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "LedgerMapping");
                FrmV.ShowDialog(this);
            }
            else
            {
                MessageBox.Show("Please select the CostCenter Category", SW.strCompanyName);
                return;
            }
        }

        private void TxtCostcenterName_Leave(object sender, EventArgs e)
        {
            lblHelp.Visible = true;
        }

        private void TxtCostcenterName_Enter(object sender, EventArgs e)
        {
            lblHelp.Visible = false;
        }

        private void CmbCostCentercategory_Enter(object sender, EventArgs e)
        {
            ComboFill();

        }

        private void GrdTrial_BeforeEdit(object sender, RowColEventArgs e)
        {
            if (e.Row > 0 && e.Col == 3)
            {
                int Currentrow = e.Row;
                ////for (int i = 0; i < GrdTrial.Rows; i++)
                ////{
                //if ((Convert.ToString(GrdTrial[Currentrow, 0]).ToString() == "INDIRECT EXPENSES") || (Convert.ToString(GrdTrial[Currentrow, 0]).ToString() == "DIRECT EXPENSES"))
                //{
                //    e.Cancel = false;
                //}
                //else
                //{
                //    e.Cancel = true;
                //}
                ////}
                if (clickableRows.Contains(Currentrow))
                {
                    e.Cancel = false;
                }
                else
                {
                    e.Cancel = true;
                }
            }

        }

        private void GrdTrial_CellChanged(object sender, RowColEventArgs e)
        {

        }

        private void FillGrid(string Type)
        {
            FlxGrdRoleMaster.Rows.Count = 1;
            DataTable dt = new DataTable();
            if (Type == "ShowAll")
            {
                dt = BL.SelectLedgerMapping("","","","FillGrid",MdlAuto.StrAccYear,"","","","","","");
            }
           
            else
            {
                dt = BL.SelectLedgerMapping(TxtsLocationCode.Text,TxtsMainCateCode.Text,TxtsCostcenteCode.Text,"Process",MdlAuto.StrAccYear, "","","","","","");
            }
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    FlxGrdRoleMaster.Rows.Add();

                    FlxGrdRoleMaster[i + 1, 1] = dt.Rows[i]["LegderType"].ToString();
                    FlxGrdRoleMaster[i + 1, 2] = dt.Rows[i]["LocationCode"].ToString();
                    FlxGrdRoleMaster[i + 1, 3] = dt.Rows[i]["CostCenterCode"].ToString();
                    FlxGrdRoleMaster[i + 1, 4] = dt.Rows[i]["LocationName"].ToString();
                    FlxGrdRoleMaster[i + 1, 5] = dt.Rows[i]["CostCenterName"].ToString();
                    FlxGrdRoleMaster[i + 1, 6] = dt.Rows[i]["CostCenterCategoryCode"].ToString();
                }
            }
            FlxGrdRoleMaster.ClearFilter(1);
            FlxGrdRoleMaster.ClearFilter(4);
            FlxGrdRoleMaster.ClearFilter(5);
            FlxGrdRoleMaster.ClearFilter(6);
                SW.SWRowHeaderNocomp(FlxGrdRoleMaster);
            
        }

        private void GrdTrial_Click_1(object sender, EventArgs e)
        {
            try
            {
                if (GrdTrial.Rows > 1)
                {
                    if (GrdTrial.GetCellStyle(GrdTrial.RowSel, GrdTrial.ColSel) != null)
                    {
                        if ((GrdTrial.ColSel == 2 || GrdTrial.ColSel == 3) && GrdTrial.GetCellStyle(GrdTrial.RowSel, GrdTrial.ColSel).BackColor == Color.LightCoral)
                        {
                            int currentRow = GrdTrial.RowSel;
                            int currentCol = GrdTrial.ColSel;
                            bool val = Convert.ToBoolean(GrdTrial[GrdTrial.RowSel, currentCol]);

                            try
                            {
                                for (int i = currentRow + 1; GrdTrial.GetCellStyle(i, currentCol).BackColor != Color.LightCoral && i < GrdTrial.Rows; i++)
                                {
                                    GrdTrial[i, currentCol] = val;
                                }
                            }
                            catch (Exception ex)
                            {
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
            }
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                StrAction = "Save";
            }
            else
            {
                StrAction = "Update";
            }
            if (SW.ValidateForm(this))
            {
                if (StrAction == "Save")
                {

                    if (CmbType.Text == "Location")
                    {

                        if (!SW.ChkRepeatData("Tbl_LedgerMappinghd", "LocationCode", TxtlocationCode.Text))
                        {
                            MessageBox.Show(TxtCostcenterName.Text + " already Exist", SW.strCompanyName);
                            return;
                        }
                    }
                    else if (CmbType.Text == "Cost Center")
                    {
                        if (!SW.ChkRepeatData("Tbl_LedgerMappinghd", "CostCenterCode", TxtCostcenterCode.Text))
                        {
                            MessageBox.Show(TxtCostcenterName.Text + " already Exist", SW.strCompanyName);
                            return;
                        }
                    }
                }
                if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    ChangeRecord(StrAction);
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
        private void InsertTable(string FlagType)
        {
            if (StrAction == "Save")
            {
                //if (!SW.ChkRepeatData("UserRoleMasterHd", "RoleName", TxtRoleName.Text) == true)
                //{
                //    return;
                //}

              //  CodeGen();
            }
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            string com = TxtCode.Text + "/" + TxtAccyear.Text;
            com = "";
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("LedgerMapCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("AccCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("AccName", typeof(string)));
            DtData.Columns.Add(new DataColumn("LocationAccess", typeof(Int16)));
            DtData.Columns.Add(new DataColumn("CostCenterAccess", typeof(string)));
            DtData.Columns.Add(new DataColumn("SlNo", typeof(Int16)));

            for (int i = 1; i < GrdTrial.Rows; i++)
            {
                if (Convert.ToString(GrdTrial[i, 0]) != "")
                {
                    if (Convert.ToString(GrdTrial[i, 4]) == "Applicable")
                    {
                        if ((Convert.ToBoolean(GrdTrial[i, 2]) == true))
                        {
                            DRow = DtData.NewRow();
                            DRow["LedgerMapCode"] = com;
                            DRow["AccCode"] = Convert.ToString(GrdTrial[i, 0]);
                            DRow["AccName"] = Convert.ToString(GrdTrial[i, 1]);
                            DRow["LocationAccess"] = Convert.ToInt16(GrdTrial[i, 2]);
                            DRow["CostCenterAccess"] = "";
                            DRow["SlNo"] = Convert.ToInt32(i);
                            DtData.Rows.Add(DRow);
                            DtAllocate = DtData;
                        }
                    }
                }
            }

            int ShowAll;
            if (ChkShowAll.Checked == true)
            {
                ShowAll = 1;
            }
            else
            {
                ShowAll = 0;
            }

            DtInsert = BL.LedgerMapping(com, TxtAccyear.Text, TxtlocationCode.Text, CmbCostCentercategory.Text, TxtCostcenterCode.Text, MdlAuto.StrUserName, TxtCode.Text, MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), DtAllocate, FlagType, ShowAll,CmbType.Text);
            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("Ledger Code" + " " + TxtCode.Text + " " + "" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                GrdTrial.Rows = 1;
                SW.SetFunctionalrights("Accounts", "Ledger Mapping");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                TxtPreparedByCode.Text = MdlAuto.StrUserName;
                TxtPreparedByName.Text = MdlAuto.StrUserName;
              //  CodeGen();
                CmbType.Text = "Location";
                Clear();
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }

        public void DisplayHeaderTable(DataTable DT)
        {
            if (DT.Rows.Count > 0)
            {
                TxtlocationCode.Text = DT.Rows[0]["LocationCode"].ToString();
                Txtlocationname.Text = SW.SWGet_Name("LocationName", "tbl_location", "Locationcode", TxtlocationCode.Text);
                CmbCostCentercategory.Text = DT.Rows[0]["CostCenterCategoryCode"].ToString();
                TxtCostcenterCode.Text = DT.Rows[0]["CostCenterCode"].ToString();
                TxtCostcenterName.Text = SW.SWGet_Name("CostCenterName", "Tbl_CostCenter", "CostCenterCode", TxtCostcenterCode.Text);
                TxtPreparedByName.Text = DT.Rows[0]["PreparedBy"].ToString();
                CmbType.Text = DT.Rows[0]["LegderType"].ToString();
                if (Convert.ToInt16(DT.Rows[0]["ShowAll"]) == 1)
                {
                    ChkShowAll.Checked = true;
                }
                else
                {
                    ChkShowAll.Checked = false;
                }
                CmbType.Enabled = false;
            }

        }
        private void FlxGrdRoleMaster_MouseClick(object sender, MouseEventArgs e)
        {

            int CurrentRow = FlxGrdRoleMaster.Row;
            int CurrentRow1 = FlxGrdRoleMaster.MouseRow;
            if (CurrentRow >= 1 && CurrentRow1 > 0)
            {
                if (Convert.ToString(FlxGrdRoleMaster[CurrentRow, 1]) != "")
                {
                    if (FlxGrdRoleMaster.ColSel == 7)
                    {
                        //SW.SetFunctionalrights("Admin", "Role Master");
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        SW.SetFunctionalrights("Accounts", "Ledger Mapping");
                        SW.SWFormButtonStatus(this, "Update");
                        if (Convert.ToString(FlxGrdRoleMaster[CurrentRow, 1]) == "Location")
                        {
                            DataTable DT = BL.SelectLedgerMapping("", "", "", "SelectHdLoc", "", "", "", Convert.ToString(FlxGrdRoleMaster[CurrentRow, 2]), "", "", "");
                           DisplayHeaderTable(DT);
                           Process("Location", Convert.ToString(FlxGrdRoleMaster[CurrentRow, 2]));
                        }
                        else if (Convert.ToString(FlxGrdRoleMaster[CurrentRow, 1]) == "Cost Center")
                        {
                            DataTable DT = BL.SelectLedgerMapping("", "", "", "SelectHdCos", "", "", "", Convert.ToString(FlxGrdRoleMaster[CurrentRow, 3]), "", "", "");
                            DisplayHeaderTable(DT);
                            Process("Cost Center", Convert.ToString(FlxGrdRoleMaster[CurrentRow, 3]));
                        } 

                        //string sp = (Convert.ToString(FlxGrdRoleMaster[CurrentRow, 1]));
                        //string[] sps;
                        //sps = sp.Split("/".ToCharArray());
                        //if (sps[0].Length == 3)
                        //{
                        //    TxtCode.Text = sps[0].ToString();
                        //}
                        //else
                        //{
                        //    TxtCode.Text = sps[0].ToString().Substring(Convert.ToUInt16(TxtlocationCode.Text.ToString().Length));
                        //}
                        //TxtAccyear.Text = sps[1];
                      
  

                        TpLedgerControl.SelectedTab = TpAdd;
                        //TxtRoleName.Enabled = false;
                        FlxGrdRoleMaster.Col = 1;
                        if (BtnSubmit.Text == "&Update")
                        {
                            Clear();

                        }

                    }
                    else if (FlxGrdRoleMaster.ColSel == 8)
                    {
                        SW.SetFunctionalrights("Accounts", "Ledger Mapping");
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }

                        string MainGroup=SW.SWGet_Name("CostCategoryCode","Tbl_CostCategory","CostCategoryName", Convert.ToString(FlxGrdRoleMaster[CurrentRow, 2]));

                        //if (SW.ChkReverseDataThree("This Code", "Tbl_BudgetProposalHd", "MainCategory", MainGroup, "CostCenterCode", Convert.ToString(FlxGrdRoleMaster[CurrentRow, 3]), "LocationCode", TxtlocationCode.Text, "Budget Proposal"))
                        //{
                          if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                String StrDeleteErrorResult;
                                DataTable DeleteDtData = new DataTable();
                                if (Convert.ToString(FlxGrdRoleMaster[CurrentRow, 1]) == "Location")
                                {
                                    DeleteDtData = BL.SelectLedgerMapping(Convert.ToString(FlxGrdRoleMaster[CurrentRow, 2]), "", "", "DeleteLoc", "", "", "", "", "", "", "");
                                }
                                else if (Convert.ToString(FlxGrdRoleMaster[CurrentRow, 1]) == "Cost Center")
                                {
                                    DeleteDtData = BL.SelectLedgerMapping(Convert.ToString(FlxGrdRoleMaster[CurrentRow, 3]), "", "", "DeleteCos", "", "", "", "", "", "", "");
                                }
                                StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                FlxGrdRoleMaster.Col = 1;
                                if (StrDeleteErrorResult == "547")
                                {
                                    MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                }
                                else if (StrDeleteErrorResult == "No Error")
                                {
                                    MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                   
                                    FillGrid("ShowAll");
                                  //  CodeGen();
                                    TxtSRoleCode.Focus();
                                }
                                else
                                {
                                    MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                                }
                            }
                            FlxGrdRoleMaster.Col = 1;
                        }
                    //}
                }
            }
        }

        private void Clear()
        {
            if (CmbType.Text == "Location")
            {
                CmbCostCentercategory.Enabled = false;
                TxtCostcenterName.Text = "";
                CmbCostCentercategory.SelectedIndex = -1;
                TxtCostcenterName.Enabled = false;
                TxtlocationCode.Enabled = true;
            }
            else if (CmbType.Text == "Cost Center")
            {
                TxtlocationCode.Enabled = false;
                TxtlocationCode.Text = "";
                Txtlocationname.Text = "";
                CmbCostCentercategory.Enabled = true;
                TxtCostcenterName.Enabled = true;
            }

            if (BtnSubmit.Text == "&Submit")
            {
                CmbType.Enabled = true;
            }
            else
            {
                CmbCostCentercategory.Enabled = false;
                Txtlocationname.Enabled = false;
                TxtlocationCode.Enabled = false;
                //TxtPreparedByName.Enabled = false;
                //TxtAccyear.Enabled = false;
                //TxtCode.Enabled = false;
                TxtCostcenterName.Enabled = false;
                CmbType.Enabled = false;
            }


        }

        private void BtnCan_Click(object sender, EventArgs e)
        {

            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {

                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    GrdTrial.Rows = 1;
                    SW.SWCntrlsClear(this);
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                   // CodeGen();
                    TxtPreparedByName.Text = MdlAuto.StrUserName;
                    CmbType.Text = "Location";
                    Clear();
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPreparedByCode_TextChanged(object sender, EventArgs e)
        {

        }

        private void TpLedgerControl_SelectedIndexChanged(object sender, EventArgs e)
        {

            if (TpLedgerControl.SelectedTab.Text == "Edit")
            {

              FillGrid("ShowAll");
            }
            else
            {

                //if (StrAction == "Cancel")
                //{
                //    StrAction = "Save";
                //    BtnSubmit.Text = "&Submit";
                //}

                   
            }
        }

        private void TxtSRoleCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                Callsearch("Code");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "LedgerMapping");
                FrmV.ShowDialog(this);

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSRoleCode_Enter(object sender, EventArgs e)
        {
            LblF11.Visible = true;
        }

        private void TxtSRoleCode_Leave(object sender, EventArgs e)
        {
            LblF11.Visible = false;
        }

        private void TxtSRoleCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {

                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Code");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "LedgerMapping");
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
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSRoleCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {

                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Code");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "LedgerMapping");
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

        private void button1_Click(object sender, EventArgs e)
        {
           
                FillGrid("Process");
            
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            TxtSRoleCode.Clear();
            TxtsMainCateCode.Clear();
            TxtsCostcenteCode.Clear();
            TxtSCostCenterName.Clear();
            TxtsLocationCode.Clear();
            TxtSLocationName.Clear();
            FillGrid("ShowAll");
        }

        private void TxtSCostCenterName_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                Callsearch("EditCostCenter");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "LedgerMapping");
                FrmV.ShowDialog(this);

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSCostCenterName_Enter(object sender, EventArgs e)
        {
            label17.Visible = true;
        }

        private void TxtSCostCenterName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {

                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("EditCostCenter");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "LedgerMapping");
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
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSCostCenterName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {

                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("EditCostCenter");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "LedgerMapping");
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

        private void TxtSCostCenterName_Leave(object sender, EventArgs e)
        {
            label17.Visible = false;
        }

        private void TxtSLocationName_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                Callsearch("SLocation");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "LedgerMapping");
                FrmV.ShowDialog(this);

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSLocationName_Enter(object sender, EventArgs e)
        {
            LblF11.Visible = true;
        }

        private void TxtSLocationName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {

                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("SLocation");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "LedgerMapping");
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
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSLocationName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {

                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("SLocation");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "LedgerMapping");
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

        private void TxtSLocationName_Leave(object sender, EventArgs e)
        {
            LblF11.Visible = false;
        }

        private void CmbType_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (CmbType.Text == "Location")
            {
                CmbCostCentercategory.Enabled = false;
                TxtCostcenterName.Text = "";
                CmbCostCentercategory.SelectedIndex = -1;
                TxtCostcenterName.Enabled = false;
                TxtlocationCode.Enabled = true;
            }
            else if (CmbType.Text == "Cost Center")
            {
                TxtlocationCode.Enabled = false;
                TxtlocationCode.Text = "";
                Txtlocationname.Text = "";
                CmbCostCentercategory.Enabled = true;
                TxtCostcenterName.Enabled = true;
            }
        }

        private void CmbType_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void CmbType_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void CmbCostCentercategory_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void CmbCostCentercategory_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void CmbCostCentercategory_SelectedIndexChanged(object sender, EventArgs e)
        {
            TxtCostcenterName.Clear();
        }

        private void GrdTrial_AfterSelChange(object sender, RangeEventArgs e)
        {
            //cRange = e.NewRange;
        }

        private void GrdTrial_BeforeMouseDown(object sender, BeforeMouseDownEventArgs e)
        {
            if (GrdTrial.HitTest().Type == HitTestTypeEnum.Checkbox)
            {
                if (cRange.r1 != cRange.r2)
                {
                    //Cancel the default mouse down action
                    e.Cancel = true;

                    for (int i = cRange.r1; i <= cRange.r2; i++)
                    {
                        if (Convert.ToInt16(GrdTrial[i, 2]) == 1)
                        {
                            GrdTrial[i, 2] = 0;
                        }
                        else
                        {
                            GrdTrial[i, 2] = 1;
                        }
                    }
                }
            }
        }

        

    }
}
