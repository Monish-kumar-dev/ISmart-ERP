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
using C1.Win.C1FlexGrid;

namespace SWOT_MFG
{
    public partial class FrmSubconOprMap : Form
    {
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

        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        DataTable dt = new DataTable();
        String StrAction, ErrorResult;
        private int CurrentPageIndex = 1;
        private int TotalPage = 0;

        public FrmSubconOprMap(string Vendor = "")
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
            SW.SWFormColor(this);
            SW.SWLabelColor(this);
            if (!String.IsNullOrEmpty(Vendor))
            {
                //  GrdSubconOpMap.Rows.Count = 2;
                SW.SWRowHeaderNocomp(GrdSSubMap);
                GrdSSubMap.Rows.Count = 1;
                string sp = (Convert.ToString(Vendor));
                TxtSubContCode.Text = Vendor;
                TxtSubContName.Text = SW.SWGet_Name("PartyName", "Tbl_VendorHd", "PartyCode", Vendor);
                GrdSubconOpMap.Columns[10].Visible = true;
                DisplayDtTable(Vendor, "SelectDt");
                BtnSubmit.Enabled = false;
                BtnSubmit.Text = "&Update";
                StrAction = "Update";
            }
        }

        public void call()
        {
            StrAction = "Update";
            BtnSubmit.Text = "&Update";
            BtnSubmit.Enabled = false;

        }

        private void FrmSubconOprMap_Load(object sender, EventArgs e)
        {
            //SW.SWRowHeaderNo(GrdSubconOpMap);
            //SW.SWRowHeaderNo(GrdDespatch);

            SW.SetFunctionalrights("Purchase", "Subcon Vs OperationMapping");
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");
            TxtSubContCode.Focus();
            //    GrdflxSubConMapp.Cols[5].Editor = this.textBox1 ;

            // FillGrid("Fill1");

            CmbPageSize.SelectedIndex = 0;
            this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
            Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
            FillGrid("Fill");
            TxtPageNo.Text = "1";

            SW.SWGridColor(GrdSubconOpMap);
            SW.SWRowHeaderNo(GrdSubconOpMap);
        }
        private void resource()
        {

            //this.LblSubconCode.Text = resxSet.GetString("SubContractorCode");

            //this.LblSSubcontractorCode.Text = resxSet.GetString("SubcontractoCode");


        }

        private void FillGrid(String Event)
        {
            SW.ApplicationLog("1/SubContractor Vs Operation Mapping/FillGrid/15");
            //GrdSSubMap.Rows.Count = 1;
            if (Event == "Fill")
            {

                dt = BL.SelectSubOpMap("Fill", "", "", TxtPageNo.Text, CmbPageSize.Text, 0);
            }
            else
            {
                dt = BL.SelectSubOpMap("Fill1", "", "", "", "", 0);
            }
            int row = dt.Rows.Count;
            if (row > 0)
            {
                //for (int i = 0; i < row; i++)
                //{
                    //GrdSSubMap.Rows.Add();
                    //if (Event == "Fill")
                    //{
                    //    GrdSSubMap[i + 1, 0] = dt.Rows[i]["RowNumber"].ToString();
                    //}
                    //GrdSSubMap[i + 1, 1] = dt.Rows[i]["SubContractCode"].ToString();
                    //GrdSSubMap[i + 1, 2] = SW.SWGet_Name("PartyName", "Tbl_VendorHd", "PartyCode", dt.Rows[i]["SubContractCode"].ToString());
                    //GrdSSubMap[i + 1, 3] = dt.Rows[i]["RevNo"].ToString();
               // }
                GrdSSubMap.DataSource = dt;
                SW.SWRowHeaderNocomp(GrdSSubMap);
            }
            if (row == 0)
            {
                GrdSSubMap.DataSource = dt;
                GrdSSubMap.Refresh();
            }
            SW.ApplicationLog("1/SubContractor Vs Operation Mapping/FillGrid/16");
        }

        private void FillData(DataTable dt)
        {
            SW.ApplicationLog("1/SubContractor Vs Operation Mapping/FillData/15");
            GrdSSubMap.Rows.Count = 1;
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdSSubMap.Rows.Add();
                    GrdSSubMap[i + 1, 1] = dt.Rows[i]["SubContractCode"].ToString();
                    GrdSSubMap[i + 1, 2] = SW.SWGet_Name("PartyName", "Tbl_VendorHd", "PartyCode", dt.Rows[i]["SubContractCode"].ToString());

                }
                SW.SWRowHeaderNocomp(GrdSSubMap);
            }
            SW.ApplicationLog("1/SubContractor Vs Operation Mapping/FillData/16");

        }

        public void DisplayDtTable(String SubContractCode, String Type)
        {
            SW.ApplicationLog("1/SubContractor Vs Operation Mapping/DisplayDtTable/15");
            //GrdflxSubConMapp.Rows.Count = 1;
            GrdSubconOpMap.Rows.Clear();
            DataTable DS = new DataTable();
            DataTable DS1 = new DataTable();
            DataTable DS2 = new DataTable();
            DS = BL.SelectSubOpMap("SelectDt", SubContractCode, "", "", "", 0);
            DS1 = BL.SelectSubOpMap("SelectDifference", SubContractCode, "", "", "", 0);
            DS2 = BL.SelectSubOpMap("SelectPreRev", SubContractCode, "", "", "", 0);
            // int row = DS.Rows.Count;
            if (DS.Rows.Count > 0)
            {
                GrdSubconOpMap.Rows.Clear();
                for (int i = 0; i < DS.Rows.Count; i++)
                {
                    GrdSubconOpMap.Rows.Add();
                    if (DS1.Rows.Count > 0)
                    {
                        for (int j = 0; j < DS1.Rows.Count; j++)
                        {
                            if (Convert.ToString(DS1.Rows[j]["ProductCode"]) == Convert.ToString(DS.Rows[i]["ProductCode"]))
                            {
                                //C1.Win.C1FlexGrid.CellStyle cs;
                                //cs = GrdflxSupEnq.Rows[i].StyleDisplay;
                                //cs.BackColor = Color.Green;
                                //GrdflxSupEnq.Rows[i].Style = cs;


                                //int idx = GrdSubconOpMap.Rows.Add("test");
                                //var row = GrdSubconOpMap.Rows[idx];
                                //DataGridViewCellStyle style = new DataGridViewCellStyle();
                                //style.BackColor = Color.Green; // the color change
                                //row.DefaultCellStyle = style;
                                int k = 0;
                                //GrdSubconOpMap.Rows[i].Cells[k].Style.BackColor = Color.Green;
                                GrdSubconOpMap.Rows[i].DefaultCellStyle.BackColor = Color.Green;
                             
                                ////DataGridViewCellStyle style = new DataGridViewCellStyle();
                                ////style.BackColor = Color.Red;
                                ////GrdSubconOpMap.Rows[i + 1] = style;
                            }

                        }

                    }
                    if (DS2.Rows.Count > 0)
                    {
                        for (int k = 0; k < DS2.Rows.Count; k++)
                        {
                            if (Convert.ToString(DS2.Rows[k]["ProductCode"]) == Convert.ToString(DS.Rows[i]["ProductCode"]))
                            {
                                GrdSubconOpMap.Rows[i].Cells[10].Value = DS2.Rows[k]["Rate"].ToString();
                            }
                        }
                    }
                    GrdSubconOpMap.Rows[i].Cells[0].Value = DS.Rows[i]["ProductCode"].ToString();
                    GrdSubconOpMap.Rows[i].Cells[1].Value = DS.Rows[i]["CustomerPartNo"].ToString();
                    GrdSubconOpMap.Rows[i].Cells[2].Value = DS.Rows[i]["ItemName"].ToString();
                    // GrdflxSubConMapp[i,2] = DS.Rows[i]["ProductName"].ToString();
                    GrdSubconOpMap.Rows[i].Cells[3].Value = DS.Rows[i]["OperationCode"].ToString();
                    GrdSubconOpMap.Rows[i].Cells[4].Value = DS.Rows[i]["OperationName"].ToString();
                    GrdSubconOpMap.Rows[i].Cells[5].Value = DS.Rows[i]["ColorCode"].ToString();
                    GrdSubconOpMap.Rows[i].Cells[6].Value = SW.SWGet_Name("ColorName", "Tbl_Color", "ColorCode", DS.Rows[i]["ColorCode"].ToString());
                    GrdSubconOpMap.Rows[i].Cells[7].Value = DS.Rows[i]["RateType"].ToString();
                    GrdSubconOpMap.Rows[i].Cells[8].Value = DS.Rows[i]["ConversionType"].ToString();
                    GrdSubconOpMap.Rows[i].Cells[9].Value = DS.Rows[i]["WeightSQM"].ToString();
                    //GrdflxSubConMapp[i,4] = DS.Rows[i]["OperationName"].ToString();
                   // 
                    GrdSubconOpMap.Rows[i].Cells[11].Value = DS.Rows[i]["Rate"].ToString();
                    if (Convert.ToString(DS.Rows[i]["ValidTill"]) == "" || Convert.ToString(DS.Rows[i]["ValidTill"]) == null)
                    {
                        GrdSubconOpMap.Rows[i].Cells[12].Value = null;
                    }
                    else
                    {
                        GrdSubconOpMap.Rows[i].Cells[12].Value = (Convert.ToDateTime(DS.Rows[i]["ValidTill"]).ToString("dd/MM/yyyy"));
                    }
                }
                SW.SWRowHeaderNo(GrdSubconOpMap);
            }
            SW.ApplicationLog("1/SubContractor Vs Operation Mapping/DisplayDtTable/16");


        }


        private void CalculateTotalPages(int PageSize)
        {
            dt = BL.SelectSubOpMap("Fill1", "", "", "", "", 0);
            int rowCount = dt.Rows.Count;
            this.TotalPage = rowCount / PageSize;
            if (rowCount % PageSize > 0) // if remainder is more than  zero 
            {
                this.TotalPage += 1;
            }
        }

        private void FrmSubconOprMap_KeyPress(object sender, KeyPressEventArgs e)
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
            SW.ApplicationLog("1/SubContractor Vs Operation Mapping/InsertTable/15");
            DataTable dt = new DataTable();
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();

            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("SubContractCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("SubContractName", typeof(String)));
            DtData.Columns.Add(new DataColumn("ProductCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("ProductName", typeof(String)));
            DtData.Columns.Add(new DataColumn("OperationCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("OperationName", typeof(String)));
            DtData.Columns.Add(new DataColumn("ColorCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("RateType", typeof(String)));
            DtData.Columns.Add(new DataColumn("ConversionType", typeof(String)));
            DtData.Columns.Add(new DataColumn("WeightSQM", typeof(String)));
            DtData.Columns.Add(new DataColumn("Rate", typeof(String)));
            DtData.Columns.Add(new DataColumn("UserId", typeof(String)));
            DtData.Columns.Add(new DataColumn("EntryDate", typeof(String)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));
            DtData.Columns.Add(new DataColumn("RevFlag", typeof(String)));
            DtData.Columns.Add(new DataColumn("RevNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("RevDate", typeof(String)));
            DtData.Columns.Add(new DataColumn("RevReason", typeof(String)));
            DtData.Columns.Add(new DataColumn("ValidTill", typeof(String)));

            String EntryDate = SW.SWDateNow().ToString();
            for (int i = 0; i < GrdSubconOpMap.RowCount - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["SubContractCode"] = TxtSubContCode.Text;
                DRow["SubContractName"] = TxtSubContName.Text;
                DRow["ProductCode"] = Convert.ToString(GrdSubconOpMap.Rows[i].Cells[0].Value);
                DRow["ProductName"] = Convert.ToString(GrdSubconOpMap.Rows[i].Cells[2].Value);
                DRow["OperationCode"] = Convert.ToString(GrdSubconOpMap.Rows[i].Cells[3].Value);
                DRow["OperationName"] = Convert.ToString(GrdSubconOpMap.Rows[i].Cells[4].Value);
                DRow["ColorCode"] = Convert.ToString(GrdSubconOpMap.Rows[i].Cells[5].Value);
                DRow["RateType"] = Convert.ToString(GrdSubconOpMap.Rows[i].Cells[7].Value);
                DRow["ConversionType"] = Convert.ToString(GrdSubconOpMap.Rows[i].Cells[8].Value);
                DRow["WeightSQM"] = Convert.ToString(GrdSubconOpMap.Rows[i].Cells[9].Value);
                DRow["Rate"] = Convert.ToString(GrdSubconOpMap.Rows[i].Cells[11].Value);
                DRow["UserId"] = SWOT_MFG.MdlAuto.StrUserName;
                DRow["EntryDate"] = EntryDate;
                DRow["SINO"] = Convert.ToInt32(i + 1);
                DRow["RevNo"] = txtCustRev.Text;
                DRow["RevDate"] = txtRevDt.Text;
                DRow["RevReason"] = TxtRevRec.Text;

                String date = Convert.ToString(Convert.ToString(GrdSubconOpMap.Rows[i].Cells[12].Value));
                if (date != "" && date != "01/01/0001 00:00:00")
                {
                    DRow["ValidTill"] = (Convert.ToDateTime(GrdSubconOpMap.Rows[i].Cells[12].Value).ToString("dd/MM/yyyy"));
                }
                else
                {
                    DRow["ValidTill"] = "";
                }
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

                DtInsert = BL.SubOpMap(TxtSubContCode.Text, Type, DtAllocate, MdlAuto.StrUserName, Srevflag, txtCustRev.Text, txtRevDt.Text, TxtRevRec.Text);

                ErrorResult = BL.checkErrorinDatatable(DtInsert);
                if (ErrorResult == "No Error" || ErrorResult == "No Records")
                {
                    MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    DtData.Rows.Clear();
                    FillGrid("Fill");
                    GrdSubconOpMap.Rows.Clear();
                    //GrdSubconOpMap.Rows.Add();
                    c1NumericEdit1.Value = 0.00;
                    SW.SWCntrlsClear(this);
                    SW.SetFunctionalrights("Purchase", "Subcon Vs OperationMapping");
                    StrAction = "Save";
                    SW.SWFormButtonStatus(this, "Save");
                    TxtSubContCode.Focus();
                    ChkRev.Visible = false;

                }
                else
                {
                    MessageBox.Show("Error Result :" + ErrorResult.ToString());
                }

            }
            SW.ApplicationLog("1/SubContractor Vs Operation Mapping/InsertTable/16");
        }

        public void Callsearch(String _strOpt)
        {
            SW.ApplicationLog("1/SubContractor Vs Operation Mapping/Callsearch/15");
            //  int CurRow = GrdSubconOpMap.
            switch (_strOpt)
            {

                case "Sub":
                    SW.SWComSearch("PurchaseCallSearch", "SUBCONOPERATIONMAPSUB", "Sub", "", "", "", "", "", "", "", "", "");
                    break;
                case "Part":
                    SW.SWComSearch("PurchaseCallSearch", "SUBCONOPERATIONMAPPART", "Part", "", "", "", "", "", "", "", "", "");
                    break;
                case "Operation":
                      String NPD = SW.SWGet_Name("NPD", "Tbl_ItemHd", "ItemCode", Convert.ToString(GrdSubconOpMap.CurrentRow.Cells[0].Value));
                      if (NPD == "0")
                      {
                          String Descriptive = SW.SWGet_Name("SalesType", "Tbl_ItemHd", "ItemCode", Convert.ToString(GrdSubconOpMap.CurrentRow.Cells[0].Value));
                          if (Descriptive == "Discrete")
                          {
                              SW.SWComSearch("PurchaseCallSearch", "SUBCONOPERATIONMAPDESC", "Operation", Convert.ToString(GrdSubconOpMap.CurrentRow.Cells[0].Value), "", "", "", "", "", "", "", "");
                          }
                          else
                          {
                              SqlConnection con;
                              con = SW.SwotConnection();
                              string sql = "select * from Tbl_FlowProcessDt a where a.ItemCode='" + Convert.ToString(GrdSubconOpMap.CurrentRow.Cells[0].Value) + "'";
                              DataSet DS = new DataSet();
                              SqlDataAdapter SDA = new SqlDataAdapter(sql, con);
                              SDA.Fill(DS, "Tbl_FlowProcessDt");
                              int row = DS.Tables[0].Rows.Count;
                              if (row != 0)
                              //if (row > 0)
                              {
                                  SW.SWComSearch("PurchaseCallSearch", "SUBCONOPERATIONMAPOPERATION", "Operation", Convert.ToString(GrdSubconOpMap.CurrentRow.Cells[0].Value), "", "", "", "", "", "", "", "");
                              }
                              else
                              {
                                  SW.SWComSearch("PurchaseCallSearch", "SUBCONOPERATIONMAPOPERATION", "Operation", Convert.ToString(GrdSubconOpMap.CurrentRow.Cells[0].Value), "", "", "", "", "", "", "", "");
                              }
                          }
                      }
                      else
                      {
                          SW.SWComSearch("PurchaseCallSearch", "SCOPERATION", "Operation", "", "", "", "", "", "", "", "", "");
                      }
                    break;
                case "SubOpe":
                    SW.SWComSearch("PurchaseCallSearch", "SUBCONOPERATIONMAPSUBOPE", "SubOpe", "", "", "", "", "", "", "", "", "");
                    break;
                case "Color":
                    SW.SWComSearch("PurchaseCallSearch", "SUBCONOPERATIONMAPCOLOR", "Color", "", "", "", "", "", "", "", "", "");
                    break;
            }
            SW.ApplicationLog("1/SubContractor Vs Operation Mapping/Callsearch/16");
        }

        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {
            SW.ApplicationLog("1/SubContractor Vs Operation Mapping/ShowRecords/15");
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "Sub":
                    TxtSSubcontractorCode.Text = FrmViewNew.listvar;
                    break;

                case "SubOpe":
                    TxtSubContCode.Text = FrmViewNew.listvar;
                    TxtSubContName.Text = FrmViewNew.ListSubVar;
                    GrdSubconOpMap.Focus();
                    break;

                case "Part":
                    //int RowCount = GrdSubconOpMap.RowCount;
                    //if ((GrdSubconOpMap.CurrentCell.RowIndex + 1) == RowCount)
                    //{
                    //    if (SW.ChkRecordsOne("Tbl_FlowProcessHd", "ItemCode", FrmViewNew.listvar)==1)
                    //    {
                    //        RowCount = GrdSubconOpMap.RowCount;
                    //        GrdSubconOpMap.Rows[RowCount - 1].Cells[0].Value = FrmViewNew.listvar;
                    //        GrdSubconOpMap.Rows[RowCount - 1].Cells[1].Value = FrmViewNew.ListSubVar1;
                    //        GrdSubconOpMap.Rows[RowCount - 1].Cells[2].Value = FrmViewNew.ListSubVar;
                    //    }

                    //    else
                    //    {
                    //        MessageBox.Show("FlowProcess does not exist", SW.strCompanyName);
                    //        return;
                    //    }
                    //}
                    //else
                    //{
                    //    if (SW.ChkRecordsOne("Tbl_FlowProcessHd", "ItemCode", FrmViewNew.listvar) == 1)
                    //    {
                    //        RowCount = GrdSubconOpMap.RowCount;
                    //        GrdSubconOpMap.Rows[RowCount - 1].Cells[0].Value = FrmViewNew.listvar;
                    //        GrdSubconOpMap.Rows[RowCount - 1].Cells[1].Value = FrmViewNew.ListSubVar1;
                    //        GrdSubconOpMap.Rows[RowCount - 1].Cells[2].Value = FrmViewNew.ListSubVar;
                    //    }

                    //    else
                    //    {
                    //        MessageBox.Show("FlowProcess does not exist", SW.strCompanyName);
                    //        return;
                    //    }
                    //}
                    int RowCount = GrdSubconOpMap.RowCount;
                    {
                        //String Part = Convert.ToString(GrdSubconOpMap.Rows[RowCount - 1].Cells[0].Value);
                        //SW.SWGridCheckReaptedRowTwo(GrdSubconOpMap,FrmViewNew.listvar,FrmView.ListSubVar,0,
                        //if (SW.SWGridCheckReapted(GrdSubconOpMap, FrmViewNew.listvar, 0))
                        //{

                            GrdSubconOpMap.Rows[RowCount - 1].Cells[0].Value = FrmViewNew.listvar;
                            GrdSubconOpMap.Rows[RowCount - 1].Cells[1].Value = FrmViewNew.ListSubVar1;
                            GrdSubconOpMap.Rows[RowCount - 1].Cells[2].Value = FrmViewNew.ListSubVar;
                        //}
                        //else
                        //{
                        //    MessageBox.Show("This Part  Already Exist", SW.strCompanyName);
                        //}

                        SW.SWRowHeaderNo(GrdSubconOpMap);
                    }
                 
                    break;
                case "Color":
                    RowCount = GrdSubconOpMap.RowCount;
                    if ((GrdSubconOpMap.CurrentCell.RowIndex + 1) == RowCount)
                    {
                        if (SW.ChkRecordsOne("Tbl_Color", "ColorCode", FrmViewNew.listvar) == 1)
                        {
                            RowCount = GrdSubconOpMap.RowCount;
                            GrdSubconOpMap.Rows[RowCount - 1].Cells[5].Value = FrmViewNew.listvar;
                            //GrdflxSubConMapp[CurRow1, 2] = FrmViewNew.ListSubVar1;
                            GrdSubconOpMap.Rows[RowCount - 1].Cells[6].Value = SW.SWGet_Name("ColorName", "Tbl_Color", "ColorCode", FrmViewNew.listvar);
                        }
                        else
                        {
                            MessageBox.Show("FlowProcess does not exist", SW.strCompanyName);
                            return;
                        }
                    }
                    else
                    {
                        if (SW.ChkRecordsOne("Tbl_Color", "ColorCode", FrmViewNew.listvar) == 1)
                        {
                            GrdSubconOpMap.CurrentRow.Cells[5].Value = FrmViewNew.listvar;
                            GrdSubconOpMap.CurrentRow.Cells[6].Value = SW.SWGet_Name("ColorName", "Tbl_Color", "ColorCode", FrmViewNew.listvar);

                        }
                        else
                        {
                            MessageBox.Show("FlowProcess does not exist", SW.strCompanyName);
                            return;
                        }
                        
                           
                           
                    }


                    break;

                case "Operation":
                    RowCount = GrdSubconOpMap.RowCount;
                    if ((GrdSubconOpMap.CurrentCell.RowIndex + 1) == RowCount)
                    {
                        String Part = Convert.ToString(GrdSubconOpMap.Rows[RowCount - 1].Cells[0].Value);
                        if (SW.SWGridCheckReaptedTwo(GrdSubconOpMap, Part, FrmViewNew.listvar, 0, 3))
                        {
                            RowCount = GrdSubconOpMap.RowCount;
                            GrdSubconOpMap.Rows[RowCount - 1].Cells[3].Value = FrmViewNew.listvar;
                            GrdSubconOpMap.Rows[RowCount - 1].Cells[4].Value = FrmViewNew.ListSubVar;
                        }
                        else
                        {
                            MessageBox.Show("This Operation Already Exist", SW.strCompanyName);
                        }
                    }
                    else
                    {
                        String Part = Convert.ToString(GrdSubconOpMap.Rows[RowCount - 1].Cells[0].Value);
                        if (SW.SWGridCheckReaptedTwo(GrdSubconOpMap, Part, FrmViewNew.listvar, 0, 3))
                        {
                            RowCount = GrdSubconOpMap.RowCount;
                             GrdSubconOpMap.CurrentRow.Cells[3].Value = FrmViewNew.listvar;
                             GrdSubconOpMap.CurrentRow.Cells[4].Value = FrmViewNew.ListSubVar;
                           
                        }
                        else
                        {
                            MessageBox.Show("This Operation Already Exist", SW.strCompanyName);
                        }
                    }
                    break;
            }
            SW.ApplicationLog("1/SubContractor Vs Operation Mapping/ShowRecords/16");
        }

        public void sDisplayDtTable(String SubContractCode, String Type)
        {
            SW.ApplicationLog("1/SubContractor Vs Operation Mapping/sDisplayDtTable/15");
            DataTable dt = new DataTable();
            dt = BL.SelectSubOpMap("SelectDt", SubContractCode, "", "", "", 0);
            int row = dt.Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GrdSubconOpMap.Rows.Add();
                    GrdSubconOpMap.Rows[i].Cells[0].Value = dt.Rows[i]["ProductCode"].ToString();
                    GrdSubconOpMap.Rows[i].Cells[1].Value = SW.SWGet_Name("CustomerPartNo", "ViwitemallDetails", "ItemCode", dt.Rows[i]["ProductCode"].ToString());
                    GrdSubconOpMap.Rows[i].Cells[2].Value = dt.Rows[i]["ProductName"].ToString();
                    GrdSubconOpMap.Rows[i].Cells[3].Value = dt.Rows[i]["OperationCode"].ToString();
                    GrdSubconOpMap.Rows[i].Cells[4].Value = dt.Rows[i]["OperationName"].ToString();
                    GrdSubconOpMap.Rows[i].Cells[5].Value = dt.Rows[i]["ColorCode"].ToString();
                    GrdSubconOpMap.Rows[i].Cells[6].Value = SW.SWGet_Name("ColoName", "Tbl_Color", "ColorCode", dt.Rows[i]["ColorCode"].ToString());
                    GrdSubconOpMap.Rows[i].Cells[10].Value = dt.Rows[i]["Rate"].ToString();
                }
                SW.SWRowHeaderNocomp(GrdSSubMap);
            }
            SW.ApplicationLog("1/SubContractor Vs Operation Mapping/sDisplayDtTable/16");
        }

        private void TxtSubContCode_DoubleClick(object sender, EventArgs e)
        {
            if (StrAction == "Save")
            {
                Callsearch("SubOpe");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SubOper");
                FrmV.ShowDialog(this);
            }
        }

        private void TxtSubContCode_Enter(object sender, EventArgs e)
        {
            if (StrAction == "Save")
            {
                LblHelp.Visible = true;
            }
        }

        private void TxtSubContCode_Leave(object sender, EventArgs e)
        {
            LblHelp.Visible = false;
        }

        private void TxtSubContCode_KeyDown(object sender, KeyEventArgs e)
        {
            if ((StrAction == "Save") && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("SubOpe");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SubOper");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            }
        }

        private void TxtSubContCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if ((StrAction == "Save") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("SubOpe");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SubOper");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

        private void FrmSubconOprMap_FormClosing(object sender, FormClosingEventArgs e)
        {
            e.Cancel = true;
            SW.SetFunctionalrights("Purchase", "Subcon Vs OperationMapping");
            SW.SWCallSave(this, "EXIT");
            SW.SWFormButtonStatus(this, "Exit");
        }
        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            int selectedRow = GrdSSubMap.Row;
            if (BtnSubmit.Text == "&Submit")
            {
                StrAction = "Save";
            }
            else
            {
                StrAction = "Update";
                if (ChkRev.Checked == false)
                {
                    if (check() == true)
                    {
                        MessageBox.Show("Please click the Revision", SW.strCompanyName);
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

            if (TxtSubContCode.Text == "")
            {
                MessageBox.Show("Subcontractor Code should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                TxtSubContCode.Focus();
            }
            // int i = GrdflxSubConMapp.Rows.Count;


            else
            {

                if (SW.ValidateForm(this))
                {
                    if (SW.SWGridValidate(GrdSubconOpMap))
                    {
                       // //int i = GrdSubconOpMap.RowCount - 1;
                       // if ((String)GrdSubconOpMap.CurrentRow.Cells[7].Value == "Direct")
                       // //if (GrdSubconOpMap.Rows[i].Cells[7].Value.ToString() == "Direct")
                       // {
                       //     GrdSubconOpMap.Tag = "SOSSSOOSOOND";
                       // }
                       // else
                       //{
                       //     GrdSubconOpMap.Tag = "SOSSSOOSSNND";
                       // }

                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            ChangeRecord(StrAction);
                        }
                    }
                }
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            StrAction = "Cancel";
            if (SW.SWCallSave(this, StrAction))
            {
                SW.SetFunctionalrights("Purchase", "Subcon Vs OperationMapping");
                StrAction = "Cancel";
                SW.SWFormButtonStatus(this, StrAction);
                GrdSubconOpMap.Rows.Clear();
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                TxtSubContCode.Focus();
                // GrdSubconOpMap.Rows.Add();
                c1NumericEdit1.Value = 0.00;
                ChkRev.Visible = false;
            }
        }

        private void FrmSubconOprMap_Activated(object sender, EventArgs e)
        {
            String Temp = "";
            //Temp = SW.SWGetTblFldExa("Parent", "UserMenuDetailsAdmin", "Parent", "Subcontractor Vs Operation Mapping", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
            if (Temp == "")
            {
                MdlAuto.StrUpate = "1";
            }
            else
            {
                MdlAuto.StrUpate = "1";
            }
            String Temp1 = "";
            //Temp1 = SW.SWGetTblFldExa("Parent", "UserMenuDetailsAdmin", "Parent", "Subcontractor Vs Operation Mapping", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
            if (Temp1 == "")
            {
                MdlAuto.StrDelete = "1";
            }
            else
            {
                MdlAuto.StrDelete = "1";
            }
        }

        private void TxtSSubcontractorCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Sub");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SubOper");
            FrmV.ShowDialog(this);
        }

        private void TxtSSubcontractorCode_Enter(object sender, EventArgs e)
        {
            label8.Visible = true;
        }

        private void TxtSSubcontractorCode_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Sub");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SubOper");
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

        private void TxtSSubcontractorCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Sub");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SubOper");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
            e.Handled = true;
        }

        private void TxtSSubcontractorCode_Leave(object sender, EventArgs e)
        {
            label8.Visible = false;
        }

        private void TxtSSubcontractorCode_TextChanged(object sender, EventArgs e)
        {

        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            TxtSSubcontractorCode.Clear();
            FillGrid("Fill1");
            TxtSSubcontractorCode.Focus();
        }

        private void TbCtrlSubconOprMap_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (TbCtrlSubconOprMap.SelectedTab.Text == "Edit")
            {
                CmbPageSize.SelectedIndex = 0;
                this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                TxtPageNo.Text = "1";
                FillGrid("Fill");
                if (Convert.ToDouble(GrdSSubMap.Rows.Count) > 1)
                {
                    CmbPageSize.SelectedIndex = 0;
                    this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                    Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                    TxtPageNo.Text = "1";
                    FillGrid("Fill");

                }
                if (GrdSSubMap.Rows.Count > 1)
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
                if (StrAction == "Cancel")
                {
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                }
            }
        }

        private void GrdflxSubConMapp_DoubleClick(object sender, EventArgs e)
        {
            //if (GrdflxSubConMapp.ColSel == 1)
            //{
            //    Callsearch("Part");
            //    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SubOper");
            //    FrmV.ShowDialog(this);
            //    GrdflxSubConMapp.Col = 2;
            //}
            //else if (GrdflxSubConMapp.ColSel == 3)
            //{
            //    Callsearch("Operation");
            //    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SubOper");
            //    FrmV.ShowDialog(this);
            //    GrdflxSubConMapp.Col = 4;
            //}
        }

        private void GrdflxSubConMapp_Enter(object sender, EventArgs e)
        {
            //if (GrdSubconOpMap.CurrentRow == 1)
            //{
            //    LblHelp1.Visible = true;
            //}
            //else
            //{
            //    LblHelp1.Visible = true;
            //}
            //if (GrdSubconOpMap.ColSel == 4)
            //{
            //    LblHelp1.Visible = true;
            //}
            //else
            //{
            //    LblHelp1.Visible = true;
            //}
            //if (GrdflxSubConMapp.Rows.Count > 1)
            //{
            //    LblRowDlt.Visible = true;
            //}
            //else
            //{
            //    LblRowDlt.Visible = false;
            //}
            //LblInsert.Visible = true;

        }

        private void GrdflxSubConMapp_Leave(object sender, EventArgs e)
        {
            //LblHelp1.Visible = false;

            //if (GrdflxSubConMapp.Rows.Count > 1)
            //{
            //    LblRowDlt.Visible = true;
            //}
            //else
            //{
            //    LblRowDlt.Visible = false;
            //}
            //LblInsert.Visible = false; 
        }

        private void GrdflxSubConMapp_KeyDown(object sender, KeyEventArgs e)
        {
            //int keyCode = (int)Keys.F1;
            //if (e.KeyCode == Keys.Enter)
            //{
            //    e.SuppressKeyPress = true;

            //}
            //else if ((int)e.KeyCode == keyCode)
            //{
            //    if (GrdflxSubConMapp.ColSel == 1)
            //    {
            //        Callsearch("Part");
            //        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SubOper");
            //        FrmV.ShowDialog(this);
            //    }
            //    else if (GrdflxSubConMapp.ColSel == 4)
            //    {
            //        Callsearch("Operation");
            //        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SubOper");
            //        FrmV.ShowDialog(this);
            //    }
            //    else if (GrdflxSubConMapp.ColSel == 7)
            //    {
            //        Callsearch("Color");
            //        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SubOper");
            //        FrmV.ShowDialog(this);
            //        //GrdflxSubConMapp.Col = 5;
            //    }
            //}
            //else
            //{
            //    e.SuppressKeyPress = false;
            //}
            //if (e.KeyCode == Keys.F2)
            //{
            //    SW.C1RowDelete(GrdflxSubConMapp);
            //    SW.SWRowHeaderNocomp(GrdflxSubConMapp);
            //}
            //else if (e.KeyCode == Keys.F3)
            //{
            //    SW.C1RowInsert(GrdflxSubConMapp);
            //    SW.SWRowHeaderNocomp(GrdflxSubConMapp);
            //}
            //if (e.KeyCode == Keys.Enter)
            //{
            //    e.SuppressKeyPress = true;
            //    SW.SWFlexLastColRowGen(GrdflxSubConMapp, GrdflxSubConMapp.Cols.Count, 13);
            //}
            //if (GrdflxSubConMapp.ColSel == 7)
            //{
            //    if (e.KeyCode == Keys.Delete)
            //    {
            //        int Row = GrdflxSubConMapp.RowSel;
            //        int Col = GrdflxSubConMapp.ColSel;

            //        GrdflxSubConMapp.Clear(ClearFlags.Content, Row, Col);

            //    }
            //}

        }

        private void GrdflxSubConMapp_KeyPress(object sender, KeyPressEventArgs e)
        {
            //if (GrdflxSubConMapp.ColSel == 1)
            //{
            //    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
            //    {
            //        Callsearch("Part");
            //        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SubOper");
            //        FrmV.ShowDialog(this);
            //    }
            //}
            //if (GrdflxSubConMapp.ColSel == 4)
            //{
            //    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
            //    {
            //        Callsearch("Operation");
            //        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SubOper");
            //        FrmV.ShowDialog(this);
            //    }
            //}
            // if (GrdflxSubConMapp.ColSel == 7)
            //{
            //    Callsearch("Color");
            //    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SubOper");
            //    FrmV.ShowDialog(this);
            //    //GrdflxSubConMapp.Col = 5;
            //}


        }

        private void GrdSSubMap_Click(object sender, EventArgs e)
        {
            //if (GrdSSubMap.MouseRow > 0)
            //{
            int selectedRow = GrdSSubMap.Row;
            if (selectedRow >= 1)
            {
                if (Convert.ToString(GrdSSubMap[selectedRow, 1]) != "")
                {
                    FrmSubconOprMap_Activated("", e);
                    if (GrdSSubMap.ColSel == 4)
                    {
                        SW.ApplicationLog("1/SubContractor Vs Operation Mapping/GrdSSubMap_Click/Update/15");
                        SW.SetFunctionalrights("Purchase", "Subcon Vs OperationMapping");
                        StrAction = "Update";
                        TxtSubContCode.Text = Convert.ToString(GrdSSubMap[selectedRow, 1]);
                        TxtSubContName.Text = Convert.ToString(GrdSSubMap[selectedRow, 2]);
                        DisplayDtTable(Convert.ToString(GrdSSubMap[selectedRow, 1]), "Select");
                        if (TxtSubContCode.Text != "")
                        {
                            ChkRev.Visible = true;
                        }
                        SW.SWFormButtonStatus(this, "Update");
                        TxtSubContCode.Focus();
                        TbCtrlSubconOprMap.SelectedTab = Add;
                        GrdSSubMap.Col = 1;
                        SW.ApplicationLog("1/SubContractor Vs Operation Mapping/GrdSSubMap_Click/Update/16");
                    }
                    else if (GrdSSubMap.ColSel == 5)
                    {
                        SW.ApplicationLog("1/SubContractor Vs Operation Mapping/GrdSSubMap_Click/Delete/15");
                        SW.SetFunctionalrights("Purchase", "Subcon Vs OperationMapping");
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }
                        if (SW.ChkReverseData("This Subcontractor Code ", "Tbl_PricePanelApproval", "VendorCode", Convert.ToString(GrdSSubMap[selectedRow, 1]), "RevNo", Convert.ToString(GrdSSubMap[selectedRow, 3]), "Price Panel Approval"))
                        {
                            GrdSSubMap.Col = 1;
                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                String StrDeleteErrorResult;
                                DataTable DeleteDtData = new DataTable();
                                DeleteDtData = BL.SelectSubOpMap("Delete", Convert.ToString(GrdSSubMap[selectedRow, 1]), MdlAuto.StrUserName, "", "", 0);
                                StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                if (StrDeleteErrorResult == "547")
                                {
                                    MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                }
                                else if (StrDeleteErrorResult == "No Error")
                                {
                                    MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                    TxtSSubcontractorCode.Clear();
                                    FillGrid("Fill");
                                    SW.SWCntrlsClear(this);
                                    StrAction = "Save";
                                    SW.SWFormButtonStatus(this, "Save");
                                    TxtSubContCode.Focus();
                                    CmbPageSize.SelectedIndex = 0;
                                    this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                                    TxtPageNo.Text = "1";
                                    Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                                    GrdSubconOpMap.Rows.Clear();
                                    SW.SWCntrlsClear(this);
                                    StrAction = "Save";
                                    SW.SWFormButtonStatus(this, "Save");

                                }
                                else
                                {
                                    MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                                }
                            }
                        }
                        SW.ApplicationLog("1/SubContractor Vs Operation Mapping/GrdSSubMap_Click/Delete/16");
                    }
                }
                //}
            }
        }
        private void BtnPrevious_Click(object sender, EventArgs e)
        {
            this.CurrentPageIndex = 1;
            TxtPageNo.Text = CurrentPageIndex.ToString();
            FillGrid("Fill");
        }

        private void BtnFirst_Click(object sender, EventArgs e)
        {
            if (this.CurrentPageIndex > 1)
            {
                this.CurrentPageIndex--;
                TxtPageNo.Text = CurrentPageIndex.ToString();
                FillGrid("Fill");
            }
        }

        private void BtnNext_Click(object sender, EventArgs e)
        {
            if (this.CurrentPageIndex < this.TotalPage)
            {
                this.CurrentPageIndex++;
                TxtPageNo.Text = CurrentPageIndex.ToString();
                FillGrid("Fill");

            }
        }

        private void BtnLast_Click(object sender, EventArgs e)
        {
            this.CurrentPageIndex = TotalPage;
            TxtPageNo.Text = CurrentPageIndex.ToString();
            FillGrid("Fill");
        }

        private void TxtPageNo_Validated(object sender, EventArgs e)
        {
            if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
            {
                SW.PageNovalidate(TxtPageNo, TotalPage, BtnPrevious, BtnFirst, BtnNext, BtnLast);
            }
        }

        private void TxtPageNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.PageNoNumeric(TxtPageNo, e);
        }

        private void TxtPageNo_TextChanged(object sender, EventArgs e)
        {
            if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
            {
                SW.PageNovalidate(TxtPageNo, TotalPage, BtnPrevious, BtnFirst, BtnNext, BtnLast);

                if (Convert.ToInt32(TxtPageNo.Text) > TotalPage && TotalPage > 0)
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

        private void BtnGo_Click(object sender, EventArgs e)
        {
            if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
            {
                if (Convert.ToInt32(TxtPageNo.Text) - 1 < this.TotalPage)
                {
                    CurrentPageIndex = Convert.ToInt32(TxtPageNo.Text);
                    FillGrid("Fill");
                }
            }
            else
            {
                MessageBox.Show("Page Number Should Not be Empty");
                TxtPageNo.Text = "1";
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
            FillGrid("Fill");
            TxtPageNo_Validated("", e);
            TxtSSubcontractorCode.Clear();
            TxtSSubcontractorCode.Focus();
        }

        private void TxtSubContCode_TextChanged(object sender, EventArgs e)
        {

        }

        private void GrdflxSubConMapp_Click(object sender, EventArgs e)
        {

        }

        private void GrdflxSubConMapp_Validated(object sender, EventArgs e)
        {


        }

        private void GrdflxSubConMapp_MouseDoubleClick(object sender, MouseEventArgs e)
        {
            //if (GrdflxSubConMapp.MouseRow != 0 && GrdflxSubConMapp.MouseCol != 0)
            // {
            //     if (TxtSubContCode.Text != "")
            //     {
            //         if (GrdflxSubConMapp.ColSel == 1)
            //         {
            //             Callsearch("Part");
            //             SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SubOper");
            //             FrmV.ShowDialog(this);
            //             GrdflxSubConMapp.Col = 2;
            //         }
            //         else if (GrdflxSubConMapp.ColSel == 4)
            //         {
            //             Callsearch("Operation");
            //             SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SubOper");
            //             FrmV.ShowDialog(this);
            //             GrdflxSubConMapp.Col = 5;
            //         }
            //         else if (GrdflxSubConMapp.ColSel == 7)
            //         {
            //             Callsearch("Color");
            //             SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SubOper");
            //             FrmV.ShowDialog(this);
            //             //GrdflxSubConMapp.Col = 5;
            //         }
            //     }
            // }
        }

        private void Add_Click(object sender, EventArgs e)
        {

        }

        private void ChkRev_CheckedChanged(object sender, EventArgs e)
        {
            DataSet dtH = new DataSet();
            dtH = BL.SelectSubOpMapDS("ApprovalPending", TxtSubContCode.Text, "", "", "", 0);

            if (dtH.Tables[0].Rows.Count > 0 && ChkRev.Checked == true)
            {

                if (Convert.ToString(dtH.Tables[0].Rows[0]["VendorCode"]) == "1")
                {
                    MessageBox.Show("This Item Approval Pending", SW.strCompanyName);
                    ChkRev.Checked = false;
                    return;
                }
            }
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
                SqlCommand cmd = new SqlCommand("Select Max(RevNo) as 'RevNo' From Tbl_PricePanelApproval Where VendorCode='" + TxtSubContCode.Text + "'", con);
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
        }

        private void GrdflxSubConMapp_SetupEditor(object sender, C1.Win.C1FlexGrid.RowColEventArgs e)
        {

            //GrdflxSubConMapp.Cols[7].Editor = this.CmbRateType;
            //GrdflxSubConMapp.Cols[8].Editor = this.CmbConvType;
        }

        private void textBox1_KeyPress(object sender, KeyPressEventArgs e)
        {

            SW.FlexAllowNumeric(textBox1, e);
        }

        private void textBox1_Validated(object sender, EventArgs e)
        {
            SW.NumberFormat(textBox1);
        }

        private void button1_Click(object sender, EventArgs e)
        {
            if (TxtSSubcontractorCode.Text != "")
            {
                SW.ApplicationLog("1/SubContractor Vs Operation Mapping/TxtSSubcontractorCode_TextChanged/15");
               // GrdSSubMap.Rows.Count = 1;

                dt = BL.SelectSubOpMap("Select", TxtSSubcontractorCode.Text, "", "", "", 0);
                int row = dt.Rows.Count;
                if (row > 0)
                {
                    //for (int i = 0; i < row; i++)
                    //{
                    //    GrdSSubMap.Rows.Add();
                    //    GrdSSubMap[i + 1, 1] = dt.Rows[i]["SubContractCode"].ToString();
                    //    GrdSSubMap[i + 1, 2] = dt.Rows[i]["SubContractName"].ToString();
                    //    GrdSSubMap[i + 1, 3] = dt.Rows[i]["RevNo"].ToString();
                    //}
                    GrdSSubMap.DataSource = dt;
                    SW.SWRowHeaderNocomp(GrdSSubMap);
                }
                SW.ApplicationLog("1/SubContractor Vs Operation Mapping/TxtSSubcontractorCode_TextChanged/16");
            }

        }

        private void Stringcheck()
        {
            //for (int i = 0; i < GrdSubconOpMap.Rows.Count - 1; i++)
            //{
            //    if (Convert.ToString(GrdSubconOpMap[i + 1, 5]) == "")
            //    {
            //        Convert.ToString(GrdSubconOpMap[i + 1, 5]) = "0.00";
            //    }


            //}
        }

        private void GrdflxSubConMapp_AfterEdit(object sender, C1.Win.C1FlexGrid.RowColEventArgs e)
        {
            //Stringcheck();

            //////for (int i = 0; i < GrdflxSubConMapp.Rows.Count - 1; i++)
            //////{

            //int i = GrdflxSubConMapp.Rows.Count;
            //for (i = 1; i < GrdflxSubConMapp.Rows.Count; i++)
            //{

            //    if (GrdflxSubConMapp[i,8].ToString() == "Direct")
            //    {

            //        GrdflxSubConMapp.Cols[9].AllowEditing = false;
            //        GrdflxSubConMapp.Cols[9].StyleNew.BackColor = Color.LightGray;
            //        GrdflxSubConMapp.Cols[10].AllowEditing = false;
            //        GrdflxSubConMapp.Cols[10].StyleNew.BackColor = Color.LightGray;

            //    }
            //    else if (GrdflxSubConMapp[i, 8].ToString() == "Conversion")
            //    {
            //        GrdflxSubConMapp.Cols[9].AllowEditing = true;
            //        GrdflxSubConMapp.Cols[9].StyleNew.BackColor = Color.White;
            //        GrdflxSubConMapp.Cols[10].AllowEditing = true;
            //        GrdflxSubConMapp.Cols[10].StyleNew.BackColor = Color.White;

            //    }
            //}


            //if (e.Col == 6)
            //{
            /*  if(GrdflxSubConMapp.Rows.Count<1)
              {
                  int i = GrdflxSubConMapp.Row;
                  //for (i = 0; i < GrdflxSubConMapp.Rows.Count; i++)
                  //{
                  this.GrdflxSubConMapp.AllowEditing = false;
                  this.GrdflxSubConMapp.AfterRowColChange += (s1, e1) =>
                  {
                      var flex = s1 as C1.Win.C1FlexGrid.C1FlexGrid;
                      if (e1.NewRange.IsSingleCell)
                      {
                          if (GrdflxSubConMapp[e.Row, e.Col].ToString() == "Conversion")
                          {
                              if (e1.NewRange.r1 == i && e1.NewRange.c1 == 8)
                                  flex.AllowEditing = true;
                              else
                                  flex.AllowEditing = true;
                          }
                          else
                          {
                              if (e1.NewRange.r1 == i && e1.NewRange.c1 == 8)
                                  flex.AllowEditing = false;
                              else
                                  flex.AllowEditing = true;
                          }
                      }
                  };
              }
              //}

               if (e.Col == 8)
               {

                   if (GrdflxSubConMapp[e.Row, e.Col].ToString() == "KGS")
                   {
                       int curr = GrdflxSubConMapp.Row;
                       String aa = SW.SWGet_Name("Weights", "Tbl_BOMHd", "PartCode", Convert.ToString(GrdflxSubConMapp[curr, 1]));
                       GrdflxSubConMapp[curr, 10] = aa.ToString();

                   }
                   else if (GrdflxSubConMapp[e.Row, e.Col].ToString() == "SQM")
                   {
                   
                       int curr = GrdflxSubConMapp.Row;
                       String aa = SW.SWGet_Name("SquareMetre", "Tbl_ItemHd", "ItemCode", Convert.ToString(GrdflxSubConMapp[curr, 1]));
                       GrdflxSubConMapp[curr, 10] = aa.ToString();
                   }
               }*/

        }

        private bool check()
        {

            bool Chk = false;
            DataTable CheckDtData = new DataTable();
            if (ChkReverseData("This SubcontractorCode ", "Tbl_PricePanelApproval", "VendorCode", TxtSubContCode.Text, "", "", "Subcontractor Price Panel Approval") == false)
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

        private void GrdflxSubConMapp_ComboDropDown(object sender, RowColEventArgs e)
        {
            //if (GrdflxSubConMapp.Cols[6].ComboList == "Direct")           
            //{
            //    // GrdflxSubConMapp.Cols[7].Visible = false;
            //    GrdflxSubConMapp.Cols[7].AllowEditing = false;
            //    GrdflxSubConMapp.Cols[8].AllowEditing = false;

            //}
        }

        private void CmbType_SelectedIndexChanged(object sender, EventArgs e)
        {

        }

        private void CmbRateType_SelectedIndexChanged(object sender, EventArgs e)
        {
            //if (CmbRateType.Text == "Direct")
            //{
            //    CmbConvType.Enabled = false;
            //    CmbConvType.Text = "";
            //}
            //else
            //{
            //    CmbConvType.Enabled = true;
            //    CmbConvType.Text = "KGS";
            //}
            //if (CmbRateType.Text == "Direct")
            //{
            //    for (int i = 0; i < GrdflxSubConMapp.Rows.Count - 1; i++)
            //    {

            //        CmbConvType.Enabled = false;
            //        CmbConvType.Text = "";
            //    }

            //    //CmbConvType.Enabled = false;
            //}
            //else
            //{
            //    for (int i = 0; i < GrdflxSubConMapp.Rows.Count - 1; i++)
            //    {
            //        CmbConvType.Enabled = true;
            //        CmbConvType.Text = "KGS";
            //    }

            //    //ChkSchedule.Checked = false;
            //}
        }

        private void CmbConvType_SelectedIndexChanged(object sender, EventArgs e)
        {
            //if (CmbRateType.Text == "Direct")
            //{
            //    CmbConvType.Enabled = false;
            //    CmbConvType.Text = "";
            //}
            //else
            //{
            //    CmbConvType.Enabled = true;
            //}
            //if (CmbRateType.Text == "Direct")
            //{
            //    for (int i = 0; i < GrdflxSubConMapp.Rows.Count - 1; i++)
            //    {
            //        CmbConvType.Enabled = false;
            //        CmbConvType.Text = "";
            //    }

            //    //CmbConvType.Enabled = false;
            //}
            //else
            //{
            //    for (int i = 0; i < GrdflxSubConMapp.Rows.Count - 1; i++)
            //    {
            //        CmbConvType.Enabled = true;
            //        CmbConvType.Text = "KGS";
            //    }

            //    //ChkSchedule.Checked = false;
            //}

        }

        private void GrdflxSubConMapp_RowValidated(object sender, RowColEventArgs e)
        {


        }

        private void GrdflxSubConMapp_CellChecked(object sender, RowColEventArgs e)
        {

        }

        private void GrdflxSubConMapp_ValidateEdit(object sender, ValidateEditEventArgs e)
        {
            //if (e.Row == 0 && e.Col == 6)
            //{
            //    //Get value from combobox:
            //    String somevalue = "";
            //    object comboVal = ((ComboBox)this.GrdflxSubConMapp.Editor).SelectedItem;
            //    if (comboVal == somevalue)
            //    {
            //        //Apply new values to different cells in current row:

            //        this.GrdflxSubConMapp[e.Row, 7] = "value for col 7";
            //        this.GrdflxSubConMapp[e.Row, 8] = "value for col 8";
            //    }
            //}

        }

        private void GrdflxSubConMapp_LeaveCell(object sender, EventArgs e)
        {
            //int i = GrdflxSubConMapp.Rows.Count;
            //for (i = 1; i < GrdflxSubConMapp.Rows.Count; i++)
            //{

            //    if (GrdflxSubConMapp.Cols[8].ToString() == "Direct")
            //    {

            //        GrdflxSubConMapp.Cols[9].AllowEditing = false;
            //        GrdflxSubConMapp.Cols[9].StyleNew.BackColor = Color.LightGray;
            //        GrdflxSubConMapp.Cols[10].AllowEditing = false;
            //        GrdflxSubConMapp.Cols[10].StyleNew.BackColor = Color.LightGray;

            //    }
            //    else if (GrdflxSubConMapp.Cols[8].ToString() == "Conversion")
            //    {
            //        GrdflxSubConMapp.Cols[9].AllowEditing = true;
            //        GrdflxSubConMapp.Cols[9].StyleNew.BackColor = Color.White;
            //        GrdflxSubConMapp.Cols[10].AllowEditing = true;
            //        GrdflxSubConMapp.Cols[10].StyleNew.BackColor = Color.White;

            //    }
            //}


        }

        private void GrdflxSubConMapp_MouseLeaveCell(object sender, RowColEventArgs e)
        {
            //int selectedrow = GrdflxSubConMapp.RowSel;
            //String txt = Convert.ToString(GrdflxSubConMapp.GetData(selectedrow, 8));
            //if (txt == "Direct")
            //{
            //    CellRange rng1 = GrdflxSubConMapp.GetCellRange(selectedrow, 9);
            //    GrdflxSubConMapp.Clear(ClearFlags.Content, rng1);
            //    CellRange rng2 = GrdflxSubConMapp.GetCellRange(selectedrow, 10);
            //    GrdflxSubConMapp.Clear(ClearFlags.Content, rng2);
            //}
        }

        private void GrdflxSubConMapp_KeyDownEdit(object sender, KeyEditEventArgs e)
        {
            //int selectedrow = GrdflxSubConMapp.RowSel;
            //String txt = Convert.ToString(GrdflxSubConMapp.GetData(selectedrow, 8));
            //if (txt == "Direct")
            //{
            //    CellRange rng1 = GrdflxSubConMapp.GetCellRange(selectedrow, 9);
            //    GrdflxSubConMapp.Clear(ClearFlags.Content, rng1);
            //    CellRange rng2 = GrdflxSubConMapp.GetCellRange(selectedrow, 10);
            //    GrdflxSubConMapp.Clear(ClearFlags.Content, rng2);
            //}

        }

        private void dataGridView1_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

        }

        private void GrdSubconOpMap_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (TxtSubContCode.Text != "")
                {
                    if (GrdSubconOpMap.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("Part");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SubOper");
                        FrmV.ShowDialog(this);
                    }
                    else if (GrdSubconOpMap.CurrentCell.ColumnIndex == 3)
                    {
                        Callsearch("Operation");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SubOper");
                        FrmV.ShowDialog(this);
                    }
                    else if (GrdSubconOpMap.CurrentCell.ColumnIndex == 6)
                    {
                        Callsearch("Color");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SubOper");
                        FrmV.ShowDialog(this);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSubconOpMap_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;

                }
                else if ((int)e.KeyCode == keyCode)
                {
                    if (GrdSubconOpMap.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("Part");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SubOper");
                        FrmV.ShowDialog(this);
                    }
                    else if (GrdSubconOpMap.CurrentCell.ColumnIndex == 3)
                    {
                        Callsearch("Operation");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SubOper");
                        FrmV.ShowDialog(this);
                    }
                    else if (GrdSubconOpMap.CurrentCell.ColumnIndex == 6)
                    {
                        Callsearch("Color");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SubOper");
                        FrmV.ShowDialog(this);
                    }
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
                if (e.KeyCode == Keys.F2)
                {
                    SW.STRowDelete(GrdSubconOpMap);
                    SW.SWRowHeaderNo(GrdSubconOpMap);
                }
                else if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdSubconOpMap.Rows.Insert(GrdSubconOpMap.CurrentRow.Index, DataGrid);
                    SW.SWRowHeaderNo(GrdSubconOpMap);
                }
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdSubconOpMap, GrdSubconOpMap.ColumnCount, 13);
                }
                if (GrdSubconOpMap.CurrentCell.ColumnIndex == 6)
                {
                    if (e.KeyCode == Keys.Delete)
                    {
                        int Row = GrdSubconOpMap.CurrentRow.Index;
                        int Col = GrdSubconOpMap.CurrentCell.ColumnIndex;

                        // GrdSubconOpMap.Clear(ClearFlags.Content, Row, Col);
                        GrdSubconOpMap.ClearSelection();

                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

            SW.SWRowHeaderNo(GrdSubconOpMap);
        }

        private void GrdSubconOpMap_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            if (GrdSubconOpMap.CurrentCell.ColumnIndex == 1)
            {
                LblHelp1.Visible = true;
            }
            else
            {
                LblHelp1.Visible = true;
            }
            if (GrdSubconOpMap.CurrentCell.ColumnIndex == 4)
            {
                LblHelp1.Visible = true;
            }
            else
            {
                LblHelp1.Visible = true;
            }
            if (GrdSubconOpMap.Rows.Count > 1)
            {
                LblRowDlt.Visible = true;
            }
            else
            {
                LblRowDlt.Visible = false;
            }
            LblInsert.Visible = true;
        }

        private void GrdSubconOpMap_CellEndEdit(object sender, DataGridViewCellEventArgs e)
        {
            //int i = GrdSubconOpMap.Rows.Count;
            //for (i = 1; i < GrdSubconOpMap.Rows.Count; i++)
            //{

            if ((String)GrdSubconOpMap.CurrentRow.Cells[7].Value == "Direct")
            {

                GrdSubconOpMap.CurrentRow.Cells[8].ReadOnly = true;
                GrdSubconOpMap.CurrentRow.Cells[8].Value = String.Empty;
                GrdSubconOpMap.CurrentRow.Cells[8].Value = "";
                GrdSubconOpMap.CurrentRow.Cells[8].Style.BackColor = Color.LightGray;
                GrdSubconOpMap.CurrentRow.Cells[9].ReadOnly = true;
                GrdSubconOpMap.CurrentRow.Cells[9].Value = String.Empty;
                GrdSubconOpMap.CurrentRow.Cells[9].Value = "";
                GrdSubconOpMap.CurrentRow.Cells[9].Style.BackColor = Color.LightGray;

            }
            else if ((String)GrdSubconOpMap.CurrentRow.Cells[7].Value == "Conversion")
            {
                GrdSubconOpMap.CurrentRow.Cells[8].ReadOnly = false;
                GrdSubconOpMap.CurrentRow.Cells[8].Style.BackColor = Color.White;
                GrdSubconOpMap.CurrentRow.Cells[9].ReadOnly = false;
                GrdSubconOpMap.CurrentRow.Cells[9].Style.BackColor = Color.White;

            }
            //if ((String)GrdSubconOpMap.CurrentRow.Cells[7].Value == "Conversion")
            //{
            //    if ((String)GrdSubconOpMap.CurrentRow.Cells[8].Value == "" || (String)GrdSubconOpMap.CurrentRow.Cells[8].Value == null)
            //    {
            //        MessageBox.Show("Conversion Type should not be Empty");
            //        return;
            //    }
            //    else if ((String)GrdSubconOpMap.CurrentRow.Cells[9].Value == "" || (String)GrdSubconOpMap.CurrentRow.Cells[9].Value == null)
            //    {
            //        MessageBox.Show("Weight/SQM should not be Empty");
            //        return;
            //    }

            //}

            //  }

        }

        private void GrdSubconOpMap_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (GrdSubconOpMap.CurrentCell.ColumnIndex == 0)
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    Callsearch("Part");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SubOper");
                    FrmV.ShowDialog(this);
                }
            }
            if (GrdSubconOpMap.CurrentCell.ColumnIndex == 3)
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    Callsearch("Operation");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SubOper");
                    FrmV.ShowDialog(this);
                }
            }
            if (GrdSubconOpMap.CurrentCell.ColumnIndex == 6)
            {
                Callsearch("Color");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SubOper");
                FrmV.ShowDialog(this);
                //GrdflxSubConMapp.Col = 5;
            }

            SW.SWRowHeaderNo(GrdSubconOpMap);
        }

        private void GrdSubconOpMap_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            //if ((String)GrdSubconOpMap.CurrentRow.Cells[7].Value == "Conversion")
            //{
            //    if ((String)GrdSubconOpMap.CurrentRow.Cells[8].Value == "" || (String)GrdSubconOpMap.CurrentRow.Cells[8].Value == null)
            //    {
            //        MessageBox.Show("Conversion Type should not be Empty");
            //        return;
            //    }
            //    else if ((String)GrdSubconOpMap.CurrentRow.Cells[9].Value == "" || (String)GrdSubconOpMap.CurrentRow.Cells[9].Value == null)
            //    {
            //        MessageBox.Show("Weight/SQM should not be Empty");
            //        return;
            //    }

            //}

        }

        private void GrdSubconOpMap_CellValidated(object sender, DataGridViewCellEventArgs e)
        {
            //if ((String)GrdSubconOpMap.CurrentRow.Cells[7].Value == "")
            //{
            //    if ((String)GrdSubconOpMap.CurrentRow.Cells[11].Value == "")
            //    {
            //        MessageBox.Show("choose The  rate type");
            //    }




            //}
            //else
            //{
            //    MessageBox.Show("choose The  product code");
            //}
            if (Convert.ToString(GrdSubconOpMap.CurrentRow.Cells[11].Value) != "")
            {
                if ((String)GrdSubconOpMap.CurrentRow.Cells[7].Value != "")
                {
                    if ((String)GrdSubconOpMap.CurrentRow.Cells[3].Value != "")
                    {
                        if ((String)GrdSubconOpMap.CurrentRow.Cells[0].Value != "")
                        {
                        }
                        else
                        {
                            MessageBox.Show("choose The  product code");
                        }
                    }
                  
                }
            }
            //if ((String)GrdSubconOpMap.CurrentRow.Cells[7].Value == "Conversion")
            //{
            //    if ((String)GrdSubconOpMap.CurrentRow.Cells[8].Value == "" || (String)GrdSubconOpMap.CurrentRow.Cells[8].Value == null)
            //    {
            //        MessageBox.Show("Conversion Type should not be Empty");
            //        return;
            //    }
            //    else if ((String)GrdSubconOpMap.CurrentRow.Cells[9].Value == "" || (String)GrdSubconOpMap.CurrentRow.Cells[9].Value == null)
            //    {
            //        MessageBox.Show("Weight/SQM should not be Empty");
            //        return;
            //    }

            //}

        }

        private void GrdSubconOpMap_Leave(object sender, EventArgs e)
        {
            if ((String)GrdSubconOpMap.CurrentRow.Cells[7].Value == "Conversion")
            {
                if ((String)GrdSubconOpMap.CurrentRow.Cells[8].Value == "" || (String)GrdSubconOpMap.CurrentRow.Cells[8].Value == null)
                {
                    MessageBox.Show("Conversion Type should not be Empty");
                    return;
                }
                else if (string.IsNullOrEmpty(GrdSubconOpMap.CurrentRow.Cells[9].Value.ToString()))
                {
                    MessageBox.Show("Weight/SQM should not be Empty");
                    return;
                }

            }

        }
    }
}
