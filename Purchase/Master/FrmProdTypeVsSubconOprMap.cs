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
    public partial class FrmProdTypeVsSubconOprMap : Form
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

        public FrmProdTypeVsSubconOprMap(string Vendor = "")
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
                //TxtSubContCode.Text = Vendor;
                //TxtSubContName.Text = SW.SWGet_Name("PartyName", "Tbl_VendorHd", "PartyCode", Vendor);
                //DisplayDtTable(Vendor, "SelectDt");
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

            SW.SWRowHeaderNocomp(FlexGrdscopn);
            SW.SWRowHeaderNocomp(GrdSSubMap);

            SW.SetFunctionalrights("Purchase", "ProductTypeVsSubmapping");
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
            CmpProductType.Focus();

            SW.SWRowHeaderNocomp(GrdSSubMap);
        }
        private void resource()
        {

            //this.LblSubconCode.Text = resxSet.GetString("SubContractorCode");

            //this.LblSSubcontractorCode.Text = resxSet.GetString("SubcontractoCode");


        }

        private void FillGrid(String Event)
        {
            
            GrdSSubMap.Rows.Count = 1;
            if (Event == "Fill")
            {

                dt = BL.SelectProductSubOpMap("Fill", "", "", TxtPageNo.Text, CmbPageSize.Text, 0);
            }
            else
            {
                dt = BL.SelectProductSubOpMap("Fill1", "", "", "", "", 0);
            }
            int row = dt.Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GrdSSubMap.Rows.Add();
                    if (Event == "Fill")
                    {
                        GrdSSubMap[i + 1, 0] = dt.Rows[i]["RowNumber"].ToString();
                    }

                    GrdSSubMap[i + 1, 1] = dt.Rows[i]["SubContractCode"].ToString();
                    GrdSSubMap[i + 1, 2] = SW.SWGet_Name("PartyName", "Tbl_VendorHd", "PartyCode", dt.Rows[i]["SubContractCode"].ToString());
                    //GrdSSubMap[i + 1, 3] = dt.Rows[i]["RevNo"].ToString();
                    GrdSSubMap[i + 1, 3] = dt.Rows[i]["ProductType"].ToString();
                }
                SW.SWRowHeaderNocomp(GrdSSubMap);
            }
           
        }

        private void FillData(DataTable dt)
        {
            
            GrdSSubMap.Rows.Count = 1;
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdSSubMap.Rows.Add();
                    GrdSSubMap[i + 1, 1] = dt.Rows[i]["SubContractCode"].ToString();
                    GrdSSubMap[i + 1, 2] = SW.SWGet_Name("PartyName", "Tbl_VendorHd", "PartyCode", dt.Rows[i]["SubContractCode"].ToString());
                   // GrdSSubMap[i + 1, 3] = dt.Rows[i]["ProductType"].ToString();

                }
                SW.SWRowHeaderNocomp(GrdSSubMap);
            }
           

        }

        public void DisplayDtTable(String SubContractCode, String Type)
        {


            FlexGrdscopn.Rows.Count = 1;
            DataTable DT = new DataTable();
            DT = BL.SelectProductSubOpMap("SelectDt", SubContractCode, "", "", "", 0);
            int row = DT.Rows.Count;
            if (row > 0)
            {
                //GrdHun.Rows.Count = 1;
                for (int i = 0; i < row; i++)
                {
                    FlexGrdscopn.Rows.Add();

                    FlexGrdscopn[i + 1, 2] = DT.Rows[i]["ItemCode"].ToString();
                    FlexGrdscopn[i + 1, 3] = DT.Rows[i]["ItemName"].ToString();
                    FlexGrdscopn[i + 1, 4] = DT.Rows[i]["OperationCode"].ToString();
                    FlexGrdscopn[i + 1, 5] = DT.Rows[i]["OperationName"].ToString();
                    FlexGrdscopn[i + 1, 6] = DT.Rows[i]["SubContractCode"].ToString();
                    FlexGrdscopn[i + 1, 7] = DT.Rows[i]["SubContractName"].ToString();
                    FlexGrdscopn[i + 1, 8] = DT.Rows[i]["Rate"].ToString();
                    FlexGrdscopn[i + 1, 11] = DT.Rows[i]["CustomerPartNo"].ToString();
                    if (Convert.ToString(DT.Rows[i]["ValidTill"]) == "" || Convert.ToString(DT.Rows[i]["ValidTill"]) == null)
                    {
                        FlexGrdscopn[i + 1, 9] = null;
                    }
                    else
                    {
                        FlexGrdscopn[i + 1, 9] = (Convert.ToDateTime(DT.Rows[i]["ValidTill"]).ToString("dd/MM/yyyy"));
                    }
                


                }
                SW.SWRowHeaderNocomp(FlexGrdscopn);
            }
   
        }


        private void CalculateTotalPages(int PageSize)
        {
            dt = BL.SelectProductSubOpMap("Fill1", "", "", "", "", 0);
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
           
            DataTable dt = new DataTable();
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();

            DataRow DRow = null;
            String EntryDate = SW.SWDateNow().ToString();
            DtData.Columns.Add(new DataColumn("SubContractCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("SubContractName", typeof(String)));
            DtData.Columns.Add(new DataColumn("ItemCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("ItemName", typeof(String)));
            DtData.Columns.Add(new DataColumn("OperationCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("OperationName", typeof(String)));
            DtData.Columns.Add(new DataColumn("Rate", typeof(String)));
            DtData.Columns.Add(new DataColumn("UserId", typeof(String)));
            DtData.Columns.Add(new DataColumn("EntryDate", typeof(String)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));
            DtData.Columns.Add(new DataColumn("RevFlag", typeof(String)));
            DtData.Columns.Add(new DataColumn("RevNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("RevDate", typeof(String)));
            DtData.Columns.Add(new DataColumn("RevReason", typeof(String)));
            DtData.Columns.Add(new DataColumn("ValidTill", typeof(String)));
            DtData.Columns.Add(new DataColumn("ProductType", typeof(String)));
            DtData.Columns.Add(new DataColumn("CustomerPartNo", typeof(String)));

            for (int i = 0; i < FlexGrdscopn.Rows.Count - 1; i++)
            {
                
                    DRow = DtData.NewRow();
                    DRow["ProductType"] = CmpProductType.Text;
                    DRow["SubContractCode"] = Convert.ToString(FlexGrdscopn[i + 1, 6]);
                    DRow["SubContractName"] = Convert.ToString(FlexGrdscopn[i + 1, 7]);
                    DRow["ItemCode"] = Convert.ToString(FlexGrdscopn[i + 1, 2]);
                    DRow["ItemName"] = Convert.ToString(FlexGrdscopn[i + 1, 3]);
                    DRow["OperationCode"] = Convert.ToString(FlexGrdscopn[i + 1, 4]);
                    DRow["OperationName"] = Convert.ToString(FlexGrdscopn[i + 1, 5]);
                    DRow["Rate"] = Convert.ToString(FlexGrdscopn[i + 1, 8]);
                    DRow["CustomerPartNo"] = Convert.ToString(FlexGrdscopn[i + 1, 11]);
                    String date = Convert.ToString(Convert.ToString(FlexGrdscopn[i + 1, 9]));
                    if (date != "" && date != "01/01/0001 00:00:00")
                    {
                        DRow["ValidTill"] = (Convert.ToDateTime(FlexGrdscopn[i + 1, 9]).ToString("dd/MM/yyyy"));
                    }
                    else
                    {
                        DRow["ValidTill"] = "";
                    }
                    DRow["UserId"] = SWOT_MFG.MdlAuto.StrUserName;
                    DRow["EntryDate"] = EntryDate;
                    DRow["SINO"] = Convert.ToInt32(i + 1);
                    DRow["RevNo"] = txtCustRev.Text;
                    DRow["RevDate"] = txtRevDt.Text;
                    DRow["RevReason"] = TxtRevRec.Text;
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

                DtInsert = BL.ProductSubOpMap(CmpProductType.Text, Type, DtAllocate, MdlAuto.StrUserName, Srevflag, txtCustRev.Text, txtRevDt.Text, TxtRevRec.Text);

                ErrorResult = BL.checkErrorinDatatable(DtInsert);
                if (ErrorResult == "No Error" || ErrorResult == "No Records")
                {
                    MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    DtData.Rows.Clear();
                    FillGrid("Fill");
                    FlexGrdscopn.Rows.Count = 1;
                    FlexGrdscopn.Rows.Count = 2;
                    //GrdSubconOpMap.Rows.Add();
                    c1NumericEdit1.Value = 0.00;
                    SW.SWCntrlsClear(this);
                    SW.SetFunctionalrights("Purchase", "ProductTypeVsSubmapping");
                    StrAction = "Save";
                    SW.SWFormButtonStatus(this, "Save");
                    TxtSubContCode.Focus();
                    ChkRev.Visible = false;
                    CmpProductType.Focus();

                }
                else
                {
                    MessageBox.Show("Error Result :" + ErrorResult.ToString());
                }

            }
            
        }

        public void Callsearch(String _strOpt)
        {
            int CurrentRow = FlexGrdscopn.Row;
          
            switch (_strOpt)
            {
                        
                case "Sub":
                    SW.SWComSearch("ProductTypeWiseSCOPnCallsearch", "SUBCONOPERATIONMAPSUBOPE", "Sub", "", "", "", "", "", "", "", "", "");
                    break;
                case "Part":
                    SW.SWComSearch("ProductTypeWiseSCOPnCallsearch", "SUBCONOPERATIONMAPPART", "Part", CmpProductType.Text, "", "", "", "", "", "", "", "");
                    break;
                case "Operation":
                    SW.SWComSearch("ProductTypeWiseSCOPnCallsearch", "SCOPERATION1", "Operation", CmpProductType.Text, "", "", "", "", "", "", "", "");
                    break;
                case "Subedit":
                    SW.SWComSearch("ProductTypeWiseSCOPnCallsearch", "SUBCONOPERATIONMAPSUB", "Subedit", "", "", "", "", "", "", "", "", "");
                    break;

                case "FindNo":
                    SW.SWComSearch("ProductTypeWiseSCOPnCallsearch", "SUBCONOPERATIONMAPFIND", "FindNo", CmpProductType.Text, "", "", "", "", "", "", "", "");
                    break;
            }
          
        }

        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {
     
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "Sub":
                    int RowCount2 = FlexGrdscopn.RowSel;
                    {

                        FlexGrdscopn[RowCount2, 6] = FrmViewNew.listvar;
                        FlexGrdscopn[RowCount2, 7] = FrmViewNew.ListSubVar;
                        SW.SWRowHeaderNocomp(FlexGrdscopn);
                       
                    }
                 
                    break;


                case "Subedit":
                    TxtSSubcontractorCode.Text = FrmViewNew.listvar;
                    //TxtSubContName.Text = FrmViewNew.ListSubVar;
                    //FlexGrdscopn.Focus();
                    break;
                case "FindNo":
                    TxtFindPartNo.Text = FrmViewNew.listvar;
                    TxtFindOperation.Text = FrmViewNew.ListSubVar2;
                    //TxtSubContName.Text = FrmViewNew.ListSubVar;
                    //FlexGrdscopn.Focus();
                    break;

                case "Part":
                    int RowCount1 = FlexGrdscopn.RowSel;
                    {

                        FlexGrdscopn[RowCount1, 2] = FrmViewNew.listvar;
                        FlexGrdscopn[RowCount1, 3] = FrmViewNew.ListSubVar;
                        FlexGrdscopn[RowCount1, 11] = FrmViewNew.ListSubVar1;


                        SW.SWRowHeaderNocomp(FlexGrdscopn);
                       
                    }
                 
                    break;

                case "Operation":
                    //int CurRow = FlexGrdscopn.RowSel;
                    int CurRow = FlexGrdscopn.RowSel;
                    String Part = Convert.ToString(FlexGrdscopn[CurRow, 2]);
                    if (SW.SWFlexGridCheckReaptedTwo(FlexGrdscopn, Part, FrmViewNew.listvar, 2, 4))
                    {
                        FlexGrdscopn[CurRow, 4] = FrmViewNew.listvar;
                        FlexGrdscopn[CurRow, 5] = FrmViewNew.ListSubVar;
                        SW.SWRowHeaderNocomp(FlexGrdscopn);    
                    }
                    else
                    {
                        MessageBox.Show("This Operation Already Exist", SW.strCompanyName);
                    }
                    break;
            }
            
        }

        public void sDisplayDtTable(String SubContractCode, String Type)
        {
         
            //DataTable dt = new DataTable();
            //dt = BL.SelectProductSubOpMap("SelectDt", SubContractCode, "", "", "", 0);
            //int row = dt.Rows.Count;
            //if (row > 0)
            //{
            //    for (int i = 0; i < row; i++)
            //    {
            //        GrdSubconOpMap.Rows.Add();
            //        GrdSubconOpMap.Rows[i].Cells[0].Value = dt.Rows[i]["ProductCode"].ToString();
            //        GrdSubconOpMap.Rows[i].Cells[1].Value = SW.SWGet_Name("CustomerPartNo", "ViwitemallDetails", "ItemCode", dt.Rows[i]["ProductCode"].ToString());
            //        GrdSubconOpMap.Rows[i].Cells[2].Value = dt.Rows[i]["ProductName"].ToString();
            //        GrdSubconOpMap.Rows[i].Cells[3].Value = dt.Rows[i]["OperationCode"].ToString();
            //        GrdSubconOpMap.Rows[i].Cells[4].Value = dt.Rows[i]["OperationName"].ToString();
            //        GrdSubconOpMap.Rows[i].Cells[5].Value = dt.Rows[i]["ColorCode"].ToString();
            //        GrdSubconOpMap.Rows[i].Cells[6].Value = SW.SWGet_Name("ColoName", "Tbl_Color", "ColorCode", dt.Rows[i]["ColorCode"].ToString());
            //        GrdSubconOpMap.Rows[i].Cells[10].Value = dt.Rows[i]["Rate"].ToString();
            //    }
            //    SW.SWRowHeaderNocomp(GrdSSubMap);
            //}
        
        }

        private void TxtSubContCode_DoubleClick(object sender, EventArgs e)
        {
            if (StrAction == "Save")
            {
                Callsearch("SubOpe");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ProductSubOper");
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
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ProductSubOper");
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
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ProductSubOper");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

        private void FrmSubconOprMap_FormClosing(object sender, FormClosingEventArgs e)
        {
            e.Cancel = true;
            SW.SetFunctionalrights("Purchase", "ProductTypeVsSubmapping");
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

            //if (TxtSubContCode.Text == "")
            //{
            //    MessageBox.Show("Subcontractor Code should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
            //    TxtSubContCode.Focus();
            //}
            // int i = GrdflxSubConMapp.Rows.Count;


            else
            {

                if (SW.ValidateForm(this))
                {
                    if (SW.SWFlxGridValidate(FlexGrdscopn))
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
                SW.SetFunctionalrights("Purchase", "ProductTypeVsSubmapping");
                StrAction = "Cancel";
                SW.SWFormButtonStatus(this, StrAction);
                FlexGrdscopn.Rows.Count=1;
                FlexGrdscopn.Rows.Count = 2;
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                TxtSubContCode.Focus();
                // GrdSubconOpMap.Rows.Add();
                c1NumericEdit1.Value = 0.00;
                ChkRev.Visible = false;
                CmpProductType.Focus();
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
            Callsearch("Subedit");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ProductSubOper");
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
                    Callsearch("Subedit");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ProductSubOper");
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
                Callsearch("Subedit");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ProductSubOper");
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

                        SW.SetFunctionalrights("Purchase", "ProductTypeVsSubmapping");
                        StrAction = "Update";
                        CmpProductType.Text = Convert.ToString(GrdSSubMap[selectedRow, 3]);
                     
                        //TxtSubContCode.Text = Convert.ToString(GrdSSubMap[selectedRow, 1]);
                        //TxtSubContName.Text = Convert.ToString(GrdSSubMap[selectedRow, 2]);
                        DisplayDtTable(Convert.ToString(GrdSSubMap[selectedRow, 3]), "Select");
                        if (TxtSubContCode.Text != "")
                        {
                            ChkRev.Visible = true;
                        }
                        SW.SWFormButtonStatus(this, "Update");
                        TxtSubContCode.Focus();
                        TbCtrlSubconOprMap.SelectedTab = Add;
                        GrdSSubMap.Col = 1;
                        
                    }
                    else if (GrdSSubMap.ColSel == 5)
                    {

                        SW.SetFunctionalrights("Purchase", "ProductTypeVsSubmapping");
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }
                        //if (SW.ChkReverseData("This Subcontractor Code ", "Tbl_PricePanelApproval", "VendorCode", Convert.ToString(GrdSSubMap[selectedRow, 1]), "RevNo", Convert.ToString(GrdSSubMap[selectedRow, 3]), "Price Panel Approval"))
                        //{
                            GrdSSubMap.Col = 1;
                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                String StrDeleteErrorResult;
                                DataTable DeleteDtData = new DataTable();
                                DeleteDtData = BL.SelectProductSubOpMap("Delete", Convert.ToString(GrdSSubMap[selectedRow, 3]), MdlAuto.StrUserName, "", "", 0);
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
                                    FlexGrdscopn.Rows.Count=1;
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
                        
                    //}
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

       

        private void GrdflxSubConMapp_MouseDoubleClick(object sender, MouseEventArgs e)
        {
            //if (GrdflxSubConMapp.MouseRow != 0 && GrdflxSubConMapp.MouseCol != 0)
            // {
            //     if (TxtSubContCode.Text != "")
            //     {
            //         if (GrdflxSubConMapp.ColSel == 1)
            //         {
            //             Callsearch("Part");
            //    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ProductSubOper");
            //             FrmV.ShowDialog(this);
            //             GrdflxSubConMapp.Col = 2;
            //         }
            //         else if (GrdflxSubConMapp.ColSel == 4)
            //         {
            //             Callsearch("Operation");
            //    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ProductSubOper");
            //             FrmV.ShowDialog(this);
            //             GrdflxSubConMapp.Col = 5;
            //         }
            //         else if (GrdflxSubConMapp.ColSel == 7)
            //         {
            //             Callsearch("Color");
            //    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ProductSubOper");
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
            dtH = BL.SelectProductSubOpMapDS("ApprovalPending", TxtSubContCode.Text, "", "", "", 0);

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
                
                GrdSSubMap.Rows.Count = 1;

                dt = BL.SelectProductSubOpMap("Select", TxtSSubcontractorCode.Text, "", "", "", 0);
                int row = dt.Rows.Count;
                if (row > 0)
                {
                    for (int i = 0; i < row; i++)
                    {
                        GrdSSubMap.Rows.Add();
                        GrdSSubMap[i + 1, 1] = dt.Rows[i]["SubContractCode"].ToString();
                        GrdSSubMap[i + 1, 2] = dt.Rows[i]["SubContractName"].ToString();
                        GrdSSubMap[i + 1, 3] = dt.Rows[i]["ProductType"].ToString();
                    }
                    SW.SWRowHeaderNocomp(GrdSSubMap);
                }
                
            }

        }

      

        private bool check()
        {

            bool Chk = false;
            DataTable CheckDtData = new DataTable();
            //if (ChkReverseData("This SubcontractorCode ", "Tbl_PricePanelApproval", "VendorCode", TxtSubContCode.Text, "", "", "Subcontractor Price Panel Approval") == false)
            //{
            //    Chk = true;
            //    return true;

            //}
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

   


        private void FlexGrdscopn_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (FlexGrdscopn.ColSel == 6)
                {
                    Callsearch("Sub");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ProductSubOper");
                    FrmV.ShowDialog(this);
                }
               
                else if (FlexGrdscopn.ColSel == 2)
                    {
                        Callsearch("Part");
                       SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ProductSubOper");
                        FrmV.ShowDialog(this);
                    }
                    else if (FlexGrdscopn.ColSel == 4)
                    {
                        Callsearch("Operation");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ProductSubOper");
                        FrmV.ShowDialog(this);
                    }

               
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FlexGrdscopn_EnterCell(object sender, EventArgs e)
        {
            if (FlexGrdscopn.ColSel == 2)
            {
                LblHelp1.Visible = true;
            }
            else
            {
                LblHelp1.Visible = true;
            }
            if (FlexGrdscopn.ColSel == 4)
            {
                LblHelp1.Visible = true;
            }
            else
            {
                LblHelp1.Visible = true;
            }
            if (FlexGrdscopn.Rows.Count > 1)
            {
                LblRowDlt.Visible = true;
            }
            else
            {
                LblRowDlt.Visible = false;
            }
            LblInsert.Visible = true;
        }

        private void FlexGrdscopn_KeyDown(object sender, KeyEventArgs e)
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
                    if (FlexGrdscopn.ColSel == 6)
                    {

                        Callsearch("Sub");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ProductSubOper");
                        FrmV.ShowDialog(this);
                    }
                    else if (FlexGrdscopn.ColSel == 2)
                    {

                        Callsearch("Part");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ProductSubOper");
                        FrmV.ShowDialog(this);
                    }
                    else if (FlexGrdscopn.ColSel == 4)
                    {

                        Callsearch("Operation");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ProductSubOper");
                        FrmV.ShowDialog(this);
                    }

                }
                else
                {
                    e.SuppressKeyPress = false;
                }
                if (e.KeyCode == Keys.F2)
                {

                    SW.C1RowDeleteNew(FlexGrdscopn);
                    SW.SWRowHeaderNocomp(FlexGrdscopn);

                }
                else if (e.KeyCode == Keys.F3)
                {
                    SW.C1RowInsert(FlexGrdscopn);
                    SW.SWRowHeaderNocomp(FlexGrdscopn);
                }
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWFlexLastColRowGen(FlexGrdscopn, FlexGrdscopn.Cols.Count, 13);
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FlexGrdscopn_KeyPress(object sender, KeyPressEventArgs e)
        {

            if (FlexGrdscopn.ColSel == 6)
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    Callsearch("Sub");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ProductSubOper");
                    FrmV.ShowDialog(this);
                }
            }
            if (FlexGrdscopn.ColSel == 2)
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    Callsearch("Part");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ProductSubOper");
                    FrmV.ShowDialog(this);
                }
            }
            if (FlexGrdscopn.ColSel == 4)
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    Callsearch("Operation");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ProductSubOper");
                    FrmV.ShowDialog(this);
                }
            }
        }

        private void CmpProductType_SelectedIndexChanged(object sender, EventArgs e)
        {

        }

        private void CmpProductType_Enter(object sender, EventArgs e)
        {
            try
            {
                String StrGradeName = "";
                CmpProductType.Items.Clear();
                DataTable Dt = new DataTable();
                Dt = BL.SelectProductSubOpMap("EditFill", "", "", "", "", 0);
                if (Dt.Rows.Count > 0)
                {
                    for (int i = 0; i < Dt.Rows.Count; i++)
                    {
                        StrGradeName = Dt.Rows[i]["ItemCategory"].ToString();

                        if (StrGradeName != "" && StrGradeName != null)
                        {
                            CmpProductType.Items.Add(StrGradeName);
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

        private void CmpProductType_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int ascii = Convert.ToInt16(e.KeyCode);
                if (ascii != 38 && ascii != 40)
                {
                    e.Handled = true;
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

        private void CmpProductType_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtFindPartNo_Leave(object sender, EventArgs e)
        {
            try
            {
                String PartNo, Partno1, OrderNo,Operation;
                int count = 0;
               
                DataTable dt =new DataTable();
                dt = BL.SelectProductSubOpMap("Find", TxtFindPartNo.Text, TxtFindOperation.Text, "", "", 0);
                    if (dt.Rows.Count > 0)
                    {

                        for (int i = 0; i < FlexGrdscopn.Rows.Count - 1; i++)
                        {
                            //PartNo = dt.Rows[i]["ItemCode"].ToString();
                            //Operation = dt.Rows[i]["OperationCode"].ToString();
                            PartNo = Convert.ToString(FlexGrdscopn[i + 1, 2]);
                            Operation = Convert.ToString(FlexGrdscopn[i + 1, 4]);
                            //PartNo = Convert.ToString(FlexGrdscopn[i + 1, 2]);
                            //Partno1 = Convert.ToString(FlexGrdscopn[i + 1, 3]);
                            //OrderNo = Convert.ToString(FlexGrdscopn[i + 1, 11]);
                          
                            if ((PartNo).ToUpper() == (TxtFindPartNo.Text).ToUpper() && (Operation).ToUpper() == (TxtFindOperation.Text).ToUpper())
                            {
                                FlexGrdscopn.Select(i + 1, 2);
                              
                                count = count + 1;
                                return;
                            }
                            //if ((PartNo).ToUpper() == (TxtFindPartNo.Text).ToUpper())
                            //{
                            //    FlexGrdscopn.Select(i + 1, 2);
                            //    count = count + 1;
                            //    return;
                            //}
                            //else if ((Partno1).ToUpper() == (TxtFindPartNo.Text).ToUpper())
                            //{
                            //    FlexGrdscopn.Select(i + 1, 3);
                            //    count = count + 1;
                            //    return;
                            //}
                            //else if ((OrderNo).ToUpper() == (TxtFindPartNo.Text).ToUpper())
                            //{
                            //    FlexGrdscopn.Select(i + 1, 11);
                            //    count = count + 1;
                            //    return;
                            //}

                        }
                    }
                if (count == 0)
                {
                    MessageBox.Show("Enter Text not in ProductTypeWiseSCOperationMapping");
                    return;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtFindPartNo_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("FindNo");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ProductSubOper");
            FrmV.ShowDialog(this);
        }

        private void TxtFindPartNo_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("FindNo");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ProductSubOper");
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

        private void TxtFindPartNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("FindNo");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ProductSubOper");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
            e.Handled = true;
        }
    }
}
