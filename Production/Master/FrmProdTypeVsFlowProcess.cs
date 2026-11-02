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
    public partial class FrmProdTypeVsFlowProcess : Form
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

        public FrmProdTypeVsFlowProcess(string Vendor = "")
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
            SW.SWFormColor(this);
            SW.SWLabelColor(this);
          
                SW.SWRowHeaderNocomp(GrdSSubMap);
                GrdSSubMap.Rows.Count = 1;
                BtnSubmit.Enabled = false;
                BtnSubmit.Text = "&Update";
                StrAction = "Update";
            
        }

        public void call()
        {
            StrAction = "Update";
            BtnSubmit.Text = "&Update";
            BtnSubmit.Enabled = false;

        }

        private void FrmSubconOprMap_Load(object sender, EventArgs e)
        {

            SW.SWRowHeaderNocomp(FlexProduct);
            SW.SWRowHeaderNocomp(GrdSSubMap);

            SW.SetFunctionalrights("Production", "Product Type Wise FlowProcess");
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");
        
            FillGrid("Fill");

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
                dt = BL.SelectProductFlow("Fill", "");
                //dt = BL.SelectProductFlow("Fill", "", "", TxtPageNo.Text, CmbPageSize.Text, 0);
            }
            else
            {
                dt = BL.SelectProductFlow("Fill", "");
            }
            int row = dt.Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GrdSSubMap.Rows.Add();
                   
                    GrdSSubMap[i + 1, 1] = dt.Rows[i]["ProductType"].ToString();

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
                    GrdSSubMap[i + 1, 1] = dt.Rows[i]["ProductType"].ToString();
                   // GrdSSubMap[i + 1, 2] = SW.SWGet_Name("PartyName", "Tbl_VendorHd", "PartyCode", dt.Rows[i]["SubContractCode"].ToString());

                }
                SW.SWRowHeaderNocomp(GrdSSubMap);
            }
           

        }

        public void DisplayDtTable(String SubContractCode, String Type)
        {


            FlexProduct.Rows.Count = 1;
            DataTable DT = new DataTable();
            DT = BL.SelectProductFlow(Type, SubContractCode);
            int row = DT.Rows.Count;
            if (row > 0)
            {
                //GrdHun.Rows.Count = 1;
                for (int i = 0; i < row; i++)
                {

                    FlexProduct.Rows.Add();
                    FlexProduct[i + 1, 1] = DT.Rows[i]["OperationCode"].ToString();
                    FlexProduct[i + 1, 2] = DT.Rows[i]["OperationName"].ToString();
                    FlexProduct[i + 1, 3] = DT.Rows[i]["Location"].ToString();
                    FlexProduct[i + 1, 4] = DT.Rows[i]["OperationNo"].ToString();
                    FlexProduct[i + 1, 5] = DT.Rows[i]["Remarks"].ToString();

                }
                SW.SWRowHeaderNocomp(FlexProduct);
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
            DtData.Columns.Add(new DataColumn("OperationCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("OperationName", typeof(String)));
            DtData.Columns.Add(new DataColumn("Location", typeof(String)));
            DtData.Columns.Add(new DataColumn("UserId", typeof(String)));
            DtData.Columns.Add(new DataColumn("EntryDate", typeof(String)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));
            DtData.Columns.Add(new DataColumn("Remarks", typeof(String)));
            DtData.Columns.Add(new DataColumn("OperationNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("ProductType", typeof(String)));

            for (int i = 0; i < FlexProduct.Rows.Count - 1; i++)
            {
                
                    DRow = DtData.NewRow();
    
                    DRow["ProductType"] = CmpProduct.Text;
                    DRow["OperationCode"] = Convert.ToString(FlexProduct[i + 1, 1]);
                    DRow["OperationName"] = Convert.ToString(FlexProduct[i + 1, 2]);
                    DRow["Location"] = Convert.ToString(FlexProduct[i + 1, 3]);
                    DRow["OperationNo"] = Convert.ToString(FlexProduct[i + 1, 4]);
                    DRow["Remarks"] = Convert.ToString(FlexProduct[i + 1, 5]);
                    DRow["UserId"] = SWOT_MFG.MdlAuto.StrUserName;
                    DRow["EntryDate"] = EntryDate;
                    DRow["SINO"] = Convert.ToInt32(i + 1);
        
                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;
                
            }





            DtInsert = BL.ProductFlow(CmpProduct.Text, Type, DtAllocate, MdlAuto.StrUserName, EntryDate);

                ErrorResult = BL.checkErrorinDatatable(DtInsert);
                if (ErrorResult == "No Error" || ErrorResult == "No Records")
                {
                    MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    DtData.Rows.Clear();
                    FillGrid("Fill");
                    FlexProduct.Rows.Count = 1;
                    FlexProduct.Rows.Count = 2;
                    //GrdSubconOpMap.Rows.Add();
               
                    SW.SWCntrlsClear(this);
                    SW.SetFunctionalrights("Production", "Product Type Wise FlowProcess");
                    StrAction = "Save";
                    SW.SWFormButtonStatus(this, "Save");
                  

                
            }
            
        }

        public void Callsearch(String _strOpt)
        {
            int CurrentRow = FlexProduct.Row;
          
            switch (_strOpt)
            {
                        
                case "Sub":
                    SW.SWComSearch("ProductTypeWiseSCOPnCallsearch", "PRODUCTTYPEFLOW", "Sub", "", "", "", "", "", "", "", "", "");
                    break;
               
                case "Operation":
                    SW.SWComSearch("ProductTypeWiseSCOPnCallsearch", "SCOPERATION", "Operation", "", "", "", "", "", "", "", "", "");
                    break;
            
            }
          
        }

        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {
     
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "Sub":
                    TxtSSubcontractorCode.Text = FrmViewNew.listvar;
                    break;

               
                case "Operation":
                    int RowCount = FlexProduct.RowSel;
                    {
                        FlexProduct[RowCount, 1] = FrmViewNew.listvar;
                        FlexProduct[RowCount, 2] = FrmViewNew.ListSubVar;
                        for (int i = 0; i < FlexProduct.Rows.Count - 1; i++)
                        {
                            FlexProduct[RowCount, 4] = Convert.ToDouble(i + 1) * 10;
                        }
                       
                    }

                    break;
            }
            
        }

        public void sDisplayDtTable(String SubContractCode, String Type)
        {
         
            //DataTable dt = new DataTable();
            //dt = BL.SelectProductFlow("SelectDt", SubContractCode, "", "", "", 0);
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

       
        private void FrmSubconOprMap_FormClosing(object sender, FormClosingEventArgs e)
        {
            e.Cancel = true;
           SW.SetFunctionalrights("Production", "Product Type Wise FlowProcess");
            SW.SWCallSave(this, "EXIT");
            SW.SWFormButtonStatus(this, "Exit");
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
                    if (SW.SWFlxGridValidate(FlexProduct))
                    {
                      

                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            ChangeRecord(StrAction);
                        }
                    }
                }
            
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            StrAction = "Cancel";
            if (SW.SWCallSave(this, StrAction))
            {
               SW.SetFunctionalrights("Production", "Product Type Wise FlowProcess");
                StrAction = "Cancel";
                SW.SWFormButtonStatus(this, StrAction);
                FlexProduct.Rows.Count=1;
                FlexProduct.Rows.Count = 2;
                SW.SWCntrlsClear(this);
                StrAction = "Save";
              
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
                 SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ProductFlow");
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
              SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ProductFlow");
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
         
            FillGrid("Fill1");
            TxtSSubcontractorCode.Focus();
        }

        private void TbCtrlSubconOprMap_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (TbCtrlSubconOprMap.SelectedTab.Text == "Edit")
            {
                FillGrid("Fill");
                FlexProduct.Rows.Count = 2;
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
                    if (GrdSSubMap.ColSel == 2)
                    {
                        
                       SW.SetFunctionalrights("Production", "Product Type Wise FlowProcess");
                        StrAction = "Update";
                        CmpProduct.Text = Convert.ToString(GrdSSubMap[selectedRow, 1]);
                       
                        DisplayDtTable(Convert.ToString(GrdSSubMap[selectedRow, 1]), "SelectDt");
                      
                        SW.SWFormButtonStatus(this, "Update");
         
                        TbCtrlSubconOprMap.SelectedTab = Add;
                        GrdSSubMap.Col = 1;
                        
                    }
                    else if (GrdSSubMap.ColSel == 3)
                    {
                       
                       SW.SetFunctionalrights("Production", "Product Type Wise FlowProcess");
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }
                       
                            GrdSSubMap.Col = 1;
                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                String StrDeleteErrorResult;
                                DataTable DeleteDtData = new DataTable();
                                DeleteDtData = BL.SelectProductFlow("Delete", Convert.ToString(GrdSSubMap[selectedRow, 1]));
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
                                  
                                    FlexProduct.Rows.Count=1;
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
                        
                    
                }
                //}
            }
        }
  
        private void button1_Click(object sender, EventArgs e)
        {
            
                GrdSSubMap.Rows.Count = 1;

                dt = BL.SelectProductFlow("Select",TxtSSubcontractorCode.Text);
                int row = dt.Rows.Count;
                if (row > 0)
                {
                    for (int i = 0; i < row; i++)
                    {
                        GrdSSubMap.Rows.Add();
                        GrdSSubMap[i + 1, 1] = dt.Rows[i]["ProductType"].ToString();

                    }
                    SW.SWRowHeaderNocomp(GrdSSubMap);
                }
                
         

        }

       
        private void FlexProduct_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                    if (FlexProduct.ColSel == 1)
                    {
                        Callsearch("Operation");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ProductFlow");
                        FrmV.ShowDialog(this);
                    }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FlexProduct_EnterCell(object sender, EventArgs e)
        {
            if (FlexProduct.ColSel == 2)
            {
                LblHelp1.Visible = true;
            }
            else
            {
                LblHelp1.Visible = true;
            }
            if (FlexProduct.ColSel == 4)
            {
                LblHelp1.Visible = true;
            }
            else
            {
                LblHelp1.Visible = true;
            }
            if (FlexProduct.Rows.Count > 1)
            {
                LblRowDlt.Visible = true;
            }
            else
            {
                LblRowDlt.Visible = false;
            }
            LblInsert.Visible = true;
        }

        private void FlexProduct_KeyDown(object sender, KeyEventArgs e)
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
                    if (FlexProduct.ColSel == 1)
                    {

                        Callsearch("Operation");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ProductFlow");
                        FrmV.ShowDialog(this);
                    }
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
                if (e.KeyCode == Keys.F2)
                {

                    SW.C1RowDeleteNew(FlexProduct);
                    SW.SWRowHeaderNocomp(FlexProduct);

                }
                else if (e.KeyCode == Keys.F3)
                {
                    SW.C1RowInsert(FlexProduct);
                    SW.SWRowHeaderNocomp(FlexProduct);
                }
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWFlexLastColRowGen(FlexProduct, FlexProduct.Cols.Count, 13);
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FlexProduct_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (FlexProduct.ColSel == 1)
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    Callsearch("Operation");
                  SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ProductFlow");
                    FrmV.ShowDialog(this);
                }
            }
          
        }

        private void TxtSSubcontractorCode_DoubleClick_1(object sender, EventArgs e)
        {
            Callsearch("Sub");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ProductFlow");
            FrmV.ShowDialog(this);
        }

        private void FlexProduct_Click(object sender, EventArgs e)
        {

        }

        
    }
}
