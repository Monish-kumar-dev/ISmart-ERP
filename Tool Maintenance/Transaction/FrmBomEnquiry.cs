using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using C1.Win.C1FlexGrid;
using System.Data.OleDb;
using System.IO;
using System.Data.SqlClient;

namespace SWOT_MFG
{
    public partial class FrmBomEnquiry : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult, StrErrorResult;
        int _intIncNo, _RevIncNo;
        string FileExtension = "";
        DataTable DtData7 = new DataTable();
        DataTable DtAllocate7 = new DataTable();
        DataRow DRow7;
        String UplodeFile = "";
        String data = "0";
       
        String UplodeFile1 = "";
        DataTable DtData4 = new DataTable();
        DataTable DtAllocate4 = new DataTable();
        DataRow DRow4 = null;
        int k = 1;
        DataTable DtData = new DataTable();
        DataTable DtAllocate = new DataTable();
        DataTable DtData5 = new DataTable();
        DataTable DtAllocate5 = new DataTable();
        DataRow DRow5 = null;
        //string FileExtension = "";
        String EnquiryBom = "";

        public FrmBomEnquiry(string EnquiryNo = "",string PartNo="")
        {
            InitializeComponent();
            if (!String.IsNullOrEmpty(EnquiryNo))
            {
                TxtWoNo.Text = EnquiryNo;


                EnquiryBom = SW.SWGet_Name("InternalWoNo", "EnquiryBomHD", "InternalWoNo", EnquiryNo);

                if (EnquiryBom != "")
                {
                    LoadData(EnquiryNo);
                }
                else
                {
                    LoadDataHeader(EnquiryNo, PartNo);
                }
                data = "1";
            }
            

        }

        private void FrmToolBOM_Load(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("Marketing", "Enquiry Bom");
            FlxToolBOM.Rows[0].Height = 25;
            SW.SWRowHeaderNocomp(FlxToolBOM);
            if (data != "1")
            {

                DtData7.Columns.Add(new DataColumn("InternalWoNo", typeof(string)));
                DtData7.Columns.Add(new DataColumn("PartCode", typeof(string)));
                DtData7.Columns.Add(new DataColumn("DrawingNo", typeof(string)));
                DtData7.Columns.Add(new DataColumn("Path", typeof(string)));
                DtData7.Columns.Add(new DataColumn("DrawingRevisionNo", typeof(string)));
                DtData7.Columns.Add(new DataColumn("CreatedDate", typeof(DateTime)));
                DtData7.Columns.Add(new DataColumn("DrawingOwner", typeof(string)));
                DtData7.Columns.Add(new DataColumn("DrawingBy", typeof(string)));
                DtData7.Columns.Add(new DataColumn("SINo", typeof(int)));
            }
                DtData4.Columns.Add(new DataColumn("InternalWoNo", typeof(string)));
                DtData4.Columns.Add(new DataColumn("PartNo", typeof(string)));
                DtData4.Columns.Add(new DataColumn("PartName", typeof(string)));
                DtData4.Columns.Add(new DataColumn("Specification", typeof(string)));
                DtData4.Columns.Add(new DataColumn("Value", typeof(string)));
                DtData4.Columns.Add(new DataColumn("SINo", typeof(string)));
            
            
            DtData5.Columns.Add(new DataColumn("InternalWoNo", typeof(string)));
            DtData5.Columns.Add(new DataColumn("PartNo", typeof(string)));
            DtData5.Columns.Add(new DataColumn("PartName", typeof(string)));
            DtData5.Columns.Add(new DataColumn("MaterialCode", typeof(string)));
            DtData5.Columns.Add(new DataColumn("Specification", typeof(string)));
            DtData5.Columns.Add(new DataColumn("Value", typeof(string)));
            DtData5.Columns.Add(new DataColumn("Standard", typeof(string)));
            DtData5.Columns.Add(new DataColumn("Grade", typeof(string)));
            DtData5.Columns.Add(new DataColumn("SINo", typeof(string)));


            DtData.Columns.Add(new DataColumn("InternalWoNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("FGItemCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("CategoryCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("ItemCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("ItemName", typeof(string)));
            DtData.Columns.Add(new DataColumn("CustomerPartNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("MaterialCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("MaterialName", typeof(string)));
            DtData.Columns.Add(new DataColumn("MaterialShape", typeof(string)));
            DtData.Columns.Add(new DataColumn("Standard", typeof(String)));
            DtData.Columns.Add(new DataColumn("Grade", typeof(String)));
            DtData.Columns.Add(new DataColumn("QtyinNos", typeof(double)));
            DtData.Columns.Add(new DataColumn("QtyinWeight", typeof(double)));
            DtData.Columns.Add(new DataColumn("BLength", typeof(double)));
            DtData.Columns.Add(new DataColumn("BWidth", typeof(double)));
            DtData.Columns.Add(new DataColumn("BThickness", typeof(double)));
            DtData.Columns.Add(new DataColumn("TotalQty", typeof(double)));
            DtData.Columns.Add(new DataColumn("PurchaseQty", typeof(double)));
            DtData.Columns.Add(new DataColumn("ActualDimension", typeof(String)));
            DtData.Columns.Add(new DataColumn("DrawingNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("FilePath", typeof(String)));
            DtData.Columns.Add(new DataColumn("Qty", typeof(double)));
            DtData.Columns.Add(new DataColumn("TotalRetQty", typeof(double)));

            cmbStand();
            cmbGrade();

        }
        private void LoadData(String EnquiryNo)
        {
            DisplayHeaderTable(EnquiryNo);
            DisplayDtTable(EnquiryNo);
            DisplayMatDtTable(EnquiryNo);
            DisplaySpecTable(EnquiryNo);
            DisplaySpecTableNew(EnquiryNo);
            DisplayUploadTable(EnquiryNo);
            DisplayEnquiryDetails();
            TbCtrlBom.SelectedTab = Add;
            SW.SWFormButtonStatus(this, "Update");
            Btnsubmit.Text = "&Update";
            Btnsubmit.Enabled = true;

        }
        private void LoadDataHeader(String EnquiryNo, String PartNo)
        {
            int CurrentRow = ToolBomEdit.Row;
            DataTable dt = new DataTable();
            dt = BL.EnquiryBomSelect("SelectFeasibiltyHD", PartNo, EnquiryNo, "", "", "");
            if (dt.Rows.Count > 0)
            {
                TxtWoNo.Text = EnquiryNo.ToString();
                TxtLocCode.Text = dt.Rows[0]["Location"].ToString();
                TxtLocName.Text = SW.SWGet_Name("LocationName", "tbl_location", "LocationCode", dt.Rows[0]["Location"].ToString());
                TxtWoDate.Text = (Convert.ToDateTime(dt.Rows[0]["EnquiryDate"]).ToString("dd/MM/yyyy"));
                TxtItemCode.Text = dt.Rows[0]["PartNo"].ToString();
                TxtItemName.Text = SW.SWGet_Name("ItemName", "tbl_ItemHd", "ItemCode", dt.Rows[0]["PartNo"].ToString());
                TxtQuantity.Text = dt.Rows[0]["Quantity"].ToString();
                TxtBusinessvertical.Text = dt.Rows[0]["BusinessVertical"].ToString();
                textBox1.Text = dt.Rows[0]["BusinessVertical"].ToString();
                ChkRev.Visible = true;
            }
            DataTable Dtnew = new DataTable();
              Dtnew = BL.EnquiryBomSelect("ViewAll", "", TxtWoNo.Text, TxtItemCode.Text, "", "");
            int row = Dtnew.Rows.Count;
            if (row > 0)
            {
                DtData7 = Dtnew.Copy();

                SW.SWRowHeaderNocomp(FlexDwgExcel);
            }
            
        }

        private void cmbStand()
        {
            DataTable dt1 = null;
            dt1 = BL.StandardMaster("", "", SWOT_MFG.MdlAuto.StrUserName, "", "Select", "");

            cmbStandard.Items.Clear();
            if (dt1.Rows.Count > 0)
            {
                for (int j = 0; j < dt1.Rows.Count; j++)
                {
                    cmbStandard.Items.Add(dt1.Rows[j]["StandardCode"].ToString());
                }
            }

        }

        private void cmbGrade()
        {
            DataTable dt1 = null;
            dt1 = BL.StandardMaster("", "", SWOT_MFG.MdlAuto.StrUserName, "", "SelectGradeLoad", "");

            CmpGrade.Items.Clear();
            if (dt1.Rows.Count > 0)
            {
                for (int j = 0; j < dt1.Rows.Count; j++)
                {
                    CmpGrade.Items.Add(dt1.Rows[j]["GradeName"].ToString());
                }
            }

        }
        private void BtnProcess_Click(object sender, EventArgs e)
        {

        }
        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "LOCATION":
                    SW.SWComSearch("EnquiryBomCallSearch", "LOCATION", "LOCATION", "", "", "", "", "", "", "", "", "");
                    break;
                case "WorkOrderNo":
                    SW.SWComSearch("EnquiryBomCallSearch", "WorkOrderNo", "WorkOrderNo", TxtLocCode.Text, "", "", "", "", "", "", "", "");
                    break;
                case "TempCode":
                    SW.SWComSearch("EnquiryBomCallSearch", "TempCode", "TempCode", "", "", "", "", "", "", "", "", "");
                    break;
                case "ToolLOCATION":
                    SW.SWComSearch("EnquiryBomCallSearch", "ToolLOCATION", "ToolLOCATION", "", "", "", "", "", "", "", "", "");
                    break;
                case "ToolWorkOrderNo":
                    SW.SWComSearch("EnquiryBomCallSearch", "ToolWorkOrderNo", "ToolWorkOrderNo", "", "", "", "", "", "", "", "", "");
                    break;
                case "EnqItem":
                    SW.SWComSearch("EnquiryBomCallSearch", "EnqItem", "EnqItem", TxtWoNo.Text, "", "", "", "", "", "", "", "");
                    break;
                    
                case "Item":
                    SW.SWComSearch("EnquiryBomCallSearch", "Item", "Item", "", "", "", "", "", "", "", "", "");
                    break;
                case "Material":
                    SW.SWComSearch("EnquiryBomCallSearch", "Material", "Material", "", "", "", "", "", "", "", "", "");
                    break;
                case "Catogery":
                    SW.SWComSearch("EnquiryBomCallSearch", "Catogery", "Catogery", "", "", "", "", "", "", "", "", "");
                    break;
                    

            }
        }
        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {

            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {

                case "LOCATION":
                    TxtLocCode.Text = FrmViewNew.listvar;
                    TxtLocName.Text = FrmViewNew.ListSubVar;
                    break;
                case "WorkOrderNo":
                    TxtWoNo.Text = FrmViewNew.listvar;
                    TxtWoDate.Text = Convert.ToDateTime(FrmViewNew.ListSubVar).ToString("dd/MM/yyyy");
                
                        textBox1.Text = SW.SWGet_Name("BusinessVertical", "Tbl_EnquiryHd", "EnquiryNo", FrmViewNew.listvar);
                        TxtBusinessvertical.Text = SW.SWGet_Name("BusinessVerticalCode", "Tbl_businessVertical", "BusinessVerticalName", textBox1.Text);
                       

                    //TxtItemCode.Text = FrmViewNew.ListSubVar1;
                    //TxtItemName.Text = FrmViewNew.ListSubVar2;
                    //TxtQuantity.Text = FrmViewNew.ListSubVar3;
                    //TxtTmpCode.Clear();
                    //TxtTmpName.Clear();
                    //FlxToolBOM.Rows.Count = 1;
                    //FlxToolBOM.Rows.Count = 2;
                    break;
                case "Catogery":
                    TxtBusinessvertical.Text = FrmViewNew.ListSubVar;
                    textBox1.Text = FrmViewNew.listvar;
                  
                    break;
                case "EnqItem":
                     TxtItemCode.Text = FrmViewNew.listvar;
                    TxtItemName.Text = FrmViewNew.ListSubVar;
                    TxtQuantity.Text = FrmViewNew.ListSubVar1;
                    DisplayEnquiryDetails();



                      //TxtTmpCode.Clear();
                    //TxtTmpName.Clear();
                    //FlxToolBOM.Rows.Count = 1;
                    //FlxToolBOM.Rows.Count = 2;
                    break;
                case "TempCode":
                    TxtTmpCode.Text = FrmViewNew.listvar;
                    TxtTmpName.Text = FrmViewNew.ListSubVar;
                    FlxToolBOM.Rows.Count = 1;
                    FlxToolBOM.Rows.Count = 2;
                    break;
                case "ToolLOCATION":
                    TxtSLoc.Text = FrmViewNew.listvar;
                    TxtsLocName.Text = FrmViewNew.ListSubVar;
                    break;
                case "ToolWorkOrderNo":
                    TxtSWoNo.Text = FrmViewNew.listvar;
                    break;
                case "Material":
                    int CurrentRow = FlxMat.Rows.Count;
                    if ((FlxMat.Row + 1) == CurrentRow)
                    {
                        CurrentRow = FlxMat.Rows.Count;
                        String Itemcode = FrmViewNew.listvar;
                        FlxMat[CurrentRow - 1, 1] = FrmViewNew.listvar;
                        FlxMat[CurrentRow - 1, 2] = FrmViewNew.ListSubVar;
                        DataTable Dt = new DataTable();
                        Dt = BL.EnquiryBomSelect("ItemDet", "", "", "", "", FrmViewNew.listvar);
                        if (Dt.Rows.Count > 0)
                        {
                            FlxMat[CurrentRow - 1, 3] = Dt.Rows[0]["ItemShape"].ToString();
                            FlxMat[CurrentRow - 1, 4] = Dt.Rows[0]["StandardName"].ToString();
                            FlxMat[CurrentRow - 1, 5] = Dt.Rows[0]["GradeName"].ToString();
                            FlxMat[CurrentRow - 1, 8] = Dt.Rows[0]["Length"].ToString();
                            FlxMat[CurrentRow - 1, 9] = Dt.Rows[0]["Width"].ToString();
                            FlxMat[CurrentRow - 1, 10] = Dt.Rows[0]["Thicness"].ToString();
                        }
                        FlxMat.Cols[6].Selected = true;
                        FlxMat.Cols[6].AllowEditing = true;
                    }
                    else
                    {

                        CurrentRow = FlxMat.Rows.Count;
                        String Itemcode = FrmViewNew.listvar;
                        FlxMat[CurrentRow , 1] = FrmViewNew.listvar;
                        FlxMat[CurrentRow , 2] = FrmViewNew.ListSubVar;
                        DataTable Dt = new DataTable();
                        Dt = BL.EnquiryBomSelect("ItemDet", "", "", "", "", FrmViewNew.listvar);
                        if (Dt.Rows.Count > 0)
                        {
                            FlxMat[CurrentRow , 3] = Dt.Rows[0]["ItemShape"].ToString();
                            FlxMat[CurrentRow , 4] = Dt.Rows[0]["StandardName"].ToString();
                            FlxMat[CurrentRow , 5] = Dt.Rows[0]["GradeName"].ToString();
                            FlxMat[CurrentRow , 8] = Dt.Rows[0]["Length"].ToString();
                            FlxMat[CurrentRow , 9] = Dt.Rows[0]["Width"].ToString();
                            FlxMat[CurrentRow , 10] = Dt.Rows[0]["Thicness"].ToString();
                        }
                        FlxMat.Cols[6].Selected = true;
                        FlxMat.Cols[6].AllowEditing = true;


                    }
                        break;
                case "Item":
                        int RowCount = FlxToolBOM.Rows.Count;
                        if ((FlxToolBOM.Row + 1) == RowCount)
                        {
                            if (SW.SWFlexGridCheckReapted(FlxToolBOM, FrmViewNew.listvar, 1))
                            {
                                RowCount = FlxToolBOM.Rows.Count;
                                FlxToolBOM[RowCount - 1, 2] = FrmViewNew.listvar;
                                FlxToolBOM[RowCount - 1, 3] = FrmViewNew.ListSubVar;
                                FlxToolBOM[RowCount - 1, 4] = FrmViewNew.ListSubVar2;
                                //int selectedRow = FlxToolBOM.Row;
                                ////DataTable dt = BL.selectNPDFR("ViewAll", TxtPartNo.Text, TxtAEnquiryNo.Text, TxtCustomerCode.Text,"");
                                DataTable dt = BL.EnquiryBomSelect("ViewITEMAll", "", Convert.ToString(FrmViewNew.listvar), TxtItemCode.Text, "", "");
                                int row = dt.Rows.Count;
                                if (row > 0)
                                {
                                    FlxToolBOM[RowCount - 1, 19] = dt.Rows[0]["DocNo"].ToString();
                                    FlxToolBOM[RowCount - 1, 22] = dt.Rows[0]["DocUpload"].ToString();
                                }
                                if (Convert.ToString(FlxToolBOM[RowCount - 1, 1]) == "BoughtOut")
                                {
                                    DataTable Dt = new DataTable();
                                    Dt = BL.EnquiryBomSelect("ItemDet", "", "", "", "", FrmViewNew.listvar);
                                    if (Dt.Rows.Count > 0)
                                    {
                                        FlxToolBOM[RowCount - 1, 7] = Dt.Rows[0]["ItemShape"].ToString();
                                        FlxToolBOM[RowCount - 1, 8] = Dt.Rows[0]["StandardName"].ToString();
                                        FlxToolBOM[RowCount - 1, 9] = Dt.Rows[0]["GradeName"].ToString();
                                        FlxToolBOM[RowCount - 1, 12] = Dt.Rows[0]["Length"].ToString();
                                        FlxToolBOM[RowCount - 1, 13] = Dt.Rows[0]["Width"].ToString();
                                        FlxToolBOM[RowCount - 1, 14] = Dt.Rows[0]["Thicness"].ToString();
                                    }
                                }
                                FlxToolBOM.Cols[10].Selected = true;
                                FlxToolBOM.Cols[10].AllowEditing = true;
                            }
                            else
                            {
                                MessageBox.Show("Item Code Already Exists", SW.strCompanyName);
                            }
                          
                        }
                        else
                        {
                            if (SW.SWFlexGridCheckReapted(FlxToolBOM, FrmViewNew.listvar, 1))
                            {
                                RowCount = FlxToolBOM.Rows.Count;
                                FlxToolBOM[RowCount, 2] = FrmViewNew.listvar;
                                FlxToolBOM[RowCount, 3] = FrmViewNew.ListSubVar;
                                FlxToolBOM[RowCount, 4] = FrmViewNew.ListSubVar2;
                                DataTable dt = BL.EnquiryBomSelect("ViewITEMAll", "", Convert.ToString(FrmViewNew.listvar), TxtItemCode.Text, "", "");
                                int row = dt.Rows.Count;
                                if (row > 0)
                                {
                                    FlxToolBOM[RowCount, 19] = dt.Rows[0]["DocNo"].ToString();
                                    FlxToolBOM[RowCount, 22] = dt.Rows[0]["DocUpload"].ToString();
                                }
                                if (Convert.ToString(FlxToolBOM[RowCount - 1, 1]) == "BoughtOut")
                                {
                                    DataTable Dt = new DataTable();
                                    Dt = BL.EnquiryBomSelect("ItemDet", "", "", "", "", FrmViewNew.listvar);
                                    if (Dt.Rows.Count > 0)
                                    {
                                        FlxToolBOM[RowCount , 7] = Dt.Rows[0]["ItemShape"].ToString();
                                        FlxToolBOM[RowCount , 8] = Dt.Rows[0]["StandardName"].ToString();
                                        FlxToolBOM[RowCount , 9] = Dt.Rows[0]["GradeName"].ToString();
                                        FlxToolBOM[RowCount , 12] = Dt.Rows[0]["Length"].ToString();
                                        FlxToolBOM[RowCount , 13] = Dt.Rows[0]["Width"].ToString();
                                        FlxToolBOM[RowCount , 14] = Dt.Rows[0]["Thicness"].ToString();
                                    }
                                }
                                FlxToolBOM.Cols[10].Selected = true;
                                FlxToolBOM.Cols[10].AllowEditing = true;
                            }
                            else
                            {
                                MessageBox.Show("Item Code Already Exists", SW.strCompanyName);
                            }
                           // DisplayItemMasterDetails();
                        }

                        break;
            }

        }

        private void TxtLocCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("LOCATION");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "EnquiryBOM");
            FrmV.ShowDialog(this);
        }

        private void TxtLocCode_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("LOCATION");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "EnquiryBOM");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }

        }
        

        private void TxtLocCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("LOCATION");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "EnquiryBOM");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

        private void TxtLocCode_Enter(object sender, EventArgs e)
        {
            LblLocHlp.Visible = true;
        }

        private void TxtLocCode_Leave(object sender, EventArgs e)
        {
            LblLocHlp.Visible = false;
        }

        private void TxtWoNo_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("WorkOrderNo");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "EnquiryBOM");
            FrmV.ShowDialog(this);
        }

        private void TxtWoNo_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("WorkOrderNo");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "EnquiryBOM");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtWoNo_KeyPress(object sender, KeyPressEventArgs e)
        {

            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("WorkOrderNo");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "EnquiryBOM");
                FrmV.ShowDialog(this);

                e.Handled = true;
            }
        }

        private void TxtWoNo_Enter(object sender, EventArgs e)
        {
            LblWHlp.Visible = true;
        }

        private void TxtWoNo_Leave(object sender, EventArgs e)
        {
            LblWHlp.Visible = false;
        }

        private void TxtTmpCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("TempCode");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "EnquiryBOM");
            FrmV.ShowDialog(this);
        }

        private void TxtTmpCode_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("TempCode");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "EnquiryBOM");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtTmpCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("TempCode");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "EnquiryBOM");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }
        public void DisplayHeaderTable(string PoNo)
        {
            int CurrentRow = ToolBomEdit.Row;
            DataTable dt = new DataTable();
            dt = BL.EnquiryBomSelect("SelectHD", "", PoNo, "", "", "");
            if (dt.Rows.Count > 0)
            {
                TxtWoNo.Text = PoNo.ToString();
                TxtLocCode.Text = dt.Rows[0]["Location"].ToString();
                TxtLocName.Text = SW.SWGet_Name("LocationName", "tbl_location", "LocationCode", dt.Rows[0]["Location"].ToString());
                TxtWoDate.Text = (Convert.ToDateTime(dt.Rows[0]["InternalWoDate"]).ToString("dd/MM/yyyy"));
                if (Convert.ToString(dt.Rows[0]["ChkTemp"].ToString()) == "1")
                {
                    ChkTmplate.Checked = true;
                }
                else
                {
                    ChkTmplate.Checked = false;
                }
                TxtTmpCode.Text = dt.Rows[0]["TempCode"].ToString();
                TxtTmpName.Text = SW.SWGet_Name("ItemName", "tbl_ItemHd", "ItemCode", dt.Rows[0]["TempCode"].ToString());
                TxtItemCode.Text = dt.Rows[0]["InternalItemCode"].ToString();
                TxtItemName.Text = SW.SWGet_Name("ItemName", "tbl_ItemHd", "ItemCode", dt.Rows[0]["InternalItemCode"].ToString());
                TxtQuantity.Text = dt.Rows[0]["Quantity"].ToString();
                TxtBusinessvertical.Text = dt.Rows[0]["Catogery"].ToString();
                textBox1.Text = dt.Rows[0]["CatogeryName"].ToString();
                ChkRev.Visible = true;
            }
        }

        public void DisplayDtTable(string PoNo)
        {
            int CurrentRow = ToolBomEdit.Row;
            FlxToolBOM.Rows.Count = 1;
            DataTable dt = new DataTable();
            dt = BL.EnquiryBomSelect("SelectDT", "", PoNo, "", "", "");
            if (dt.Rows.Count > 0)  
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    FlxToolBOM.Rows.Add();
                    FlxToolBOM[i + 1, 1] = dt.Rows[i]["CategoryCode"].ToString();
                    FlxToolBOM[i + 1, 2] = dt.Rows[i]["ItemCode"].ToString();
                    FlxToolBOM[i + 1, 3] = dt.Rows[i]["ItemName"].ToString();
                    FlxToolBOM[i + 1, 4] = dt.Rows[i]["CustomerPartNo"].ToString();
                    FlxToolBOM[i + 1, 5] = dt.Rows[i]["Qty"].ToString();
                    FlxToolBOM[i + 1, 10] = dt.Rows[i]["TotalQty"].ToString();
                    //FlxToolBOM[i + 1, 6] = dt.Rows[i]["MaterialName"].ToString();
                    //FlxToolBOM[i + 1, 7] = dt.Rows[i]["MaterialShape"].ToString();
                    //FlxToolBOM[i + 1, 8] = dt.Rows[i]["Standard"].ToString();
                    //FlxToolBOM[i + 1, 9] = dt.Rows[i]["Grade"].ToString();
                    //if (Convert.ToString(dt.Rows[i]["QtyinNos"].ToString()) != "")
                    //{
                    //    FlxToolBOM[i + 1, 10] = Convert.ToDouble(dt.Rows[i]["QtyinNos"].ToString());
                    //}
                    //else
                    //{
                    //    FlxToolBOM[i + 1, 10] = "0.00";
                    //}
                    //if (Convert.ToString(dt.Rows[i]["QtyinWeight"]) != "")
                    //{
                    //    FlxToolBOM[i + 1, 11] = Convert.ToDouble(dt.Rows[i]["QtyinWeight"].ToString());
                    //}
                    //else
                    //{
                    //    FlxToolBOM[i + 1, 11] = "0.00";
                    //}
                    //if (Convert.ToString(dt.Rows[i]["BLength"].ToString()) != "")
                    //{
                    //    FlxToolBOM[i + 1, 12] = Convert.ToDouble(dt.Rows[i]["BLength"].ToString());
                    //}
                    //else
                    //{
                    //    FlxToolBOM[i + 1, 12] = "0.00";
                    //}
                    //if (Convert.ToString(dt.Rows[i]["BWidth"].ToString()) != "")
                    //{
                    //    FlxToolBOM[i + 1, 13] = Convert.ToDouble(dt.Rows[i]["BWidth"].ToString());
                    //}
                    //else
                    //{
                    //    FlxToolBOM[i + 1, 13] = "0.00";
                    //}
                    //if (Convert.ToString(dt.Rows[i]["BThickness"].ToString()) != "")
                    //{
                    //    FlxToolBOM[i + 1, 14] = Convert.ToDouble(dt.Rows[i]["BThickness"].ToString());
                    //}
                    //else
                    //{
                    //    FlxToolBOM[i + 1, 14] = "0.00";
                    //}
                    //if (Convert.ToString(dt.Rows[i]["TotalQty"].ToString()) != "")
                    //{
                    //    FlxToolBOM[i + 1, 15] = Convert.ToDouble(dt.Rows[i]["TotalQty"].ToString());
                    //}
                    //else
                    //{
                    //    FlxToolBOM[i + 1, 15] = "0.00";
                    //}
                    //DataTable dt1 = new DataTable();
                    //if (Convert.ToString(dt.Rows[i]["CategoryCode"]) != "BoughtOut")
                    //{

                    //    dt1 = BL.EnquiryBomSelect("SelectPurchase", "", PoNo, "", "", Convert.ToString(dt.Rows[i]["MaterialCode"].ToString()));
                    //}
                    //else
                    //{
                    //    dt1 = BL.EnquiryBomSelect("SelectPurchase", "", PoNo, "", "", Convert.ToString(dt.Rows[i]["ItemCode"].ToString()));
                    //}
                    //if (dt1.Rows.Count > 0)
                    //{

                    //    FlxToolBOM[i + 1, 16] = dt1.Rows[0]["OrdQty"].ToString();
                    //}
                    //else
                    //{
                    //    FlxToolBOM[i + 1, 16] = "0.00";
                    //}
                    //FlxToolBOM[i + 1, 17] = dt.Rows[i]["ActualDimension"].ToString();

                    FlxToolBOM[i + 1, 19] = dt.Rows[i]["DrawingNo"].ToString();

                    FlxToolBOM[i + 1, 22] = dt.Rows[i]["FilePath"].ToString();
                    ChkRev.Visible = true;
                }


                SW.SWRowHeaderNocomp(FlxToolBOM);
            }

        }

        private void TxtTmpCode_Enter(object sender, EventArgs e)
        {
            LblTmpHlp.Visible = true;
        }

        private void TxtTmpCode_Leave(object sender, EventArgs e)
        {
            LblTmpHlp.Visible = false;
        }

        private void ChkTmplate_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkTmplate.Checked == true)
            {
                GrpTmp.Visible = true;
            }
            else
            {
                GrpTmp.Visible = false;
            }
        }

        private void BtnProcess_Click_1(object sender, EventArgs e)
        {
            FlxToolBOM.Rows.Count = 1;
            DataTable dt = new DataTable();
            dt = BL.EnquiryBomSelect("SelectTemp", TxtLocCode.Text, TxtWoNo.Text, "", "", TxtTmpCode.Text);
            Double Qty = 0.00;
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    FlxToolBOM.Rows.Add();
                    FlxToolBOM[FlxToolBOM.Rows.Count - 1, 0] = dt.Rows[i]["RowNumber"].ToString();
                    FlxToolBOM[FlxToolBOM.Rows.Count - 1, 1] = dt.Rows[i]["CategoryCode"].ToString();
                    FlxToolBOM[FlxToolBOM.Rows.Count - 1, 2] = dt.Rows[i]["Itemcode"].ToString();
                    FlxToolBOM[FlxToolBOM.Rows.Count - 1, 3] = dt.Rows[i]["ItemName"].ToString();
                    FlxToolBOM[FlxToolBOM.Rows.Count - 1, 4] = dt.Rows[i]["CustomerPartNo"].ToString();
                    FlxToolBOM[FlxToolBOM.Rows.Count - 1, 5] = dt.Rows[i]["MaterialCode"].ToString();
                    FlxToolBOM[FlxToolBOM.Rows.Count - 1, 6] = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", dt.Rows[i]["MaterialCode"].ToString());
                    FlxToolBOM[FlxToolBOM.Rows.Count - 1, 7] = dt.Rows[i]["MaterialShape"].ToString();
                    FlxToolBOM[FlxToolBOM.Rows.Count - 1, 8] = dt.Rows[i]["Standard"].ToString();
                    FlxToolBOM[FlxToolBOM.Rows.Count - 1, 9] = dt.Rows[i]["Grade"].ToString();
                    FlxToolBOM[FlxToolBOM.Rows.Count - 1, 10] = dt.Rows[i]["QtyNos"].ToString();
                    FlxToolBOM[FlxToolBOM.Rows.Count - 1, 11] = dt.Rows[i]["Qtykgs"].ToString();
                    FlxToolBOM[FlxToolBOM.Rows.Count - 1, 12] = dt.Rows[i]["BLength"].ToString();
                    FlxToolBOM[FlxToolBOM.Rows.Count - 1, 13] = dt.Rows[i]["BWidth"].ToString();
                    FlxToolBOM[FlxToolBOM.Rows.Count - 1, 14] = dt.Rows[i]["Bthickness"].ToString();
                    if (dt.Rows[i]["QtyNos"].ToString() == "")
                    {
                        Qty = 0.00;
                    }
                    else
                    {
                        Qty = Convert.ToDouble(dt.Rows[i]["QtyNos"].ToString());
                    }
                    if (TxtQuantity.Text == "")
                    {
                        TxtQuantity.Text = "0.00";
                    }
                    FlxToolBOM[FlxToolBOM.Rows.Count - 1, 15] = (Qty * Convert.ToDouble(TxtQuantity.Text)).ToString("F2");
                }
            }

        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            StrAction = "Cancel";

            if (SW.SWCallSave(this, StrAction))
            {
                SW.SetFunctionalrights("Marketing", "Enquiry Bom");
                StrAction = "Cancel";
                SW.SWFormButtonStatus(this, StrAction);
                FlxToolBOM.Rows.Count = 1;
                FlxToolBOM.Rows.Count = 2;
                SW.SWCntrlsClear(this);
                Btnsubmit.Text = "&Submit";
                StrAction = "Save";
                TxtLocCode.Focus();
                ChkTmplate.Checked = false;
                ChkRev.Visible = false;
                ChkRev.Enabled = false;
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
            DataTable dt = new DataTable();
       
            string com = TxtWoNo.Text;
            string Item = TxtItemCode.Text;
            DataRow DRow = null;
            //DtData.Columns.Add(new DataColumn("InternalWoNo", typeof(string)));
            //DtData.Columns.Add(new DataColumn("FGItemCode", typeof(string)));
            //DtData.Columns.Add(new DataColumn("CategoryCode", typeof(string)));
            //DtData.Columns.Add(new DataColumn("ItemCode", typeof(string)));
            //DtData.Columns.Add(new DataColumn("ItemName", typeof(string)));
            //DtData.Columns.Add(new DataColumn("CustomerPartNo", typeof(string)));
            //DtData.Columns.Add(new DataColumn("MaterialCode", typeof(string)));
            //DtData.Columns.Add(new DataColumn("MaterialName", typeof(string)));
            //DtData.Columns.Add(new DataColumn("MaterialShape", typeof(string)));
            //DtData.Columns.Add(new DataColumn("Standard", typeof(String)));
            //DtData.Columns.Add(new DataColumn("Grade", typeof(String)));
            //DtData.Columns.Add(new DataColumn("QtyinNos", typeof(double)));
            //DtData.Columns.Add(new DataColumn("QtyinWeight", typeof(double)));
            //DtData.Columns.Add(new DataColumn("BLength", typeof(double)));
            //DtData.Columns.Add(new DataColumn("BWidth", typeof(double)));
            //DtData.Columns.Add(new DataColumn("BThickness", typeof(double)));
            //DtData.Columns.Add(new DataColumn("TotalQty", typeof(double)));
            //DtData.Columns.Add(new DataColumn("PurchaseQty", typeof(double)));
            //DtData.Columns.Add(new DataColumn("ActualDimension", typeof(String)));
            //DtData.Columns.Add(new DataColumn("DrawingNo", typeof(String)));
            //DtData.Columns.Add(new DataColumn("FilePath", typeof(String)));

            for (int i = 0; i < FlxToolBOM.Rows.Count - 1; i++)
            {
                if (Convert.ToString(FlxToolBOM[i + 1, 2]) == "")
                {
                    DRow = DtData.NewRow();
                    DRow["InternalWoNo"] = Convert.ToString(com);
                    DRow["FGItemCode"] = Convert.ToString(Item);
                    DRow["CategoryCode"] = Convert.ToString(FlxToolBOM[i + 1, 1]);
                    DRow["ItemCode"] = Convert.ToString(FlxToolBOM[i + 1, 2]);
                    DRow["ItemName"] = Convert.ToString(FlxToolBOM[i + 1, 3]);
                    DRow["CustomerPartNo"] = Convert.ToString(FlxToolBOM[i + 1, 4]);
                    //DRow["MaterialCode"] = Convert.ToString(FlxToolBOM[i + 1, 5]);
                    //DRow["MaterialName"] = Convert.ToString(FlxToolBOM[i + 1, 6]);
                    //DRow["MaterialShape"] = Convert.ToString(FlxToolBOM[i + 1, 7]);
                    //DRow["Standard"] = Convert.ToString(FlxToolBOM[i + 1, 8]);
                    //DRow["Grade"] = Convert.ToString(FlxToolBOM[i + 1, 9]);
                    //DRow["QtyinNos"] = Convert.ToDouble(FlxToolBOM[i + 1, 10]);
                    //DRow["QtyinWeight"] = Convert.ToDouble(FlxToolBOM[i + 1, 11]);
                    //DRow["BLength"] = Convert.ToDouble(FlxToolBOM[i + 1, 12]);
                    //DRow["BWidth"] = Convert.ToDouble(FlxToolBOM[i + 1, 13]);
                    //DRow["BThickness"] = Convert.ToDouble(FlxToolBOM[i + 1, 14]);
                    //DRow["TotalQty"] = Convert.ToDouble(FlxToolBOM[i + 1, 15]);
                    //DRow["PurchaseQty"] = Convert.ToDouble(FlxToolBOM[i + 1, 16]);
                    //DRow["ActualDimension"] = Convert.ToString(FlxToolBOM[i + 1, 17]);
                    //DRow["DrawingNo"] = Convert.ToString(FlxToolBOM[i + 1, 19]);
                    //DRow["FilePath"] = Convert.ToString(FlxToolBOM[i + 1, 22]);
                    DRow["TotalQty"] = Convert.ToDouble(FlxToolBOM[i + 1, 10]);
                    DRow["Qty"] = Convert.ToDouble(FlxToolBOM[i + 1, 5]);
                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;
                }
                else
                {
                    if (Convert.ToString(FlxToolBOM[i + 1, 1]) == "BoughtOut" || Convert.ToString(FlxToolBOM[i + 1, 1]) == "Customer")
                    {
                        DRow = DtData.NewRow();
                        DRow["InternalWoNo"] = Convert.ToString(com);
                        DRow["FGItemCode"] = Convert.ToString(Item);
                        DRow["CategoryCode"] = Convert.ToString(FlxToolBOM[i + 1, 1]);
                        DRow["ItemCode"] = Convert.ToString(FlxToolBOM[i + 1, 2]);
                        DRow["ItemName"] = Convert.ToString(FlxToolBOM[i + 1, 3]);
                        DRow["CustomerPartNo"] = Convert.ToString(FlxToolBOM[i + 1, 4]);
                        //DRow["MaterialCode"] = Convert.ToString(FlxToolBOM[i + 1, 5]);
                        //DRow["MaterialName"] = Convert.ToString(FlxToolBOM[i + 1, 6]);
                        //DRow["MaterialShape"] = Convert.ToString(FlxToolBOM[i + 1, 7]);
                        //DRow["Standard"] = Convert.ToString(FlxToolBOM[i + 1, 8]);
                        //DRow["Grade"] = Convert.ToString(FlxToolBOM[i + 1, 9]);
                        //DRow["QtyinNos"] = Convert.ToDouble(FlxToolBOM[i + 1, 10]);
                        //DRow["QtyinWeight"] = Convert.ToDouble(FlxToolBOM[i + 1, 11]);
                        //DRow["BLength"] = Convert.ToDouble(FlxToolBOM[i + 1, 12]);
                        //DRow["BWidth"] = Convert.ToDouble(FlxToolBOM[i + 1, 13]);
                        //DRow["BThickness"] = Convert.ToDouble(FlxToolBOM[i + 1, 14]);
                        //DRow["TotalQty"] = Convert.ToDouble(FlxToolBOM[i + 1, 15]);
                        //DRow["PurchaseQty"] = Convert.ToDouble(FlxToolBOM[i + 1, 16]);
                        //DRow["ActualDimension"] = Convert.ToString(FlxToolBOM[i + 1, 17]);
                        //DRow["DrawingNo"] = Convert.ToString(FlxToolBOM[i + 1, 19]);
                        //DRow["FilePath"] = Convert.ToString(FlxToolBOM[i + 1, 22]);
                        DRow["TotalQty"] = Convert.ToDouble(FlxToolBOM[i + 1, 10]);
                        DRow["Qty"] = Convert.ToDouble(FlxToolBOM[i + 1, 5]);
                        DtData.Rows.Add(DRow);
                        DtAllocate = DtData;
                    }
                }
            }

            for (int i = 1; i < FlxToolBOM.Rows.Count; i++)
            {

                foreach (DataRow dr in DtData.Rows) // search whole table
                {
                    if (Convert.ToString(dr["ItemCode"]) == Convert.ToString(FlxToolBOM[i, 2])) // if id==2
                    {
                        dr["DrawingNo"] = Convert.ToString(FlxToolBOM[i, 19]);
                        dr["FilePath"] = Convert.ToString(FlxToolBOM[i, 22]);//change the name
                        //break; break or not depending on you
                    }
                }

            }

            string Srevflag = "";
            if (ChkTmplate.Checked == true)
            {
                Srevflag = "1";
            }
            else
            {
                Srevflag = "0";
            }

            string SrevRev = "";
            if (ChkRev.Checked == true)
            {
                SrevRev = "1";
            }
            else
            {
                SrevRev = "0";
            }
            DtAllocate = DtData;
            DtAllocate7 = DtData7;
            DtAllocate4 = DtData4;
            DtAllocate5 = DtData5;
            dt = BL.EnquiryBom(TxtLocCode.Text, TxtWoNo.Text, TxtItemCode.Text, TxtWoDate.Text, Srevflag, TxtTmpCode.Text, SWOT_MFG.MdlAuto.StrUserName,
                SW.SWDateNow().ToString(), FlagType, DtAllocate, MdlAuto.SystemIP, MdlAuto.StrAccYearNew, TxtQuantity.Text, SrevRev,
                txtCustRev.Text, txtRevDt.Text, TxtRevReason.Text, DtAllocate7, DtAllocate4, TxtBusinessvertical.Text, textBox1.Text, DtAllocate5);
            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("BOM Enquiry" + " " + com + " " + "" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                ChkTmplate.Checked = false;
                SW.SetFunctionalrights("Marketing", "Enquiry Bom");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FlxToolBOM.Rows.Count = 1;
                FlxToolBOM.Rows.Count = 2;
                LblAttachment.Visible = false;
                TxtTmpCode.Clear();
                DtData7.Rows.Clear();
                DtData4.Rows.Clear();
                DtData5.Rows.Clear();
                DtData.Rows.Clear();
                TxtTmpName.Clear();
            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
        }

        private void Btnsubmit_Click(object sender, EventArgs e)
        {
              try
            {
                Subtotal();
                if (Btnsubmit.Text == "&Submit")
                {
                    StrAction = "Save";
                }
                else
                {
                    StrAction = "Update";
                    if (ChkRev.Checked == false)
                    {
                        MessageBox.Show("Please click Revision", SW.strCompanyName);
                        return;
                    }
                       
                    if (ChkRev.Checked == true && TxtRevReason.Text == "")
                    {
                        MessageBox.Show("Revision Reason Should Be Must", SW.strCompanyName);
                        TxtRevReason.Focus();
                        return;
                    }
                }
                if (ChkRev.Checked == true && TxtRevReason.Text == "")
                {
                    MessageBox.Show("Revision Reason Should Be Must", SW.strCompanyName);
                    TxtRevReason.Focus();
                    return;
                }
                if (ChkTmplate.Checked == true)
                {
                    if (TxtTmpCode.Text == "")
                    {
                        MessageBox.Show("TemplateCode Should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                        TxtTmpCode.Focus();
                        return;
                    }
                }
                  ////SHARMI
                //for (int i = 1; i < FlxToolBOM.Rows.Count; i++)
                //{
                //    if (Convert.ToString(FlxToolBOM[i, 1]) == "Manfacturing" || Convert.ToString(FlxToolBOM[i, 1]) == "SubContractor")
                //    {
                //        var Results = from row in DtData.AsEnumerable()
                //                      where
                //                          ((row.Field<String>("ItemCode") == Convert.ToString(FlxToolBOM[i, 2])))
                //                      select row;
                //        DataTable DTVocuher = new DataTable();
                //        if (Results.Any())
                //        {
                //            DTVocuher = Results.CopyToDataTable();
                //        }
                //        if (DTVocuher.Rows.Count == 0)
                //        {
                //            MessageBox.Show("Material Details is Missing in Row=" + i, SW.strCompanyName);
                //            return;
                //        }
                //    }

                //}

                if (SW.ValidateForm(this))
                {
                    if (SW.SWFlxGridValidate(FlxToolBOM))
                    {
                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            ChangeRecord(StrAction);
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
        private void FillInnerGridSpec(DataTable DataTab, String st)
        {
            int CurrentRow = FlxToolBOM.Row;
            String str = null;
            str = DataTab.ToString();
            if (st == "DtData4")
            {
                FlexSpecification.Rows.Count = 1;
                //String Category = Convert.ToString(FlxToolBOM[CurrentRow, 6]);
                int inti = 0;
                int intj = 0;
                intj = DataTab.Rows.Count;
                int intr = 0;
                intr = 0;

                bool fill = false;
                for (inti = 0; inti <= intj - 1; inti++)
                {
                    if ((DtData4.Rows[inti]["PartNo"].ToString() == (Convert.ToString(FlxToolBOM[CurrentRow, 2])))
                       )
                    {
                        FlexSpecification.Rows.Count += 1;
                        FlexSpecification[FlexSpecification.Rows.Count - 1, 1] = DataTab.Rows[inti]["Specification"].ToString();
                        FlexSpecification[FlexSpecification.Rows.Count - 1, 2] = DataTab.Rows[inti]["Value"].ToString();
                        fill = true;
                        intr += 1;
                    }
                    SW.SWRowHeaderNocomp(FlexSpecification);
                }
                if (fill == false)
                {
                    DataTable dt = BL.EnquiryBomSelect("SelectSpecDefault", "", "", "", "", "");
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {
                            FlexSpecification.Rows.Count += 1;
                            FlexSpecification[FlexSpecification.Rows.Count - 1, 1] = dt.Rows[i]["Description"].ToString();
                        }
                    }
                    SW.SWRowHeaderNocomp(FlexSpecification);
                    if (FlexSpecification.Rows.Count == 1)
                    {
                        FlexSpecification.Rows.Count = 1;
                        FlexSpecification.Rows.Count = 2;
                    }
                }
            }
             

        }
        private void FillInnerGridSpecNew(DataTable DataTab, String st)
        {
            int CurrentRow = FlxMat.Row;
            String str = null;
            str = DataTab.ToString();
            if (st == "DtData5")
            {
                GrdparaDetails.Rows.Count = 1;
                String Category = Convert.ToString(FlxMat[CurrentRow, 1]);
                int inti = 0;
                int intj = 0;
                intj = DataTab.Rows.Count;
                int intr = 0;
                intr = 0;
                bool fill = false;
                for (inti = 0; inti <= intj - 1; inti++)

                {
                    if ((DtData5.Rows[inti]["PartNo"].ToString() == (TxtMatItemcode.Text)) & DtData5.Rows[inti]["MaterialCode"].ToString()==Category)
                       
                    {
                        GrdparaDetails.Rows.Count += 1;
                        GrdparaDetails[GrdparaDetails.Rows.Count - 1, 1] = DataTab.Rows[inti]["Specification"].ToString();
                        GrdparaDetails[GrdparaDetails.Rows.Count - 1, 2] = DataTab.Rows[inti]["Value"].ToString();
                        cmbStandard.Text = DataTab.Rows[inti]["Standard"].ToString();
                        CmpGrade.Text = DataTab.Rows[inti]["Grade"].ToString();
                        fill = true;
                        intr += 1;
                    }
                    SW.SWRowHeaderNocomp(GrdparaDetails);
                }
                if (fill == false)
                {
                     Category = Convert.ToString(FlxMat[CurrentRow, 3]);
                    DataTable dt = BL.EnquiryBomSelect("SelectSpecfication", Category, "", "", "", "");
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {
                            GrdparaDetails.Rows.Count += 1;
                            GrdparaDetails[GrdparaDetails.Rows.Count - 1, 1] = dt.Rows[i]["Description"].ToString();
                            //FlexSpecification[i + 1, 2] = dt.Rows[i]["TermsId"].ToString();
                        }

                        SW.SWRowHeaderNocomp(GrdparaDetails);
                    }
                    if (GrdparaDetails.Rows.Count == 1)
                    {
                        GrdparaDetails.Rows.Count = 1;
                        GrdparaDetails.Rows.Count = 2;
                    }
                }
            }


        }
        private void FillMaterial(DataTable DataTab, String st)
        {
            int CurrentRow = FlxToolBOM.Row;
            String str = null;
            str = DataTab.ToString();
            if (st == "DtData")
            {
                FlxMat.Rows.Count = 1;
                int inti = 0;
                int intj = 0;
                intj = DataTab.Rows.Count;
                int intr = 0;
                intr = 0;

                bool fill = false;
                for (inti = 0; inti <= intj - 1; inti++)
                {
                    if ((DtData.Rows[inti]["ItemCode"].ToString() == (Convert.ToString(FlxToolBOM[CurrentRow, 2])))
                       )
                    {
                        FlxMat.Rows.Count += 1;
                        FlxMat[FlxMat.Rows.Count - 1, 1] = Convert.ToString(DataTab.Rows[inti]["MaterialCode"]);
                        FlxMat[FlxMat.Rows.Count - 1, 2] = Convert.ToString(DataTab.Rows[inti]["MaterialName"]);
                        FlxMat[FlxMat.Rows.Count - 1, 3] = Convert.ToString(DataTab.Rows[inti]["MaterialShape"]);
                        FlxMat[FlxMat.Rows.Count - 1, 4] = Convert.ToString(DataTab.Rows[inti]["Standard"]);
                        FlxMat[FlxMat.Rows.Count - 1, 5] = Convert.ToString(DataTab.Rows[inti]["Grade"]);
                        FlxMat[FlxMat.Rows.Count - 1, 6] = Convert.ToString(DataTab.Rows[inti]["QtyinNos"]);
                        FlxMat[FlxMat.Rows.Count - 1, 7] = Convert.ToString(DataTab.Rows[inti]["QtyinWeight"]);
                        FlxMat[FlxMat.Rows.Count - 1, 8] = Convert.ToString(DataTab.Rows[inti]["BLength"]);
                        FlxMat[FlxMat.Rows.Count - 1, 9] = Convert.ToString(DataTab.Rows[inti]["BWidth"]);
                        FlxMat[FlxMat.Rows.Count - 1, 10] = Convert.ToString(DataTab.Rows[inti]["BThickness"]);

                        FlxMat[FlxMat.Rows.Count - 1, 11] = Convert.ToString(DataTab.Rows[inti]["TotalRetQty"]);
                        //FlxMat[FlxMat.Rows.Count - 1, 12] = Convert.ToString(DataTab.Rows[inti]["PurchaseQty"]);

                        DataTable dt1 = new DataTable();
                        if (Convert.ToString(FlxToolBOM[CurrentRow, 1]) != "BoughtOut")
                        {

                            dt1 = BL.EnquiryBomSelect("SelectPurchase", "", TxtWoNo.Text, "", "", Convert.ToString(DataTab.Rows[inti]["MaterialCode"]));
                        }
                        else
                        {
                            dt1 = BL.EnquiryBomSelect("SelectPurchase", "", TxtWoNo.Text, "", "", Convert.ToString(DataTab.Rows[inti]["ItemCode"].ToString()));
                        }
                        if (dt1.Rows.Count > 0)
                        {

                            FlxMat[FlxMat.Rows.Count - 1, 12] = dt1.Rows[0]["OrdQty"].ToString();
                        }
                        else
                        {
                            FlxMat[FlxMat.Rows.Count - 1, 12] = "0.00";
                        }

                        FlxMat[FlxMat.Rows.Count - 1, 13] = Convert.ToString(DataTab.Rows[inti]["ActualDimension"]);
                        fill = true;
                        intr += 1;
                    }
                    SW.SWRowHeaderNocomp(FlxMat);
                }
            }


        }
        private void FlxToolBOM_Click(object sender, EventArgs e)
        {
            int selectedRow = FlxToolBOM.Row;
            if (FlxToolBOM.ColSel == 20)
            {

                //if (Convert.ToString(FlexDwgExcel[selectedRow, 1]) != "")
                //{
                DialogResult result = openFileDialog1.ShowDialog(); // Show the dialog.
                if (result == DialogResult.OK) // Test result.
                {
                    string file = openFileDialog1.FileName;
                    String filename = DialogResult.ToString();
                    FlxToolBOM[selectedRow, 22] = file;
                    FileExtension = System.IO.Path.GetExtension(Convert.ToString(FlxToolBOM[selectedRow, 22]));
                    String path1 = Convert.ToString(FlxToolBOM[selectedRow, 22]);
                    string item1 = TxtWoNo.Text + "/" +Convert.ToString(FlxToolBOM[selectedRow, 2]);
                    FileCopy1(path1, item1);

                    FlxToolBOM[selectedRow, 22] = UplodeFile1;

                }
                //}
            }


            else if (FlxToolBOM.ColSel == 21)
            {

                //if (Convert.ToString(FlexDwgExcel[selectedRow, 1]) != "")
                //{

                if (Convert.ToString(FlxToolBOM[selectedRow, 22]) != "")
                {

                    DataSet DS = new DataSet();
                    DS = BL.Salessettingscreen("Selecthd", "");
                    int row = DS.Tables[0].Rows.Count;
                    if (row > 0)
                    {
                        if (Convert.ToString(DS.Tables[0].Rows[0]["AttchDoc"]) == "1")
                        {
                            string PAth = Convert.ToString(FlxToolBOM[selectedRow, 22]);
                            string targetURL = "http:" + PAth;
                            System.Diagnostics.Process.Start(targetURL);
                        }
                        else
                        {
                            System.Diagnostics.Process.Start(Convert.ToString(FlxToolBOM[selectedRow, 22]));
                        }
                    }
                    else
                    {
                        System.Diagnostics.Process.Start(Convert.ToString(FlxToolBOM[selectedRow, 22]));
                    }
                    
                }
                //   }
                //}

            }
            if (FlxToolBOM.ColSel == 18)
            {

                TxtPartCode1.Text = Convert.ToString(Convert.ToString(FlxToolBOM[selectedRow, 2]));
                TxtCategory.Text = Convert.ToString(Convert.ToString(FlxToolBOM[selectedRow, 3])); 

                PnlSpecification.Visible = true;
                PnlSpecification.BringToFront();
                FlexSpecification.Rows.Count = 1;
                if (DtData4.Rows.Count >= 1)
                {
                    FillInnerGridSpec(DtData4, "DtData4");
                    if (FlexSpecification.Rows.Count == 1)
                    {
                        FlexSpecification.Rows.Count = 1;
                        FlexSpecification.Rows.Count = 2;
                    }
                }
                else
                {
                    DataTable dt = BL.EnquiryBomSelect("SelectSpecDefault", "", "", "", "", "");
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {
                            FlexSpecification.Rows.Count += 1;
                            FlexSpecification[FlexSpecification.Rows.Count - 1, 1] = dt.Rows[i]["Description"].ToString();
                        }
                    }
                    SW.SWRowHeaderNocomp(FlexSpecification);
                    if (FlexSpecification.Rows.Count == 1)
                    {
                        FlexSpecification.Rows.Count = 1;
                        FlexSpecification.Rows.Count = 2;
                    }
                }
            }
            if (FlxToolBOM.ColSel == 11)
            { 
                int SelectedRow=FlxToolBOM.Row;
                //if (Convert.ToString(FlxToolBOM[SelectedRow, 2]) != "")
                //{
                    TxtMatItemcode.Text = Convert.ToString(FlxToolBOM[SelectedRow, 2]);
                    TxtMatItemName.Text = Convert.ToString(FlxToolBOM[SelectedRow, 3]);
                    TxtMatSource.Text = Convert.ToString(FlxToolBOM[SelectedRow, 1]);
                    TxtDtQty.Text = Convert.ToString(FlxToolBOM[SelectedRow, 10]);
                    var Results = from row in DtData.AsEnumerable()
                                  where
                                      ((row.Field<String>("ItemCode") == TxtMatItemcode.Text))
                                  select row;
                    DataTable DTVocuher = new DataTable();
                    if (Results.Any())
                    {
                        DTVocuher = Results.CopyToDataTable();
                    }

                    if (DTVocuher.Rows.Count > 0)
                    {
                        FillMaterial(DtData, "DtData");
                    }
                    else
                    {
                        FlxMat.Rows.Count = 1;
                        FlxMat.Rows.Count = 2;
                    }


                    PnlMaterial.Visible = true;
                    PnlMaterial.BringToFront();
                //}


            }
            if (FlxToolBOM.ColSel == 23)
            {
                int CurrentRow = FlxToolBOM.RowSel;
                TxtSub.Text = SW.SWGet_Name("Subgroup", "tbl_itemhd", "Itemcode", Convert.ToString(FlxToolBOM[selectedRow, 2]));
                //String S = TxtSub.Text + "0001A";
                PnlLen.BringToFront();
                PnlLen.Visible = true;


                //if (StrAction == "Save")
                //{
                //if (!string.IsNullOrEmpty(Convert.ToString(FlxToolBOM[CurrentRow, 7])))
                //{
                    String Category = Convert.ToString(FlxToolBOM[CurrentRow, 7]);

                    if (DtData5.Rows.Count >= 1)
                    {
                        FillInnerGridSpecNew(DtData5, "DtData5");
                      
                    }
                    else
                    {
                        DataTable dt = BL.EnquiryBomSelect("SelectSpecfication", Category, "", "", "", "");
                        if (dt.Rows.Count > 0)
                        {
                            for (int i = 0; i < dt.Rows.Count; i++)
                            {
                                GrdparaDetails.Rows.Add();
                                GrdparaDetails[i + 1, 1] = dt.Rows[i]["Description"].ToString();
                                //FlexSpecification[i + 1, 2] = dt.Rows[i]["TermsId"].ToString();
                            }

                            SW.SWRowHeaderNocomp(GrdparaDetails);
                        }
                        if (GrdparaDetails.Rows.Count == 1)
                        {
                            GrdparaDetails.Rows.Count = 1;
                            GrdparaDetails.Rows.Count = 2;
                        }

                    }

                }
            //}
                      
        }

        private void FlxToolBOM_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int SelectedRow = FlxToolBOM.Row;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWFlexLastColRowGen(FlxToolBOM, FlxToolBOM.Cols.Count, 13);
                }
                //if (e.KeyCode == Keys.F1)
                //{
                //    if (FlxToolBOM.ColSel == 2)
                //    {
                //        Callsearch("Item");
                //        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "EnquiryBOM");
                //        FrmV.Show(this);
                //    }
                //}
                else if (e.KeyCode == Keys.F2)
                {
                    string MatCode = Convert.ToString(FlxToolBOM[SelectedRow, 1]);
                    SW.C1RowDelete(FlxToolBOM);
                }
                else if (e.KeyCode == Keys.F3)
                {
                    if (Convert.ToString(FlxToolBOM[SelectedRow, 1]) != "")
                    {
                        SW.C1RowInsert(FlxToolBOM);
                    }
                }
                SW.SWRowHeaderNocomp(FlxToolBOM);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }


        }

        private void FlxToolBOM_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
            //    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
            //    {
            //        if (FlxToolBOM.ColSel == 2)
            //        {
            //            Callsearch("Item");
            //            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "EnquiryBOM");
            //            FrmV.Show(this);
            //        }

            //    }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TbCtrlBom_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (TbCtrlBom.SelectedTab.Text == "Edit")
            {
                FillGrid();
            }
            else
            {
                //FlxToolBOM.Rows.Count = 1;
                //FlxToolBOM.Rows.Count = 2;
                if (StrAction == "Cancel")
                {
                    StrAction = "Save";
                    Btnsubmit.Text = "&Submit";
                }
            }
        }
        private void FillGrid()
        {
            //ToolBomEdit.Rows.Count = 1;
            DataTable dt = new DataTable();
            dt = BL.EnquiryBomSelect("Fillgrid", TxtSLoc.Text, TxtSWoNo.Text, "", "", MdlAuto.StrAccYear);
            if (dt.Rows.Count > 0)
            {
                ToolBomEdit.DataSource = dt;
                SW.SWRowHeaderNocomp(ToolBomEdit);
            }
            else
            {
                ToolBomEdit.DataSource = dt;
                ToolBomEdit.Refresh();
            }

                /*  for (int i = 0; i < dt.Rows.Count; i++)
                  {
                      ToolBomEdit.Rows.Add();
                      ToolBomEdit[i + 1, 1] = dt.Rows[i]["Location"].ToString();
                      ToolBomEdit[i + 1, 2] = dt.Rows[i]["InternalWoNo"].ToString();
                      ToolBomEdit[i + 1, 3] = dt.Rows[i]["InternalItemCode"].ToString();
                  SW.SWRowHeaderNocomp(ToolBomEdit);
                  }*/
            

           
        }


        private void FillGrid1()
        {
            //ToolBomEdit.Rows.Count = 1;
            DataTable dt = new DataTable();
            dt = BL.EnquiryBomSelect("ShowAll", TxtSLoc.Text, TxtSWoNo.Text, "", "", MdlAuto.StrAccYear);
            if (dt.Rows.Count > 0)
            {
                ToolBomEdit.DataSource = dt;
                SW.SWRowHeaderNocomp(ToolBomEdit);
            }
            else
            {
                ToolBomEdit.DataSource = dt;
                ToolBomEdit.Refresh();
            }


        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            SW.SWCntrlsClear(this);
            FillGrid1();
        }

        private void button1_Click(object sender, EventArgs e)
        {
            //ToolBomEdit.Rows.Count = 1;
            DataTable dt = new DataTable();
            dt = BL.EnquiryBomSelect("Get", TxtSLoc.Text, TxtSWoNo.Text, "", "", "");
            if (dt.Rows.Count > 0)
            {
                ToolBomEdit.DataSource = dt;
                SW.SWRowHeaderNocomp(ToolBomEdit);
            }
            else
            {
                ToolBomEdit.DataSource = dt;
                ToolBomEdit.Refresh();
            }
                /*for (int i = 0; i < dt.Rows.Count; i++)
                {
                    ToolBomEdit.Rows.Add();
                    ToolBomEdit[i + 1, 1] = dt.Rows[i]["Location"].ToString();
                    ToolBomEdit[i + 1, 2] = dt.Rows[i]["InternalWoNo"].ToString();
                    ToolBomEdit[i + 1, 3] = dt.Rows[i]["InternalItemCode"].ToString();
                }*/
            

            //SW.SWRowHeaderNocomp(ToolBomEdit);
        }

        private void ToolBomEdit_AfterSort(object sender, C1.Win.C1FlexGrid.SortColEventArgs e)
        {
            SW.SWRowHeaderNocomp(ToolBomEdit);
            ToolBomEdit.Select(1, 1);
        }

        public void DisplayUploadTable(string QuotationNo)
        {
            DtData7.Rows.Clear();
            DataTable dt = new DataTable();
            dt = BL.EnquiryBomSelect("UpLoad", QuotationNo, "", "", "", "");
            int row = dt.Rows.Count;
            FlexDwgExcel.Rows.Count = 1;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    DtData7 = dt.Copy();

                }
            }
        }

        public void DisplaySpecTable(string QuotationNo)
        {
            DtData4.Rows.Clear();
            DataTable dt = new DataTable();
            dt = BL.EnquiryBomSelect("SelectSpec", QuotationNo, "", "", "", "");
            int row = dt.Rows.Count;
            if (row > 0)
            {
                //for (int i = 0; i < row; i++)
                //{
                    DtData4 = dt.Copy();

                //}
            }
        }
        public void DisplaySpecTableNew(string QuotationNo)
        {
            DtData5.Rows.Clear();
            DataTable dt = new DataTable();
            dt = BL.EnquiryBomSelect("SelectSpecNew", QuotationNo, "", "", "", "");
            int row = dt.Rows.Count;
            if (row > 0)
            {
                //for (int i = 0; i < row; i++)
                //{
                DtData5 = dt.Copy();

                //}
            }
        }
        public void DisplayMatDtTable(string EnqNo)
        {
            DtData.Rows.Clear();
            DataTable dt = new DataTable();
            dt = BL.EnquiryBomSelect("SelectMatDT", EnqNo, "", "", "", "");
            int row = dt.Rows.Count;
            if (row > 0)
            {
                //for (int i = 0; i < row; i++)
                //{
                DtData = dt.Copy();

                //}
            }
        }

        
        private void ToolBomEdit_MouseClick(object sender, MouseEventArgs e)
        {
            int CurrentRow = ToolBomEdit.Row;

            if (ToolBomEdit.MouseRow > 0)
            {
                if (CurrentRow >= 1)
                {
                    if (Convert.ToString(ToolBomEdit[CurrentRow, 2]) != "")
                    {
                        if (ToolBomEdit.ColSel == 4)
                        {
                            SW.SetFunctionalrights("Marketing", "Enquiry Bom");
                            StrAction = "Update";
                            Btnsubmit.Text = "&Update";
                            DisplayHeaderTable(Convert.ToString(ToolBomEdit[CurrentRow, 2]));
                            DisplayDtTable(Convert.ToString(ToolBomEdit[CurrentRow, 2]));
                            DisplayMatDtTable(Convert.ToString(ToolBomEdit[CurrentRow, 2]));
                            DisplayUploadTable(Convert.ToString(ToolBomEdit[CurrentRow, 2]));
                            DisplaySpecTable(Convert.ToString(ToolBomEdit[CurrentRow, 2]));
                            DisplaySpecTableNew(Convert.ToString(ToolBomEdit[CurrentRow, 2]));
                            TbCtrlBom.SelectedTab = Add;
                            TxtLocCode.Focus();
                            SW.SWFormButtonStatus(this, "Update");
                            ToolBomEdit.Col = 1;
                            ChkRev.Visible = true;
                            ChkRev.Enabled = true;
                        }
                        else if (ToolBomEdit.ColSel == 5)
                        {
                            SW.SetFunctionalrights("Marketing", "Enquiry Bom");
                            if (MdlAuto.StrDelete == "0")
                            {
                                MessageBox.Show("Delete not allowed", CompanyName);
                                return;
                            }
                            if (SW.ChkReverseData("This Internal Work Order", "T002_ToolFlowProcess", "InternalWoNo", Convert.ToString(ToolBomEdit[CurrentRow, 2]), "", "", "Tool Flowprocess"))
                            {
                                if (SW.ChkReverseData("This Internal Work Order", "Tbl_ToolPrdEntHd", "InternalWoNo", Convert.ToString(ToolBomEdit[CurrentRow, 2]), "", "", "Tool Production Entry"))
                                {
                                    if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                    {
                                        String StrDeleteErrorResult;
                                        DataTable DeleteDtData = new DataTable();
                                        DeleteDtData = BL.EnquiryBomSelect("Delete", "", Convert.ToString(ToolBomEdit[CurrentRow, 2]), "", "", "");
                                        StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                        ToolBomEdit.Col = 1;

                                        if (StrDeleteErrorResult == "547")
                                        {
                                            MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                        }
                                        else if (StrDeleteErrorResult == "No Error")
                                        {
                                            MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                            SW.SWCntrlsClear(this);
                                            FillGrid();

                                        }
                                        else
                                        {
                                            MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                                        }
                                    }
                                }
                            }
                            ToolBomEdit.Col = 1;
                        }
                    }
                }
            }
        }

        private void TxtSLoc_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("ToolLOCATION");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "EnquiryBOM");
            FrmV.ShowDialog(this);
        }

        private void TxtSLoc_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("ToolLOCATION");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "EnquiryBOM");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }

        }

        private void TxtSLoc_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("ToolLOCATION");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "EnquiryBOM");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

        private void TxtSWoNo_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("ToolWorkOrderNo");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "EnquiryBOM");
            FrmV.ShowDialog(this);
        }

        private void TxtSWoNo_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("ToolWorkOrderNo");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "EnquiryBOM");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtSWoNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("ToolWorkOrderNo");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "EnquiryBOM");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }

        }

        private void TxtSWoNo_Enter(object sender, EventArgs e)
        {
            label6.Visible = true;
        }

        private void TxtSWoNo_Leave(object sender, EventArgs e)
        {
            label6.Visible = false;
        }

        private void TxtSLoc_Enter(object sender, EventArgs e)
        {
            label8.Visible = true;
        }

        private void TxtSLoc_Leave(object sender, EventArgs e)
        {
            label8.Visible = false;
        }

        private void FlxToolBOM_Enter(object sender, EventArgs e)
        {
            if (FlxToolBOM.ColSel == 2)
            {
                lblhelp1.Visible = true;
            }
            else if (FlxToolBOM.ColSel == 5)
            {
                lblhelp1.Visible = true;
            }
            else
            {
                lblhelp1.Visible = false;
            }
        }

        private void FlxToolBOM_Leave(object sender, EventArgs e)
        {
            lblhelp1.Visible = false;
        }

        private void FlxToolBOM_MouseDoubleClick(object sender, MouseEventArgs e)
        {
            try
            {
                if (FlxToolBOM.MouseRow > 0 && FlxToolBOM.MouseCol > 0)
                {

                    if (FlxToolBOM.ColSel == 2)
                    {
                        Callsearch("Item");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "EnquiryBOM");
                        FrmV.Show(this);
                    }

                    else if (FlxToolBOM.ColSel == 5)
                    {
                        int SelectedRow = FlxToolBOM.Row;
                        if (Convert.ToString(FlxToolBOM[SelectedRow, 1]) != "BoughtOut")
                        {
                            Callsearch("Material");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "EnquiryBOM");
                            FrmV.Show(this);
                        }
                    }

                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void check()
        {
            for (int i = 0; i < FlxMat.Rows.Count - 1; i++)
            {
                if (Convert.ToString(FlxMat[i + 1, 6]) == "")
                {
                    FlxMat[i + 1, 6] = "0.00";
                }
            }
            if (TxtQuantity.Text == "")
            {
                TxtQuantity.Text = "0.00";
            }
        }

        private void FlxToolBOM_AfterEdit(object sender, C1.Win.C1FlexGrid.RowColEventArgs e)
        {
            //check();
            //String Uom = "", PurchaseUom = "";
            //Double Weight = 0;
            //int selectedRow = FlxToolBOM.Row;
            //if (FlxToolBOM.ColSel == 10)
            // {
            //     if (Convert.ToDouble(FlxToolBOM[selectedRow, 10]) > 0)
            //     {

            //         if (Convert.ToString(FlxToolBOM[selectedRow, 1]) != "BoughtOut")
            //         {
            //             if (Convert.ToString(FlxToolBOM[selectedRow, 5]) != "")
            //             {
            //                 Uom = SW.SWGet_Name("UOM", "Tbl_ItemHd", "ItemCode", Convert.ToString(FlxToolBOM[selectedRow, 5]));
            //                 PurchaseUom = SW.SWGet_Name("PurchaseUom", "Tbl_ItemHd", "ItemCode", Convert.ToString(FlxToolBOM[selectedRow, 5]));

            //                 String A = SW.SWGet_Name("WeightQty", "Tbl_ItemHd", "ItemCode", Convert.ToString(FlxToolBOM[selectedRow, 5]));
            //                 if (A != "")
            //                 {
            //                     Weight = Convert.ToDouble(A);
            //                 }
            //                 else
            //                 {
            //                     Weight = 0.00;
            //                 }
            //             }
            //             else
            //             {
            //                 Weight = 1;
            //                 Uom="Nos";
            //                 PurchaseUom="Nos";
            //             }
            //         }
            //         else if (Convert.ToString(FlxToolBOM[selectedRow, 1]) == "BoughtOut")
            //         {
            //             Uom = SW.SWGet_Name("UOM", "Tbl_ItemHd", "ItemCode", Convert.ToString(FlxToolBOM[selectedRow, 2]));
            //             PurchaseUom = SW.SWGet_Name("PurchaseUom", "Tbl_ItemHd", "ItemCode", Convert.ToString(FlxToolBOM[selectedRow, 2]));
            //             String b = SW.SWGet_Name("WeightQty", "Tbl_ItemHd", "ItemCode", Convert.ToString(FlxToolBOM[selectedRow, 2]));
            //             if (b != "")
            //             {
            //                 Weight = Convert.ToDouble(b);
            //             }
            //             else
            //             {
            //                 Weight = 0.00;
            //             }
                        
            //         }
            //         if (Uom != PurchaseUom)
            //         {
            //             FlxToolBOM[selectedRow, 11] = ((Convert.ToDouble(FlxToolBOM[selectedRow, 10]) * Weight));
            //         }
            //         else
            //         {
            //             FlxToolBOM[selectedRow, 11] = Convert.ToDouble(FlxToolBOM[selectedRow, 10]);
            //         }
                     
            //         FlxToolBOM[selectedRow, 15]=(Convert.ToDouble(FlxToolBOM[selectedRow, 10])*Convert.ToDouble(TxtQuantity.Text)).ToString();
            //     }
            // }
        }

        private void FlxToolBOM_LeaveCell(object sender, EventArgs e)
        {
            if (FlxToolBOM.ColSel == 5)
            {
                Subtotal();
            }
        }

        private void Subtotal()
        {
             check();
             String Uom="", PurchaseUom="";
             Double Weight = 0;
             for (int i = 0; i < FlxToolBOM.Rows.Count - 1; i++)
             {
                 if (TxtQuantity.Text != "")
                 {
                     FlxToolBOM[i + 1, 10] = (Convert.ToDouble(FlxToolBOM[i + 1, 5]) * Convert.ToDouble(TxtQuantity.Text)).ToString();
                 }
                 else
                 {
                     FlxToolBOM[i + 1, 10] =0;
                 }
             }
            for (int i = 0; i < FlxMat.Rows.Count - 1; i++)
            {

                if (Convert.ToString(TxtMatSource.Text) != "BoughtOut")
                {
                    if (Convert.ToString(FlxMat[i + 1, 1]) != "")
                    {
                        Uom = SW.SWGet_Name("UOM", "Tbl_ItemHd", "ItemCode", Convert.ToString(FlxMat[i + 1, 1]));
                        PurchaseUom = SW.SWGet_Name("PurchaseUom", "Tbl_ItemHd", "ItemCode", Convert.ToString(FlxMat[i + 1, 1]));
                        String A = SW.SWGet_Name("WeightQty", "Tbl_ItemHd", "ItemCode", Convert.ToString(FlxMat[i + 1, 1]));
                        if (A!= "")
                        {
                            Weight = Convert.ToDouble(A);
                        }
                        else
                        {
                            Weight = 0.00;
                        }
                    }
                    else
                    {
                        Uom = "Nos";
                        PurchaseUom = "Nos";
                        Weight = 1;
                    }
                }
                else if (Convert.ToString(TxtMatSource.Text) == "BoughtOut")
                {
                     Uom = SW.SWGet_Name("UOM", "Tbl_ItemHd", "ItemCode", Convert.ToString(TxtMatItemcode.Text));
                     PurchaseUom = SW.SWGet_Name("PurchaseUom", "Tbl_ItemHd", "ItemCode", Convert.ToString(TxtMatItemcode.Text));
                     String b = SW.SWGet_Name("WeightQty", "Tbl_ItemHd", "ItemCode", Convert.ToString(TxtMatItemcode.Text));
                     if (b!= "")
                     {
                         Weight = Convert.ToDouble(b);
                     }
                     else
                     {
                         Weight = 0.00;
                     }
                   
                }
                if (Uom != PurchaseUom)
                {
                    FlxMat[i + 1, 7] = ((Convert.ToDouble(FlxMat[i + 1, 6]) * Weight));
                }
                else
                {
                    FlxMat[i + 1, 7] = Convert.ToDouble(FlxMat[i + 1, 6]);
                }

                if (TxtDtQty.Text != "")
                {
                    FlxMat[i + 1, 11] = (Convert.ToDouble(FlxMat[i + 1, 6]) * Convert.ToDouble(TxtDtQty.Text)).ToString();
                }
                else
                {
                    FlxMat[i + 1, 11] = 0;
                }

            }
        }

        private void ChkRev_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkRev.Checked == true)
            {
                
                LblRevNo.Visible = true;
                txtCustRev.Visible = true;
                LblRevDate.Visible = true;
                txtRevDt.Visible = true;
                TxtRevReason.Visible = true;
                lblRevReason.Visible = true;

                DTP1.Visible = true;
                txtRevDt.Visible = true;
                int count = 0;

                SqlConnection con;
                con = SW.SwotConnection();
                con.Open();
                SqlCommand cmd = new SqlCommand("Select MAX(CONVERT(numeric(18,0),RevNo)) as 'RevNo' From T001_ToolBomRev Where InternalWoNo='" + TxtWoNo.Text + "'", con);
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
                TxtRevReason.Visible = false;
                lblRevReason.Visible = false;

                int count = 0;
                SqlConnection con;
                con = SW.SwotConnection();
                con.Open();
                SqlCommand cmd = new SqlCommand("Select  MAX(CONVERT(numeric(18,0),RevNo))  as 'RevNo' From T001_ToolBomRev Where InternalWoNo='" + TxtWoNo.Text + "'", con);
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
                    }
                }
                txtCustRev.Text = count.ToString();
                dr.Close();
                con.Close();
            }
        }

        private void TxtItemCode_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("EnqItem");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "EnquiryBOM");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
            else
            {
                e.SuppressKeyPress = false;
            }         
        }

        private void TxtItemCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("EnqItem");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "EnquiryBOM");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }           
        }

        private void TxtItemCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("EnqItem");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "EnquiryBOM");
            FrmV.ShowDialog(this);
           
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
                            if (((DtData7.Rows[inti]["PartCode"].ToString() ==TxtInnPartCode.Text)))
                               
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
        private void btnatch_Click(object sender, EventArgs e)
        {
            TxtInnPartCode.Text = TxtItemCode.Text;
            TxtInnEnq.Text = TxtItemName.Text;
             PalExcel.Visible = true;
                    FlexDwgExcel.Visible = true;
                    PalExcel.BringToFront();
                    FlexDwgExcel.BringToFront();
                    FlexDwgExcel.Rows.Count = 1;
                               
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
                 
                    SW.SWRowHeaderNocomp(FlexDwgExcel);
        }
        private void DisplayItemMasterDetails()
        {
           

        }
        private void DisplayEnquiryDetails()
        {

            //DataTable dt = BL.selectNPDFR("ViewAll", TxtPartNo.Text, TxtAEnquiryNo.Text, TxtCustomerCode.Text,"");
            DataTable dt = BL.EnquiryBomSelect("ViewAll", "", TxtWoNo.Text, TxtItemCode.Text, "", "");
            int row = dt.Rows.Count;
            if (row > 0)
            {
                DtData7 = dt.Copy();

                SW.SWRowHeaderNocomp(FlexDwgExcel);
            }
            
            
        }
        private void DisplayEnquiryFeasibility()
        {
            DataTable dt = BL.EnquiryBomSelect("UpLoad", "", TxtWoNo.Text, "", "", "");
            int row = dt.Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    FlexDwgExcel.Rows.Add();
                    FlexDwgExcel[i + 1, 1] = dt.Rows[i]["DrawingNo"].ToString();
                    FlexDwgExcel[i + 1, 8] = dt.Rows[i]["Path"].ToString();
                    FlexDwgExcel[i + 1, 2] = dt.Rows[i]["DrawingRevisionNo"].ToString();
                    FlexDwgExcel[i + 1, 3] = Convert.ToDateTime(dt.Rows[i]["CreatedDate"]).ToString("dd/MM/yyyy");
                    FlexDwgExcel[i + 1, 4] = dt.Rows[i]["DrawingOwner"].ToString();
                    FlexDwgExcel[i + 1, 5] = dt.Rows[i]["DrawingBy"].ToString();

                }

                SW.SWRowHeaderNocomp(FlexDwgExcel);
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

                    DataSet DS = new DataSet();
                    DS = BL.Salessettingscreen("Selecthd", "");
                    int row = DS.Tables[0].Rows.Count;
                    if (row > 0)
                    {
                        if (Convert.ToString(DS.Tables[0].Rows[0]["AttchDoc"]) == "1")
                        {
                            string PAth = Convert.ToString(FlexDwgExcel[selectedRow, 8]);
                            string targetURL = "http:" + PAth;
                            System.Diagnostics.Process.Start(targetURL);
                        }
                        else
                        {
                            System.Diagnostics.Process.Start(Convert.ToString(FlexDwgExcel[selectedRow, 8]));
                        }
                    }
                    else
                    {
                        System.Diagnostics.Process.Start(Convert.ToString(FlexDwgExcel[selectedRow, 8]));
                    }
                   
                }
                //   }
                //}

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
                        string PartCode = TxtItemCode.Text;
                        if ((
                            DtData7.Rows[j - 1]["PartCode"].ToString() == PartCode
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

        private void FileCopy(string filepath, string Item)
        {
            try
            {
                 DataSet DS = new DataSet();
                DS = BL.Salessettingscreen("Selecthd", "");
                int row = DS.Tables[0].Rows.Count;
                if (row > 0)
                {
                    if (Convert.ToString(DS.Tables[0].Rows[0]["AttchDoc"]) == "1")
                    {
                        if (Convert.ToString(filepath) != "")
                        {
                            //string com = TxtLocationCode.Text + TxtInsNo.Text + '-' + TxtAccYear.Text;
                            string sp = filepath;
                            string[] sps;
                            sps = sp.Split(".".ToCharArray());
                            string fileName = Item;
                            fileName = fileName.Replace("/", "-");

                            string sourcePath = filepath;
                            string targetPath = MdlAuto.IMAGEPATH;
                            string sourceFile = System.IO.Path.Combine(sourcePath);
                            UplodeFile = System.IO.Path.Combine(sourcePath);
                            string destFile = System.IO.Path.Combine(targetPath, fileName + "." + sps.Last());
                            if (!System.IO.Directory.Exists(targetPath))
                            {
                                System.IO.Directory.CreateDirectory(targetPath);
                            }
                            UplodeFile = destFile;
                            string ExsitFile = MdlAuto.IMAGEPATH + fileName + "." + sps.Last();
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
                    else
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
                            string targetPath = System.IO.Path.GetDirectoryName(Application.StartupPath).Replace("bin", "") + "Attached Documents\\BomEnQuiry";

                            string sourceFile = System.IO.Path.Combine(sourcePath);
                            UplodeFile = System.IO.Path.Combine(sourcePath);
                            string destFile = System.IO.Path.Combine(targetPath, fileName + "." + sps.Last());

                            if (!System.IO.Directory.Exists(targetPath))
                            {
                                System.IO.Directory.CreateDirectory(targetPath);
                            }
                            UplodeFile = destFile;

                            string ExsitFile = System.IO.Path.GetDirectoryName(Application.StartupPath).Replace("bin", "") + "Attached Documents\\BomEnQuiry\\" + fileName + "." + sps.Last();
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
                }
                else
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
                        string targetPath = System.IO.Path.GetDirectoryName(Application.StartupPath).Replace("bin", "") + "Attached Documents\\BomEnQuiry";

                        string sourceFile = System.IO.Path.Combine(sourcePath);
                        UplodeFile = System.IO.Path.Combine(sourcePath);
                        string destFile = System.IO.Path.Combine(targetPath, fileName + "." + sps.Last());

                        if (!System.IO.Directory.Exists(targetPath))
                        {
                            System.IO.Directory.CreateDirectory(targetPath);
                        }
                        UplodeFile = destFile;

                        string ExsitFile = System.IO.Path.GetDirectoryName(Application.StartupPath).Replace("bin", "") + "Attached Documents\\BomEnQuiry\\" + fileName + "." + sps.Last();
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
            }
            catch (System.IO.IOException e)
            {
                Console.WriteLine(e.Message);
                return;
            }
        }
        private void FileCopy1(string filepath1, string Item1)
        {
            try
            {
                 DataSet DS = new DataSet();
                DS = BL.Salessettingscreen("Selecthd", "");
                int row = DS.Tables[0].Rows.Count;
                if (row > 0)
                {
                    if (Convert.ToString(DS.Tables[0].Rows[0]["AttchDoc"]) == "1")
                    {
                        if (Convert.ToString(filepath1) != "")
                        {
                            //string com = TxtLocationCode.Text + TxtInsNo.Text + '-' + TxtAccYear.Text;
                            string sp = filepath1;
                            string[] sps;
                            sps = sp.Split(".".ToCharArray());
                            string fileName1 = Item1;
                            fileName1 = fileName1.Replace("/", "-");

                            string sourcePath = filepath1;
                            string targetPath = MdlAuto.IMAGEPATH;
                            string sourceFile = System.IO.Path.Combine(sourcePath);
                            UplodeFile = System.IO.Path.Combine(sourcePath);
                            string destFile = System.IO.Path.Combine(targetPath, fileName1 + "." + sps.Last());
                            if (!System.IO.Directory.Exists(targetPath))
                            {
                                System.IO.Directory.CreateDirectory(targetPath);
                            }
                            UplodeFile = destFile;
                            string ExsitFile = MdlAuto.IMAGEPATH + fileName1 + "." + sps.Last();
                            string File = Path.GetFileName(ExsitFile);

                            if (File == fileName1 + "." + sps.Last())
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
                    else
                    {
                        if (Convert.ToString(filepath1) != "")
                        {
                            //string com = TxtLocationCode.Text + TxtInspNo.Text + '-' + TxtAccYear.Text;
                            string sp = filepath1;
                            string[] sps;
                            sps = sp.Split(".".ToCharArray());
                            string fileName1 = Item1;
                            fileName1 = fileName1.Replace("/", "-");

                            string sourcePath = filepath1;
                            string targetPath = System.IO.Path.GetDirectoryName(Application.StartupPath).Replace("bin", "") + "Attached Documents\\PartBomEnQuiry";

                            string sourceFile = System.IO.Path.Combine(sourcePath);
                            UplodeFile1 = System.IO.Path.Combine(sourcePath);
                            string destFile = System.IO.Path.Combine(targetPath, fileName1 + "." + sps.Last());

                            if (!System.IO.Directory.Exists(targetPath))
                            {
                                System.IO.Directory.CreateDirectory(targetPath);
                            }
                            UplodeFile1 = destFile;

                            string ExsitFile = System.IO.Path.GetDirectoryName(Application.StartupPath).Replace("bin", "") + "Attached Documents\\PartBomEnQuiry\\" + fileName1 + "." + sps.Last();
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
                }
                else
                {
                    if (Convert.ToString(filepath1) != "")
                    {
                        //string com = TxtLocationCode.Text + TxtInspNo.Text + '-' + TxtAccYear.Text;
                        string sp = filepath1;
                        string[] sps;
                        sps = sp.Split(".".ToCharArray());
                        string fileName1 = Item1;
                        fileName1 = fileName1.Replace("/", "-");

                        string sourcePath = filepath1;
                        string targetPath = System.IO.Path.GetDirectoryName(Application.StartupPath).Replace("bin", "") + "Attached Documents\\PartBomEnQuiry";

                        string sourceFile = System.IO.Path.Combine(sourcePath);
                        UplodeFile1 = System.IO.Path.Combine(sourcePath);
                        string destFile = System.IO.Path.Combine(targetPath, fileName1 + "." + sps.Last());

                        if (!System.IO.Directory.Exists(targetPath))
                        {
                            System.IO.Directory.CreateDirectory(targetPath);
                        }
                        UplodeFile1 = destFile;

                        string ExsitFile = System.IO.Path.GetDirectoryName(Application.StartupPath).Replace("bin", "") + "Attached Documents\\PartBomEnQuiry\\" + fileName1 + "." + sps.Last();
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
            }
            catch (System.IO.IOException e)
            {
                Console.WriteLine(e.Message);
                return;
            }
        }

        private void btnok_Click(object sender, EventArgs e)
        {
            for (int i = 1; i < FlexDwgExcel.Rows.Count; i++)
            {
                String Path = Convert.ToString(FlexDwgExcel[i, 8]);
                string item = TxtWoNo.Text + "-" + TxtInnPartCode.Text + "-" + i;
                FileCopy(Path, item);
                FlexDwgExcel[i, 8] = Convert.ToString(UplodeFile);
            }

            int SelectedRow = FlexDwgExcel.Row;
            InnerDataDel(DtData7);
            DataRow DRowUpload = null;
            for (int i = 1; i < FlexDwgExcel.Rows.Count; i++)
            {
                DRow7 = DtData7.NewRow();
                DRow7["InternalWoNo"] = TxtWoNo.Text;
                DRow7["PartCode"] = TxtInnPartCode.Text;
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
            if (Convert.ToString(DtData7.Rows[0]["DrawingNo"]) != "")
            {
                if (DtData7.Rows.Count > 0)
                {

                    LblAttachment.Visible = true;
                    LblAttachment.Text = DtData7.Rows.Count + " Attachment Available";
                    LblAttachment.ForeColor = Color.Green;
                }
            }
            else
            {
                LblAttachment.Visible = true;
                LblAttachment.Text = "Attachment Not Available";
                LblAttachment.ForeColor = Color.Red;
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
            //SW.SWRowHeaderNocomp(FlexUpload);
        }

        private void FlexSpecification_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if (e.KeyCode == Keys.F2)
            {
                if (FlexSpecification.Rows.Count > 1)
                {
                    SW.C1RowDelete(FlexSpecification);
                    SW.SWRowHeaderNocomp(FlexSpecification);
                }
            }
            if (e.KeyCode == Keys.Delete)
            {
                int Row = FlexSpecification.RowSel;
                int Col = FlexSpecification.ColSel;

                FlexSpecification.Clear(ClearFlags.Content, Row, Col);
            }

            else if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(FlexSpecification);
                SW.SWRowHeaderNocomp(FlexSpecification);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FlexSpecification, FlexSpecification.Cols.Count, 13);
            }
            SW.SWRowHeaderNocomp(FlexSpecification);
        }

        private void FlexSpecification_Enter(object sender, EventArgs e)
        {
            label42.Visible = true;
            label43.Visible = true;
        }

        private void FlexSpecification_Leave(object sender, EventArgs e)
        {
            label42.Visible = false;
            label43.Visible = false;
        }
        private void InnerDataDel1(DataTable DT2)
        {
            try
            {
                int CurrentRow = FlxToolBOM.RowSel;
                //string InvNo = Convert.ToString(TxtInvNo.Text);
                int j = 0;
                j = DT2.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        //string DCNo = Convert.ToString(FlexGrdCustEnquiry[CurrentRow, 1]);
                        //string PlanNo = Convert.ToString(FlexGrdCustEnquiry[CurrentRow, 3]);
                        string Category = Convert.ToString(FlxToolBOM[CurrentRow, 3]);
                        string PartCode = Convert.ToString(FlxToolBOM[CurrentRow, 2]);

                        if ((DtData4.Rows[j - 1]["PartNo"].ToString() == PartCode))
                        {
                            DtData4.Rows.Remove(DtData4.Rows[j - 1]);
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
        private void InnerDataDelNew(DataTable DT2)
        {
            try
            {
                //int CurrentRow = FlxToolBOM.RowSel;
                int CurrentRow = FlxMat.RowSel;
                //string InvNo = Convert.ToString(TxtInvNo.Text);
                int j = 0;
                j = DT2.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        //string Category = Convert.ToString(FlxToolBOM[CurrentRow, 7]);
                        //string PartCode = Convert.ToString(FlxToolBOM[CurrentRow, 2]);
                        String Category = Convert.ToString(FlxMat[CurrentRow, 1]);

                        if ((DtData5.Rows[j - 1]["PartNo"].ToString() == (TxtMatItemcode.Text)) & DtData5.Rows[j - 1]["MaterialCode"].ToString() == Category)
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

        private void InnerDataDelNewF2(DataTable DT2,String Itemcode,String MaterialCode)
        {
            try
            {
                int CurrentRow = FlxToolBOM.RowSel;
                //string InvNo = Convert.ToString(TxtInvNo.Text);
                int j = 0;
                j = DT2.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        string Category = Convert.ToString(FlxToolBOM[CurrentRow, 7]);
                        string PartCode = Convert.ToString(FlxToolBOM[CurrentRow, 2]);

                        if ((DtData5.Rows[j - 1]["PartNo"].ToString() == Itemcode) && (DtData5.Rows[j - 1]["MaterialCode"].ToString() == MaterialCode))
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
        private void InnerDataDelMaterial(DataTable DT2)
        {
            try
            {
                int CurrentRow = FlxToolBOM.RowSel;
                //string InvNo = Convert.ToString(TxtInvNo.Text);
                int j = 0;
                j = DT2.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        string PartCode = Convert.ToString(FlxToolBOM[CurrentRow, 2]);

                        if ((DtData.Rows[j - 1]["ItemCode"].ToString() == PartCode))
                        {
                            DtData.Rows.Remove(DtData.Rows[j - 1]);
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

        private void InnerDataDelMaterialF2(DataTable DT2,String Itemcode)
        {
            try
            {
                int CurrentRow = FlxToolBOM.RowSel;
                //string InvNo = Convert.ToString(TxtInvNo.Text);
                int j = 0;
                j = DT2.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        string PartCode = Convert.ToString(FlxToolBOM[CurrentRow, 2]);

                        if ((DtData.Rows[j - 1]["ItemCode"].ToString() == Itemcode))
                        {
                            DtData.Rows.Remove(DtData.Rows[j - 1]);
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
        private void BtnOkSpec_Click(object sender, EventArgs e)
        {
            InnerDataDel1(DtData4);
            
            for (int j = 1; j < FlexSpecification.Rows.Count; j++)
            {
                if (Convert.ToString(FlexSpecification[j, 2])!="")
                {
                    DRow4 = DtData4.NewRow();
                    DRow4["InternalWoNo"] = TxtWoNo.Text;
                    DRow4["PartNo"] = TxtPartCode1.Text;
                    DRow4["PartName"] = TxtCategory.Text;
                    DRow4["Specification"] = Convert.ToString(FlexSpecification[j, 1]);
                    DRow4["Value"] = Convert.ToString(FlexSpecification[j, 2]);
                    DRow4["SINO"] = Convert.ToInt32(j);
                    DtData4.Rows.Add(DRow4);
                    DtAllocate4 = DtData4;
                }
            }
            PnlSpecification.Visible = false;
            PnlSpecification.SendToBack();
        }

        private void BtnCancelSpec_Click(object sender, EventArgs e)
        {
            PnlSpecification.Visible = false;
            FlexSpecification.Rows.Count = 1;
            PnlSpecification.SendToBack();
        }

        private void TxtBusinessvertical_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Catogery");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "EnquiryBOM");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtBusinessvertical_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Catogery");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "EnquiryBOM");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

  
        private void TxtBusinessvertical_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Catogery");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "EnquiryBOM");
            FrmV.ShowDialog(this);
        }

        private void button4_Click(object sender, EventArgs e)
        {
            PnlLen.Visible = false;
            PnlLen.SendToBack();
        }

        private void BtnMatSpectOk_Click(object sender, EventArgs e)
        {
            int CurrentRow = FlxMat.RowSel;
            InnerDataDelNew(DtData5);
            string sp = Convert.ToString(TxtWoNo.Text);
            string[] sps;
            sps = sp.Split("/".ToCharArray());
            //if (sps[0].Length == 13)
            //{
            String Code = sps[0].Substring(Convert.ToInt32(TxtLocCode.Text.Length));
            FlxMat[CurrentRow, 1] = Convert.ToString(TxtSub.Text) + Code + "-" + k;
            FlxMat[CurrentRow, 2] = Convert.ToString(TxtSub.Text) + Code + cmbStandard.Text+CmpGrade.Text+k;
            for (int j = 1; j < GrdparaDetails.Rows.Count; j++)
            {
                DRow5 = DtData5.NewRow();
                DRow5["InternalWoNo"] = TxtWoNo.Text;
                DRow5["PartNo"] = Convert.ToString(Convert.ToString(TxtMatItemcode.Text));
                DRow5["PartName"] = Convert.ToString(Convert.ToString(TxtMatItemName.Text));
                DRow5["MaterialCode"] = Convert.ToString(FlxMat[CurrentRow, 1]);
                DRow5["Specification"] = Convert.ToString(GrdparaDetails[j, 1]);
                DRow5["Value"] = Convert.ToString(GrdparaDetails[j, 2]);
                DRow5["Standard"] = cmbStandard.Text;
                DRow5["Grade"] = CmpGrade.Text;
                DRow5["SINO"] = Convert.ToInt32(j);
                DtData5.Rows.Add(DRow5);
                DtAllocate5 = DtData5;
            }
            k++;


            PnlLen.Visible = false;
            PnlLen.SendToBack();
          
        }

        private void GrdparaDetails_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if (e.KeyCode == Keys.F2)
            {
                if (GrdparaDetails.Rows.Count > 1)
                {
                    SW.C1RowDelete(GrdparaDetails);
                    SW.SWRowHeaderNocomp(GrdparaDetails);
                }
            }
            if (e.KeyCode == Keys.Delete)
            {
                int Row = GrdparaDetails.RowSel;
                int Col = GrdparaDetails.ColSel;

                GrdparaDetails.Clear(ClearFlags.Content, Row, Col);
            }

            else if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(GrdparaDetails);
                SW.SWRowHeaderNocomp(GrdparaDetails);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(GrdparaDetails, GrdparaDetails.Cols.Count, 13);
            }
            SW.SWRowHeaderNocomp(GrdparaDetails);
        }

        private void FlxMat_Click(object sender, EventArgs e)
        {
            int selectedRow = FlxMat.Row;
            if (FlxMat.ColSel == 15)
            {
                String Itemcode = "";
                String itemcode123 = "";
                //if (string.IsNullOrEmpty(Convert.ToString(FlxMat[selectedRow, 1])))
                //{
                    int CurrentRow = FlxMat.RowSel;
                    if (!string.IsNullOrEmpty(Convert.ToString(FlxMat[selectedRow, 1])))
                    {
                        Itemcode = (Convert.ToString(FlxMat[selectedRow, 1]));
                        itemcode123 = SW.SWGet_Name("Itemcode", "tbl_itemhd", "Itemcode", Itemcode);
                    }
                    if (itemcode123 == "")
                    {
                    TxtSub.Text = SW.SWGet_Name("Subgroup", "tbl_itemhd", "Itemcode", TxtMatItemcode.Text);
                    //String S = TxtSub.Text + "0001A";
                    PnlLen.BringToFront();
                    PnlLen.Visible = true;


                    //if (StrAction == "Save")
                    //{
                    //if (!string.IsNullOrEmpty(Convert.ToString(FlxMat[CurrentRow, 7])))
                    //{
                    String Category = Convert.ToString(FlxMat[CurrentRow, 3]);

                    if (DtData5.Rows.Count >= 1)
                    {
                        FillInnerGridSpecNew(DtData5, "DtData5");

                    }
                    else
                    {
                        DataTable dt = BL.EnquiryBomSelect("SelectSpecfication", Category, "", "", "", "");
                        if (dt.Rows.Count > 0)
                        {
                            GrdparaDetails.Rows.Count = 1;
                            for (int i = 0; i < dt.Rows.Count; i++)
                            {
                                GrdparaDetails.Rows.Count += 1;
                                GrdparaDetails[GrdparaDetails.Rows.Count - 1, 1] = dt.Rows[i]["Description"].ToString();
                                //FlexSpecification[i + 1, 2] = dt.Rows[i]["TermsId"].ToString();
                            }

                            SW.SWRowHeaderNocomp(GrdparaDetails);
                        }
                        if (GrdparaDetails.Rows.Count == 1)
                        {
                            GrdparaDetails.Rows.Count = 1;
                            GrdparaDetails.Rows.Count = 2;
                        }

                    }

                }
            }
        }

        private void FlxMat_AfterEdit(object sender, RowColEventArgs e)
        {
            check();
            String Uom = "", PurchaseUom = "";
            Double Weight = 0;
            int selectedRow = FlxMat.Row;
            if (FlxMat.ColSel == 6)
            {
                if (Convert.ToDouble(FlxMat[selectedRow, 6]) > 0)
                {

                    if (Convert.ToString(TxtMatSource.Text) != "BoughtOut")
                    {
                        if (Convert.ToString(FlxMat[selectedRow, 1]) != "")
                        {
                            Uom = SW.SWGet_Name("UOM", "Tbl_ItemHd", "ItemCode", Convert.ToString(FlxMat[selectedRow, 1]));
                            PurchaseUom = SW.SWGet_Name("PurchaseUom", "Tbl_ItemHd", "ItemCode", Convert.ToString(FlxMat[selectedRow, 1]));

                            String A = SW.SWGet_Name("WeightQty", "Tbl_ItemHd", "ItemCode", Convert.ToString(FlxMat[selectedRow, 1]));
                            if (A != "")
                            {
                                Weight = Convert.ToDouble(A);
                            }
                            else
                            {
                                Weight = 0.00;
                            }
                        }
                        else
                        {
                            Weight = 1;
                            Uom = "Nos";
                            PurchaseUom = "Nos";
                        }
                    }
                    else if (Convert.ToString(TxtMatSource.Text) == "BoughtOut")
                    {
                        Uom = SW.SWGet_Name("UOM", "Tbl_ItemHd", "ItemCode", Convert.ToString(TxtMatItemcode.Text));
                        PurchaseUom = SW.SWGet_Name("PurchaseUom", "Tbl_ItemHd", "ItemCode", Convert.ToString(TxtMatItemcode.Text));
                        String b = SW.SWGet_Name("WeightQty", "Tbl_ItemHd", "ItemCode", Convert.ToString(TxtMatItemcode.Text));
                        if (b != "")
                        {
                            Weight = Convert.ToDouble(b);
                        }
                        else
                        {
                            Weight = 0.00;
                        }

                    }
                    if (Uom != PurchaseUom)
                    {
                        FlxMat[selectedRow, 7] = ((Convert.ToDouble(FlxMat[selectedRow, 6]) * Weight));
                    }
                    else
                    {
                        FlxMat[selectedRow, 7] = Convert.ToDouble(FlxMat[selectedRow, 6]);
                    }
                    if (TxtDtQty.Text != "")
                    {
                        FlxMat[selectedRow, 11] = (Convert.ToDouble(FlxMat[selectedRow, 6]) * Convert.ToDouble(TxtDtQty.Text)).ToString();
                    }
                    else
                    {
                        FlxMat[selectedRow, 11] = 0;
                    }
                }
            }
        }

        private void FlxMat_Enter(object sender, EventArgs e)
        {
            if (FlxMat.ColSel == 2)
            {
                lblhelp3.Visible = true;
            }
            else
            {
                lblhelp3.Visible = false;
            }
        }

        private void FlxMat_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int SelectedRow = FlxMat.Row;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWFlexLastColRowGen(FlxMat, FlxMat.Cols.Count, 13);
                }
                if (e.KeyCode == Keys.F1)
                {
                    if (FlxMat.ColSel == 1)
                    {

                        if (Convert.ToString(TxtMatSource.Text) != "BoughtOut")
                        {
                            Callsearch("Material");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "EnquiryBOM");
                            FrmV.Show(this);
                        }
                    }
                }
                else if (e.KeyCode == Keys.F2)
                {
                    InnerDataDelNew(DtData5);
                    SW.C1RowDelete(FlxMat);
                  
                }
                else if (e.KeyCode == Keys.F3)
                {
                    if (Convert.ToString(FlxMat[SelectedRow, 1]) != "")
                    {
                        SW.C1RowInsert(FlxMat);
                    }
                }
                SW.SWRowHeaderNocomp(FlxMat);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FlxMat_Leave(object sender, EventArgs e)
        {
            lblhelp3.Visible = false;
        }

        private void FlxMat_LeaveCell(object sender, EventArgs e)
        {
            if (FlxMat.ColSel == 6)
            {
                Subtotal();
            }
        }

        private void FlxMat_MouseDoubleClick(object sender, MouseEventArgs e)
        {
            try
            {
                if (FlxMat.MouseRow > 0 && FlxMat.MouseCol > 0)
                {

                    if (FlxMat.ColSel == 1)
                    {
                        int SelectedRow = FlxMat.Row;
                        if (Convert.ToString(TxtMatSource.Text) != "BoughtOut")
                        {
                            Callsearch("Material");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "EnquiryBOM");
                            FrmV.Show(this);
                        }
                    }

                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnmatOk_Click(object sender, EventArgs e)
        {
            if (SW.SWFlxGridValidate(FlxMat))
            {
                int CurrentRow = FlxToolBOM.RowSel;
                InnerDataDelMaterial(DtData);
                string com = TxtWoNo.Text;
                string Item = TxtItemCode.Text;
                DataRow DRow = null;
                for (int j = 1; j < FlxMat.Rows.Count; j++)
                {
                    DRow = DtData.NewRow();
                    DRow["InternalWoNo"] = Convert.ToString(com);
                    DRow["FGItemCode"] = Convert.ToString(Item);
                    DRow["CategoryCode"] = Convert.ToString(TxtMatSource.Text);
                    DRow["ItemCode"] = Convert.ToString(TxtMatItemcode.Text);
                    DRow["ItemName"] = Convert.ToString(TxtMatItemName.Text);
                    DRow["CustomerPartNo"] = Convert.ToString(FlxToolBOM[CurrentRow, 4]);
                    DRow["MaterialCode"] = Convert.ToString(FlxMat[j, 1]);
                    DRow["MaterialName"] = Convert.ToString(FlxMat[j, 2]);
                    DRow["MaterialShape"] = Convert.ToString(FlxMat[j, 3]);
                    DRow["Standard"] = Convert.ToString(FlxMat[j, 4]);
                    DRow["Grade"] = Convert.ToString(FlxMat[j, 5]);
                    DRow["QtyinNos"] = Convert.ToDouble(FlxMat[j, 6]);
                    DRow["QtyinWeight"] = Convert.ToDouble(FlxMat[j, 7]);
                    DRow["BLength"] = Convert.ToDouble(FlxMat[j, 8]);
                    DRow["BWidth"] = Convert.ToDouble(FlxMat[j, 9]);
                    DRow["BThickness"] = Convert.ToDouble(FlxMat[j, 10]);
                    DRow["TotalQty"] = Convert.ToDouble(FlxToolBOM[CurrentRow, 10]);
                    DRow["PurchaseQty"] = Convert.ToDouble(FlxMat[j, 12]);
                    DRow["ActualDimension"] = Convert.ToString(FlxMat[j, 13]);
                    DRow["Qty"] = Convert.ToDouble(FlxToolBOM[CurrentRow, 5]);
                    DRow["TotalRetQty"] = Convert.ToDouble(FlxMat[j, 11]);
                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;
                }
                PnlMaterial.Visible = false;
                PnlMaterial.SendToBack();
            }
        }

        private void BtnMatCancel_Click(object sender, EventArgs e)
        {
            PnlMaterial.Visible = false;
            FlxMat.Rows.Count = 1;
            PnlMaterial.SendToBack();
        }

        private void PnlLen_Paint(object sender, PaintEventArgs e)
        {

        }

        private void cmbStandard_SelectedIndexChanged(object sender, EventArgs e)
        {
            DataTable dt1 = null;
            dt1 = BL.StandardMaster(cmbStandard.Text, "", SWOT_MFG.MdlAuto.StrUserName, "", "SelectGrade", "");

            CmpGrade.Items.Clear();
            if (dt1.Rows.Count > 0)
            {
                for (int j = 0; j < dt1.Rows.Count; j++)
                {
                    CmpGrade.Items.Add(dt1.Rows[j]["GradeName"].ToString());
                }
            }
        }

    }
}
