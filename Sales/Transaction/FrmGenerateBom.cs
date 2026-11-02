using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Diagnostics;
using CrystalDecisions.Shared;
using CrystalDecisions.CrystalReports.Engine;
using System.IO;
using Microsoft.VisualBasic;
using C1.Win.C1FlexGrid;
using System.Diagnostics;
using System.Data.SqlClient;
using Excel = Microsoft.Office.Interop.Excel;
using System.Data.OleDb;


namespace SWOT_MFG
{
    public partial class FrmGenerateBom : Form
    {
         SWOTCommonNew SW = new SWOTCommonNew();
          Blayer BL = new Blayer();
        BarcodeGenerator BG = new BarcodeGenerator();
         int _intIncNo, Incno;
         string FileExtension = "";
         String StrAction, ErrorResult, TmpInc;
         DataTable DtData2 = new DataTable();
         DataTable DtData1 = new DataTable();
         String UplodeFile = "";
         public FrmGenerateBom(string EnquiryNo = "", String FgItemCode = "")
        {
            InitializeComponent();
            TxtItemCode.Text = FgItemCode;
            
            new FormBorderizer(this.Controls);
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

        private void FrmHundiGrnEntry_Load(object sender, EventArgs e)
        {

            SW.SWRowHeaderNocomp(GrdItemMasterTemp);
            SW.SWRowHeaderNocomp(GrdGenBomE);
            SW.SetFunctionalrights("Tool Maintenance", "Generate BOM");
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");          
            FillGrid();
            fillgridNew();
            CodeGen();
            DtpSI.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            GrdItemMasterTemp.AllowFreezing = AllowFreezingEnum.Both;
            GrdItemMasterTemp.Cols.Frozen = 9;

            LblRevNo.Visible = false;
            LblRevDate.Visible = false;
            lblRevReason.Visible = false;
            txtCustRev.Visible = false;
            txtRevDt.Visible = false;
            txtRevisionReason.Visible = false;
            ChkRev.Visible = false;
        
            

        }
        private void fillgridNew()
        {
            try
            {

                DataTable dt = new DataTable();
                dt = BL.SelectItemMasterTemp("", "SelectEditShowAll");
                if (dt.Rows.Count > 0)
                {
                    GrdGenBomE.DataSource = dt;
                    SW.SWRowHeaderNocomp(GrdGenBomE);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void FillGrid()
        {
            try
            {
                GrdItemMasterTemp.Rows.Count = 1;
                DataTable dt = new DataTable();
                dt = BL.SelectItemMasterTemp("", "ShowAll");
                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdItemMasterTemp.Rows.Add();
                        GrdItemMasterTemp[i + 1, 1] = dt.Rows[i]["ItemCode"].ToString();
                        GrdItemMasterTemp[i + 1, 2] = dt.Rows[i]["PartID"].ToString();
                        GrdItemMasterTemp[i + 1, 3] = dt.Rows[i]["PartName"].ToString();
                        GrdItemMasterTemp[i + 1, 4] = dt.Rows[i]["MatCode"].ToString();
                        GrdItemMasterTemp[i + 1, 5] = dt.Rows[i]["MatName"].ToString();
                    
                        GrdItemMasterTemp[i + 1, 6] = dt.Rows[i]["TotPartQty"].ToString();
                        GrdItemMasterTemp[i + 1, 7] = dt.Rows[i]["SubPartQty"].ToString();

                        GrdItemMasterTemp[i + 1, 8] = dt.Rows[i]["DN"].ToString();
                        GrdItemMasterTemp[i + 1, 9] = dt.Rows[i]["FM"].ToString();
                        GrdItemMasterTemp[i + 1, 10] = dt.Rows[i]["JapMat"].ToString();
                        GrdItemMasterTemp[i + 1, 11] = dt.Rows[i]["IndMat"].ToString();

                        GrdItemMasterTemp[i + 1, 12] = dt.Rows[i]["Priority"].ToString();
                        GrdItemMasterTemp[i + 1, 13] = dt.Rows[i]["Type"].ToString();

                        GrdItemMasterTemp[i + 1, 22] = dt.Rows[i]["TotalQtyValue"].ToString();
                        //GrdItemMasterTemp[i + 1, 6] = dt.Rows[i]["Type"].ToString();
              

                    }
                }
                SW.SWRowHeaderNocomp(GrdItemMasterTemp);               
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
                        SW.SWComSearch("ItemMasterTemp", "Location", "Location", "", "", "", "", "", "", "", "", "");
                        break;
                    case "SINOEdit":
                        SW.SWComSearch("ItemMasterTemp", "SINOEdit", "EditEntryNo", "", "", "", "", "", "", "", "", "");                     
                        break;
                    //case "TempEnquiry":

                    //    SW.SWComSearch("ItemMasterTemp", "TempEnquiry", "TempEnquiry", "",CmbTypeS.Text, "", "", "", "", "", "", "");
                    //    break;
                    case "TempItemCode":
                        SW.SWComSearch("ItemMasterTemp", "TempItemCode", "TempItemCode","", "", "", "", "", "", "", "", "");
                        break;
                    case "ItemCodeEdit":
                        SW.SWComSearch("ItemMasterTemp", "ItemCodeEdit", "ItemCodeEdit", "", "", "", "", "", "", "", "", "");
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                    case "Location":
                        TxtLocCode.Text = FrmViewNew.listvar;
                        TxtLocName.Text = FrmViewNew.ListSubVar;
                        break;
                    case "ItemCodeEdit":
                        TxtEditItemCode.Text = FrmViewNew.listvar;
                        break;
                    case "TempItemCode":
                       TxtItemCode.Text = FrmViewNew.listvar;
                       GrdItemMasterTemp.Rows.Count = 1;
                       DataTable dt = new DataTable();
                       dt = BL.SelectItemMasterTemp(TxtItemCode.Text, "GenerateBOM");
                        if (dt.Rows.Count > 0)
                        {
                            for (int i = 0; i < dt.Rows.Count; i++)
                            {
                                GrdItemMasterTemp.Rows.Add();
                                GrdItemMasterTemp[i + 1, 1] = dt.Rows[i]["ItemCode"].ToString();
                                GrdItemMasterTemp[i + 1, 2] = dt.Rows[i]["PartID"].ToString();
                                GrdItemMasterTemp[i + 1, 3] = dt.Rows[i]["PartName"].ToString();
                                GrdItemMasterTemp[i + 1, 4] = dt.Rows[i]["MatCode"].ToString();
                                GrdItemMasterTemp[i + 1, 5] = dt.Rows[i]["MatName"].ToString();

                                GrdItemMasterTemp[i + 1, 6] = dt.Rows[i]["TotPartQty"].ToString();
                                GrdItemMasterTemp[i + 1, 7] = dt.Rows[i]["SubPartQty"].ToString();
                                GrdItemMasterTemp[i + 1, 8] = dt.Rows[i]["DN"].ToString();
                                GrdItemMasterTemp[i + 1, 9] = dt.Rows[i]["FM"].ToString();
                                GrdItemMasterTemp[i + 1, 10] = dt.Rows[i]["JapMat"].ToString();
                                GrdItemMasterTemp[i + 1, 11] = dt.Rows[i]["IndMat"].ToString();
                                GrdItemMasterTemp[i + 1, 12] = dt.Rows[i]["Priority"].ToString();
                                GrdItemMasterTemp[i + 1, 13] = dt.Rows[i]["Type"].ToString();
                                GrdItemMasterTemp[i + 1, 21] = dt.Rows[i]["TotalQtyValue"].ToString();

                                GrdItemMasterTemp[i + 1, 18] = dt.Rows[i]["RawmatWght"].ToString();
                                //GrdItemMasterTemp[i + 1, 21] = dt.Rows[i]["TotalQtyValue"].ToString();

                                
                            }
                            GrdItemMasterTemp.AutoSizeCols();
                        }
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        protected void CodeGen()
        {
            //if (CmbTypeS.Text == "Work Order")
            //{
            //    int _intIncNo = SW.SWGetMaxCode("Tbl_GenerateBOMHd", "IncNo", "", "Accyr", SWOT_MFG.MdlAuto.StrAccYear, "");
            //    TxtHunSINo.Text = Convert.ToString(string.Format("{0:D4}", _intIncNo));
            //    DtpSI.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
            //    TxtAcccyr.Text = Convert.ToString(SW.STGenAccYear().ToString());
            //}
            //else
            //{
            //    int _intIncNo = SW.SWGetMaxCode("Tbl_GenerateBOMHd", "IncNo", "", "Accyr", SWOT_MFG.MdlAuto.StrAccYear, "");
            //    TxtHunSINo.Text = Convert.ToString(string.Format("{0:D4}", _intIncNo));
            //    DtpSI.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
            //    TxtAcccyr.Text = Convert.ToString(SW.STGenAccYear().ToString());
            //}
        }
        private void InsertTable(string Type)
        {
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();

            String com = TxtLocCode.Text + TxtHunSINo.Text + "/" + TxtAcccyr.Text;
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("Sino", typeof(String)));
            DtData.Columns.Add(new DataColumn("FgItemCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("PartID", typeof(String)));
            DtData.Columns.Add(new DataColumn("PartName", typeof(String)));
            DtData.Columns.Add(new DataColumn("MatCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("Type", typeof(String)));
            DtData.Columns.Add(new DataColumn("MatName", typeof(String)));
            DtData.Columns.Add(new DataColumn("TotPartQty", typeof(String)));
            DtData.Columns.Add(new DataColumn("SubPartQty", typeof(String)));

            DtData.Columns.Add(new DataColumn("DN", typeof(String)));
            DtData.Columns.Add(new DataColumn("FM", typeof(String)));
            DtData.Columns.Add(new DataColumn("Jap", typeof(String)));
            DtData.Columns.Add(new DataColumn("IndMat", typeof(String)));
            DtData.Columns.Add(new DataColumn("Priority", typeof(String)));
            DtData.Columns.Add(new DataColumn("Thickenss", typeof(String)));
            DtData.Columns.Add(new DataColumn("Width", typeof(String)));
            DtData.Columns.Add(new DataColumn("Length", typeof(String)));
            DtData.Columns.Add(new DataColumn("FD4", typeof(String)));
            DtData.Columns.Add(new DataColumn("RawmatWght", typeof(String)));
            DtData.Columns.Add(new DataColumn("TotRawMat", typeof(String)));
            DtData.Columns.Add(new DataColumn("Remarks", typeof(String)));
            DtData.Columns.Add(new DataColumn("TotalQtyValue", typeof(String)));

            for (int i = 0; i < GrdItemMasterTemp.Rows.Count - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["Sino"] = Convert.ToString(com);
                DRow["FgItemCode"] = Convert.ToString(GrdItemMasterTemp[i + 1, 1]);
                DRow["PartID"] = Convert.ToString(GrdItemMasterTemp[i + 1, 2]);
                DRow["PartName"] = Convert.ToString(GrdItemMasterTemp[i + 1, 3]);
                DRow["MatCode"] = Convert.ToString(GrdItemMasterTemp[i + 1, 4]);
                DRow["MatName"] = Convert.ToString(GrdItemMasterTemp[i + 1, 5]);
                DRow["TotPartQty"] = Convert.ToString(GrdItemMasterTemp[i + 1, 6]);
                DRow["SubPartQty"] = Convert.ToString(GrdItemMasterTemp[i + 1, 7]);
                DRow["DN"] = Convert.ToString(GrdItemMasterTemp[i + 1, 8]);
                DRow["FM"] = Convert.ToString(GrdItemMasterTemp[i + 1, 9]);
                DRow["Jap"] = Convert.ToString(GrdItemMasterTemp[i + 1, 10]);
                DRow["IndMat"] = Convert.ToString(GrdItemMasterTemp[i + 1, 11]);
                DRow["Priority"] = Convert.ToString(GrdItemMasterTemp[i + 1, 12]);
                DRow["Type"] = Convert.ToString(GrdItemMasterTemp[i + 1, 13]);
                DRow["Thickenss"] = Convert.ToString(GrdItemMasterTemp[i + 1, 14]);
                DRow["Width"] = Convert.ToString(GrdItemMasterTemp[i + 1, 15]);
                DRow["Length"] = Convert.ToString(GrdItemMasterTemp[i + 1, 16]);
                DRow["FD4"] = Convert.ToDouble(GrdItemMasterTemp[i + 1, 17]);
                DRow["RawmatWght"] = Convert.ToString(GrdItemMasterTemp[i + 1, 18]);
                DRow["TotRawMat"] = Convert.ToString(GrdItemMasterTemp[i + 1, 19]);
                DRow["Remarks"] = Convert.ToString(GrdItemMasterTemp[i + 1, 20]);
                DRow["TotalQtyValue"] = Convert.ToString(GrdItemMasterTemp[i + 1, 21]);
                String Scope, MaterialName,MaterialType = "";
                Scope = Convert.ToString(GrdItemMasterTemp[i + 1, 9]);
                MaterialType= Convert.ToString(GrdItemMasterTemp[i + 1, 13]);
               
                if (Scope == "Kemco" || Scope == "IV")
                {
                    DRow["MatCode"] = "";
                    DRow["MatName"] = "";
                }
                else if (Scope == "IV&KI")
                {

                    DRow["MatName"] = Convert.ToString(GrdItemMasterTemp[i + 1, 3]);
                }

                else
                {
                    if (Convert.ToString(GrdItemMasterTemp[i + 1, 5]) == "")
                    {
                        String MatnameL, MatnameW, MatnameWT,MaterialNameE,MatNameAll,FMaterialName = "";

                        String Matname = Convert.ToString(GrdItemMasterTemp[i + 1, 13]);
                        if (Convert.ToString(GrdItemMasterTemp[i + 1, 14]) == "")
                        {
                            MatnameL = "";
                        }
                        else
                        {
                            MatnameL = Convert.ToString(GrdItemMasterTemp[i + 1, 14]) + "mm X ";
                        }
                        if (Convert.ToString(GrdItemMasterTemp[i + 1, 15]) == "")
                        {
                            MatnameW = "";
                        }
                        else
                        {
                            MatnameW = Convert.ToString(GrdItemMasterTemp[i + 1, 15]) + "mm X ";
                        }
                        if (Convert.ToString(GrdItemMasterTemp[i + 1, 16]) == "")
                        {
                            MatnameWT = "";
                        }
                        else
                        {
                            MatnameWT = Convert.ToString(GrdItemMasterTemp[i + 1, 16]) + "mm X ";
                        }
                        MaterialNameE = (MatnameL + MatnameW + MatnameWT);
                        //Matname = (MaterialNameE.Replace("  ", "").Replace("X. ", ""));
                        String myString = MaterialNameE;
                        if (MaterialNameE != "")
                        {
                            Matname = myString.Remove(myString.Length - 2);
                        }
                        FMaterialName = MaterialType + Matname;
                        DRow["MatName"] = FMaterialName;
                    }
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

            DtInsert = BL.GenerateBOM(com.ToString(), DtpSI.Text, TxtHunSINo.Text, DtAllocate, SWOT_MFG.MdlAuto.StrAccYear, Type,
                TxtLocCode.Text, TxtWoNoS.Text, TxtItemCode.Text, CmbTypeS.Text, Srevflag, txtCustRev.Text, txtRevDt.Text, txtRevisionReason.Text);
            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWFormButtonStatus(this, StrAction);

                StrAction = "Save";
                BtnSubmit.Text = "&Submit";
                FillGrid();
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Tool Maintenance", "Generate BOM");
                StrAction = "Save";
                DtInsert.Rows.Clear();
                GrdItemMasterTemp.DataSource = null;
                GrdItemMasterTemp.Clear();
                SW.SWCntrlsClear(this);
                CodeGen();
            }
            else
            {
                //MessageBox.Show("File Not Uploaded,Kindly Validate the Excel File", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                //MessageBox.Show(DtInsert.Rows[0][0].ToString() + "ErrorNumber ," + DtInsert.Rows[0][1].ToString() + "ErrorSeverity ," + DtInsert.Rows[0][2].ToString() + "ErrorState ," + DtInsert.Rows[0][3].ToString() + "ErrorProcedure ," + DtInsert.Rows[0][4].ToString() + "ErrorLine ," + DtInsert.Rows[0][5].ToString() + "ErrorMessage ,");
            }
        }

       
   
        public void ChangeRecord(String StrAction)
        {
            String Type = "";
            if (StrAction == "Save")
            {
                Type = "Insert";
                InsertTable(Type);
            }
            else if (StrAction == "Update")
            {
                Type = "Update";
                InsertTable(Type);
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
                if (ChkRev.Checked == false && txtRevisionReason.Text == "")
                {
                    MessageBox.Show("Revision Reason Should Be Must", SW.strCompanyName);
                    txtRevisionReason.Focus();
                    return;
                }
            }
         
            if (SW.ValidateForm(this))
            {
                if (SW.SWFlxGridValidate(GrdItemMasterTemp))
                {
                    if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        ChangeRecord(StrAction);
                    }
                }
                return;
            }
        }

        private void Btn1Cancel_Click(object sender, EventArgs e)
        {
            StrAction = "Cancel";
            SW.SetFunctionalrights("Tool Maintenance", "Generate BOM");
            if (SW.SWCallSave(this, StrAction))
            {
                StrAction = "Cancel";            
                SW.SWFormButtonStatus(this, StrAction);            
                SW.SWCntrlsClear(this);
                BtnSubmit.Text = "&Submit";
                GrdItemMasterTemp.Rows.Count = 1;
                GrdItemMasterTemp.Rows.Count = 2;
                StrAction = "Save";              
                FillGrid();
                CodeGen();
              
            }

        }

        private void TxtCustCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("HGRNCUST");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "GenerateBOM");
            FrmV.Show(this);
        }

        private void TxtCustCode_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
            {
                Callsearch("HGRNCUST");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "GenerateBOM");
                FrmV.Show(this);
            }
        }

        private void TxtCustCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
            {
                Callsearch("HGRNCUST");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "GenerateBOM");
                FrmV.Show(this);
            }
            e.Handled = true;
        }

       

        private void GrdHun_KeyDown(object sender, KeyEventArgs e)
        {
            int selectedRow = GrdItemMasterTemp.Row;
            int keyCode = (int)Keys.F1;
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(GrdItemMasterTemp, GrdItemMasterTemp.Cols.Count, 13);
            }
            if (e.KeyCode == Keys.F2)
            {
                SW.C1RowDelete(GrdItemMasterTemp);
            }
            else if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(GrdItemMasterTemp);
            }
        }
        private void TxtSSIno_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("ItemCodeEdit");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "GenerateBOM");
            FrmV.Show(this);
        }

        private void TxtSSIno_Enter(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    lblEdit.Visible = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSSIno_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
            {
                Callsearch("ItemCodeEdit");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "GenerateBOM");
                FrmV.Show(this);
            }
        }

        private void TxtSSIno_KeyPress(object sender, KeyPressEventArgs e)
        {
            if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
            {
                Callsearch("ItemCodeEdit");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "GenerateBOM");
                FrmV.Show(this);
            }
            e.Handled = true;
        }

        private void TxtSSIno_Leave(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    lblEdit.Visible = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FillGridSHow()
        {
            GrdGenBomE.Rows.Count = 1;
            DataTable dt = new DataTable();
            dt = BL.ToolBomSelect("FillgridEdit", "", "", "", "", "");
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdGenBomE.Rows.Add();
                    GrdGenBomE[i + 1, 1] = dt.Rows[i]["Location"].ToString();
                    GrdGenBomE[i + 1, 2] = dt.Rows[i]["InternalWoNo"].ToString();
                    GrdGenBomE[i + 1, 3] = dt.Rows[i]["InternalItemCode"].ToString();
                }
            }

            SW.SWRowHeaderNocomp(GrdGenBomE);
        }
        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            
            FillGrid();
            TxtEditItemCode.Focus();
            TxtEditItemCode.Clear();
        }
        public void DisplayDt(String Sino)
        {

            DataTable DT = new DataTable();
            GrdItemMasterTemp.Rows.Count = 1;
            DT = BL.SelectItemMasterTemp(Sino, "SelectEditdt");
            int row = DT.Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GrdItemMasterTemp.Rows.Add();

                    //GrdItemMasterTemp[i + 1, "FgItemCode"] = DT.Rows[i]["FGItemCode"].ToString();
                    //GrdItemMasterTemp[i + 1, "PartID"] = DT.Rows[i]["ItemCode"].ToString();
                    //GrdItemMasterTemp[i + 1, "DN"] = DT.Rows[i]["DrawingNo"].ToString();
                    //GrdItemMasterTemp[i + 1, "PartName"] = DT.Rows[i]["ItemName"].ToString();
                    //GrdItemMasterTemp[i + 1, "MatCode"] = DT.Rows[i]["MaterialCode"].ToString();
                    //GrdItemMasterTemp[i + 1, "MatName"] = DT.Rows[i]["MaterialName"].ToString();
                    //GrdItemMasterTemp[i + 1, "TotPartQty"] = DT.Rows[i]["QtyinNos"].ToString();
                    //GrdItemMasterTemp[i + 1, "Type"] = DT.Rows[i]["MaterialShape"].ToString();
                    //GrdItemMasterTemp[i + 1, "IndMat"] = DT.Rows[i]["Standard"].ToString();
                    //GrdItemMasterTemp[i + 1, "SubPartQty"] = DT.Rows[i]["TotalQty"].ToString();
                }
                SW.SWRowHeaderNocomp(GrdItemMasterTemp);
            }
        }
        public void Displayht(String Sino)
        {
            DataTable DT = BL.SelectItemMasterTemp(Sino, "SelectEdithd");
            if (DT.Rows.Count > 0)
            {
                string sp = Sino;
                string[] sps;
                sps = sp.Split("/".ToCharArray());
                //TxtHunSINo.Text = sps[0].Substring(Convert.ToString(DT.Rows[0]["LocationCode"].ToString().Length));
                TxtLocCode.Text = DT.Rows[0]["Location"].ToString();
                TxtLocName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocCode.Text);

                TxtHunSINo.Text = sps[0].Substring(Convert.ToInt32(TxtLocCode.Text.Length));
                TxtAcccyr.Text = DT.Rows[0]["AccYear"].ToString();
                DtpSI.Text = Convert.ToDateTime(DT.Rows[0]["InternalWoDate"]).ToString("dd/MM/yyyy");
   
                //txtfileuploadDt.Text = DT.Rows[0]["Filepath"].ToString();
                TxtItemCode.Text = DT.Rows[0]["InternalItemCode"].ToString();
                txtCustRev.Text = DT.Rows[0]["RevNo"].ToString();

                //txtItemname.Text = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", TxtItemCode.Text);
                
                //TxtEnqdate.Text = Convert.ToDateTime(DT.Rows[0]["EnquiryDate"]).ToString("dd/MM/yyyy");

            }

        }

        private void GrdSHun_MouseClick(object sender, MouseEventArgs e)
        {
            if (GrdGenBomE.MouseRow > 0)
            {

                int selectedRow = GrdGenBomE.Row;
                if (GrdGenBomE.ColSel == 3)
                {
                    SW.SetFunctionalrights("Marketing", "ItemMaster Template");
                    StrAction = "Update";
                    BtnSubmit.Text = "&Update";
                    Displayht(Convert.ToString(GrdGenBomE[selectedRow, 1]));
                    DisplayDt(Convert.ToString(GrdGenBomE[selectedRow, 1]));
                    TabCtrlItemMasterTemp.SelectedTab = Add;
                    SW.SWFormButtonStatus(this, "Update");

                }
                else if (GrdGenBomE.ColSel == 4)
                {
                    SW.SetFunctionalrights("Marketing", "ItemMaster Template");
                    StrAction = "Delete";
                   
                    if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
    
                        String StrDeleteErrorResult;
                        DataTable DeleteDtData = new DataTable();
                        DeleteDtData = BL.SelectHundiGrn(Convert.ToString(GrdGenBomE[selectedRow, 1]), "Delete");
                        StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                        if (StrDeleteErrorResult == "547")
                        {
                            MessageBox.Show("Referance Key Error", SW.strCompanyName);
                        }
                        else if (StrDeleteErrorResult == "No Error")
                        {
                            MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                            TxtEditItemCode.Clear();
                            FillGrid();
                            SW.SWCntrlsClear(this);
                            StrAction = "Save";
                            SW.SWFormButtonStatus(this, "Save");
                        }

                    }
                }
            }


        }

        private void TxtSSIno_TextChanged(object sender, EventArgs e)
        {
          
        }

        private void TxtLocCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Location");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "GenerateBOM");
            FrmV.Show(this);
        }

        private void TxtLocCode_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
            {
                Callsearch("Location");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "GenerateBOM");
                FrmV.Show(this);
            }
        }

        private void TxtLocCode_KeyPress(object sender, KeyPressEventArgs e)
        {

            if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
            {
                Callsearch("Location");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "GenerateBOM");
                FrmV.Show(this);
            }
            e.Handled = true;
        }

        private void TxtLocCode_Enter(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    lblEdit.Visible = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
      
        private void Txtcustcode1_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("HGRNCUST1");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "GenerateBOM");
            FrmV.Show(this);
        }

        private void Txtcustcode1_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
            {
                Callsearch("HGRNCUST1");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "GenerateBOM");
                FrmV.Show(this);
            }
        }

        private void Txtcustcode1_KeyPress(object sender, KeyPressEventArgs e)
        {
            if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
            {
                Callsearch("HGRNCUST1");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "GenerateBOM");
                FrmV.Show(this);
            }
            e.Handled = true;
        }

        private void TxtItemCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("ItemCode");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "GenerateBOM");
            FrmV.Show(this);
        }


        private void textBox2_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Enquiry");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "GenerateBOM");
            FrmV.Show(this);
        }

        private void TabCtrlItemMasterTemp_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TabCtrlItemMasterTemp.SelectedTab.Text == "Edit")
                {
                    if (GrdItemMasterTemp.Rows.Count > 1)
                    {
                        DtData1.Rows.Clear();
                        GrdItemMasterTemp.Rows.Count = 1;
                        SW.SWCntrlsClear(this);
                        StrAction = "Save";
                        StrAction = "Cancel";
                        SW.SWFormButtonStatus(this, "Cancel");
                        GrdItemMasterTemp.Rows.Count = 2;
                        FillGridSHow();
                       
                    }
                    else
                    {
                        FillGridSHow();
                    }
                }

                else
                {
                 
                    if (StrAction == "Cancel")
                    {
                        DtData1.Rows.Clear();
                        GrdItemMasterTemp.Rows.Count = 1;
                        SW.SWCntrlsClear(this);
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        GrdItemMasterTemp.Rows.Count = 2;
                       
                    }
                    if (StrAction == "Update")
                    {
                    LblRevNo.Visible = true;
                    LblRevDate.Visible = true;
                    lblRevReason.Visible = true;
                    txtCustRev.Visible = true;
                    txtRevDt.Visible = true;
                    txtRevisionReason.Visible = true;
                    ChkRev.Visible = true;

                    }
                    BtnProcessEdit.Visible = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmGenerateBom_FormClosing(object sender, FormClosingEventArgs e)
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
                e.Cancel = true;
                Btn1Cancel_Click("Cancel", e);
                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        
        private void TxtEnquiryNo_DoubleClick(object sender, EventArgs e)
        {
            //Callsearch("TempEnquiry");
            //SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "GenerateBOM");
            //FrmV.Show(this);
        }

        private void TxtEnquiryNo_KeyDown(object sender, KeyEventArgs e)
        {
            //if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
            //{
            //    Callsearch("TempEnquiry");
            //    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "GenerateBOM");
            //    FrmV.Show(this);
            //}
        }

        private void TxtEnquiryNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
            {
                Callsearch("TempEnquiry");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "GenerateBOM");
                FrmV.Show(this);
            }
            e.Handled = true;
        }

        private void TxtItemCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
            {
                Callsearch("TempItemCode");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "GenerateBOM");
                FrmV.Show(this);
            }
            e.Handled = true;
        }

        private void TxtItemCode_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
            {
                Callsearch("TempItemCode");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "GenerateBOM");
                FrmV.Show(this);
            }
        }

        private void TxtItemCode_DoubleClick_1(object sender, EventArgs e)
        {
            Callsearch("TempItemCode");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "GenerateBOM");
            FrmV.Show(this);
        }

        private void CmbTypeS_SelectedIndexChanged(object sender, EventArgs e)
        {


            //if (CmbTypeS.Text == "Work Order")
            //{
            //    label14.Text = "Work Order :";
            //}
            //else
            //{
            //    label14.Text = "Enquiry No :";
            //}
        }

        private void TxtItemCode_TextChanged(object sender, EventArgs e)
        {

        }

        private void GrdItemMasterTemp_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;

            }
            if ((int)e.KeyCode == keyCode)
            {
                 
            }
            if (e.KeyCode == Keys.F2)
            {
                if (GrdItemMasterTemp.Rows.Count > 1)
                {
                    SW.C1RowDelete(GrdItemMasterTemp);
                    SW.SWRowHeaderNocomp(GrdItemMasterTemp);
                }
            }
             
            else if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(GrdItemMasterTemp);
                SW.SWRowHeaderNocomp(GrdItemMasterTemp);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(GrdItemMasterTemp, GrdItemMasterTemp.Cols.Count, 13);
            }

        }

        private void GrdGenBomE_Click(object sender, EventArgs e)
        {
            int CurrentRow = GrdGenBomE.Row;
            if (GrdGenBomE.MouseRow > 0)
            {

                if (CurrentRow >= 1)
                {
                    if (GrdGenBomE.ColSel == 5)
                    {
                        SW.SetFunctionalrights("Tool Maintenance", "Generate BOM");
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        Displayht(Convert.ToString(GrdGenBomE[CurrentRow, 2]));
                        DisplayDt(Convert.ToString(GrdGenBomE[CurrentRow, 2]));
                        TabCtrlItemMasterTemp.SelectedTab = Add;
                        SW.SWFormButtonStatus(this, "Update");

                    }
                    else if (GrdGenBomE.ColSel == 4)
                    {
                        SW.SetFunctionalrights("Tool Maintenance", "Generate BOM");
                        StrAction = "Delete";

                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {

                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.SelectItemMasterTemp(Convert.ToString(GrdGenBomE[CurrentRow, 1]), "Delete");
                            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                            if (StrDeleteErrorResult == "547")
                            {
                                MessageBox.Show("Referance Key Error", SW.strCompanyName);
                            }
                            else if (StrDeleteErrorResult == "No Error")
                            {
                                MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                TxtEditItemCode.Clear();
                                FillGrid();
                                SW.SWCntrlsClear(this);
                                StrAction = "Save";
                                SW.SWFormButtonStatus(this, "Save");
                            }

                        }
                    }
                }
            }
        }

        private void button1_Click(object sender, EventArgs e)
        {
            GrdGenBomE.Rows.Count = 1;
            DataTable dt = new DataTable();
            dt = BL.SelectItemMasterTemplate(TxtEditItemCode.Text, "Get");
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdGenBomE.Rows.Add();
                    GrdGenBomE[i + 1, 1] = dt.Rows[i]["Location"].ToString();
                    GrdGenBomE[i + 1, 2] = dt.Rows[i]["InternalWoNo"].ToString();
                    GrdGenBomE[i + 1, 3] = dt.Rows[i]["InternalItemCode"].ToString();
                }
            }

            SW.SWRowHeaderNocomp(GrdGenBomE);
        }

        private void BtnProcessEdit_Click(object sender, EventArgs e)
        {
           
            GrdItemMasterTemp.Rows.Count = 1;
            DataTable dt = new DataTable();
            dt = BL.SelectItemMasterTemp(TxtItemCode.Text, "GenerateBOMEdit");
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdItemMasterTemp.Rows.Add();
                    GrdItemMasterTemp[i + 1, 1] = dt.Rows[i]["ItemCode"].ToString();
                    GrdItemMasterTemp[i + 1, 2] = dt.Rows[i]["PartID"].ToString();
                    GrdItemMasterTemp[i + 1, 3] = dt.Rows[i]["PartName"].ToString();
                    GrdItemMasterTemp[i + 1, 4] = dt.Rows[i]["MatCode"].ToString();
                    GrdItemMasterTemp[i + 1, 5] = dt.Rows[i]["MatName"].ToString();
                    GrdItemMasterTemp[i + 1, 6] = dt.Rows[i]["TotPartQty"].ToString();
                    GrdItemMasterTemp[i + 1, 7] = dt.Rows[i]["SubPartQty"].ToString();
                    GrdItemMasterTemp[i + 1, 8] = dt.Rows[i]["DN"].ToString();
                    GrdItemMasterTemp[i + 1, 9] = dt.Rows[i]["FM"].ToString();
                    GrdItemMasterTemp[i + 1, 10] = dt.Rows[i]["JapMat"].ToString();
                    GrdItemMasterTemp[i + 1, 11] = dt.Rows[i]["IndMat"].ToString();
                    GrdItemMasterTemp[i + 1, 12] = dt.Rows[i]["Priority"].ToString();
                    GrdItemMasterTemp[i + 1, 13] = dt.Rows[i]["Type"].ToString();

                    GrdItemMasterTemp[i + 1, 14] = dt.Rows[i]["BLength"].ToString();
                    GrdItemMasterTemp[i + 1, 15] = dt.Rows[i]["BWidth"].ToString();
                    GrdItemMasterTemp[i + 1, 16] = dt.Rows[i]["BThickness"].ToString();
                    GrdItemMasterTemp[i + 1, 17] = dt.Rows[i]["PurchaseQty"].ToString();

                    GrdItemMasterTemp[i + 1, 21] = dt.Rows[i]["TotalQtyValue"].ToString();

                    GrdItemMasterTemp[i + 1, 18] = dt.Rows[i]["RawmatWght"].ToString();
                    //GrdItemMasterTemp[i + 1, 21] = dt.Rows[i]["TotalQtyValue"].ToString();


                }
                GrdItemMasterTemp.AutoSizeCols();
            }
        }

        private void ChkRev_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkRev.Checked == true)
            {
                LblRevNo.Visible = true;
                LblRevDate.Visible = true;
                lblRevReason.Visible = true;
                txtCustRev.Visible = true;
                txtRevDt.Visible = true;
                txtRevisionReason.Visible = true;

                int count = 0;
                SqlConnection con;
                con = SW.SwotConnection();
                con.Open();
                DataSet DS = new DataSet();
                SqlDataAdapter SDA = new SqlDataAdapter("select MAX(CONVERT(numeric(18,0),RevNo)) as 'RevNo' from T001_ToolBomDtRev where FGItemCode='" + TxtItemCode.Text + "'", con);
                SDA.Fill(DS, "T001_ToolBomDtRev");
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
                txtRevDt.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
            }
        }

        

    }
}
