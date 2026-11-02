using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Data.SqlClient;
using System.Windows.Forms;
using C1.Win.C1FlexGrid;

namespace SWOT_MFG
{
    public partial class FrmPurIndent : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        int _intIncNo;
        DataTable PageDt = new DataTable();
        private int CurrentPageIndex = 1;
        private int TotalPage = 0;

        public FrmPurIndent(string IndentNo = "")
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
            TxtLocationCode.Focus();
            txtPrepare.Text = MdlAuto.StrUserName;
            TxtPrePareCode.Text = MdlAuto.StrLoginEmployeeCode;
           //filter();
            SW.SWFormColor(this);
            SW.SWLabelColor(this);
            if (!String.IsNullOrEmpty(IndentNo))
            {
                BtnSubmit.Text = "&Update";
                StrAction = "Update";
                string sp = (Convert.ToString(IndentNo));
                string[] sps;
                sps = sp.Split("/".ToCharArray());
                txtPurIndNo.Text = Convert.ToString(IndentNo).Substring(sps[0].Length - 5, 5);
                txtAccyr.Text = sps[1];
                TxtLocationCode.Text = SW.SWGet_Name("LocationCode", "Tbl_PurIndentHd", "Indent_No", IndentNo);
                TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                txtDt.Text = Convert.ToDateTime(SW.SWGet_Name("Indent_Dt", "Tbl_PurIndentHd", "Indent_No", IndentNo)).ToString("dd/MM/yyyy");
                txtEmpNo.Text = SW.SWGet_Name("Employ_Code", "Tbl_PurIndentHd", "Indent_No", IndentNo);
                txtEmpName.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", txtEmpNo.Text);
                TxtDeptCode.Text = SW.SWGet_Name("Department_Code", "Tbl_PurIndentHd", "Indent_No", IndentNo);
                txtDept.Text = SW.SWGet_Name("DepartmentName", "Tbl_DepartmentMaster", "DepartmentCode", TxtDeptCode.Text);
                CmbIndentType.Enabled = false;
                DisplayHeaderTable(IndentNo);
                //FlexGridPurIndNote.Cols[3].AllowEditing = false;
                //FlexGridPurIndNote.Cols[4].Visible = true;
                FlexGridPurIndNote.Cols[4].AllowEditing = false;
                FlexGridPurIndNote.Cols[5].Visible = true;
                DisplayDtTable(IndentNo);                               
            }
        }

        public void call()
        {
            StrAction = "Update";
            BtnSubmit.Text = "&Update";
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

          
        private void FrmPurIndent_Load(object sender, EventArgs e)
        {
            if (ChkMRp.Checked == true)
            {
                label18.Visible = true;
                textBox19.Visible = true;
            }
            else
            {
                label18.Visible = false;
                textBox19.Visible = false;
            }

            if (!String.IsNullOrEmpty(txtPurIndNo.Text))
            {
                SW.SetFunctionalrights("Purchase", "Purchase Indent Note");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                SW.SWRowHeaderNocomp(FlexGridPurIndNote);
                //CmbPageSize.SelectedIndex = 0;
                //this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                //Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
             
                dateTimePicker3.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
              //  DTP3.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
                LblHelp.Visible = false;
                label1.Visible = false;
                Lbls3.Visible = true;
                label2.Visible = true;
                //TxtPageNo.Text = "1";

                //FlexGridPurIndNote.Cols[6].Editor = this.textBox1;
                //FlexGridPurIndNote.Cols[8].Editor = this.textBox2;
                //FlexGridPurIndNote.Cols[3].Editor = this.textBox3;
                FlexGridPurIndNote.Cols[7].Editor = this.textBox1;
                FlexGridPurIndNote.Cols[9].Editor = this.textBox2;
                FlexGridPurIndNote.Cols[4].Editor = this.textBox3;
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                //TxtLocationCode.Clear();
                //TxtLocationName.Clear();
                //txtPurIndNo.Clear();
                //txtAccyr.Clear();
                //txtEmpNo.Clear();
                //txtEmpName.Clear();
                //TxtDeptCode.Clear();
                //txtDept.Clear();
                //txtPrepare.Clear();



            }
            else
            {

                SW.SetFunctionalrights("Purchase", "Purchase Indent Note");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                SW.SWRowHeaderNocomp(FlexGridPurIndNote);
                CmbPageSize.SelectedIndex = 0;
                this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
             
                dateTimePicker3.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
            //    DTP3.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
                LblHelp.Visible = false;
                label1.Visible = false;
                Lbls3.Visible = true;
                label2.Visible = true;
                //TxtPageNo.Text = "1";

                //FlexGridPurIndNote.Cols[6].Editor = this.textBox1;
                //FlexGridPurIndNote.Cols[8].Editor = this.textBox2;
                //FlexGridPurIndNote.Cols[3].Editor = this.textBox3;
                FlexGridPurIndNote.Cols[7].Editor = this.textBox1;
                FlexGridPurIndNote.Cols[9].Editor = this.textBox2;
                FlexGridPurIndNote.Cols[4].Editor = this.textBox3;
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                CodeGen();
            }


        }

        private void CodeGen()
        {
            if (TxtLocationCode.Text != "")
            {
                _intIncNo = SW.SWGetMaxCode("Tbl_PurIndentHd", "Inc_No", "LocationCode", "Accyr", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
                txtPurIndNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo));
                txtAccyr.Text = Convert.ToString(SW.STGenAccYear().ToString());
                txtDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            }
        }

        public void Callsearch(string _strOpt)
        {

            switch (_strOpt)
            {
                case "Purchase":

                    //SW.SWComSearch("PurchaseCallSearch", "PURINDENTPURCHASE", "Purchase", MdlAuto.StrAccYear, TxtDepCode.Text, TxtFrom.Text, TxtTo.Text, TxtItemCo.Text,TextLocationCode.Text, "", "", "");
                    SW.SWComSearch("PurchaseCallSearch", "PURINDENTPURCHASE", "Purchase", MdlAuto.StrAccYear, TxtDepCode.Text, textBox16.Text, textBox17.Text, TxtItemCo.Text, TextLocationCode.Text, "", "", "");
                    break;
                case "Employee":
                    SW.SWComSearch("PurchaseCallSearch", "PURINDENTEMPLOYEE", "Employee", "", "", "", "", "", "", "", "", "");
                    break;
                case "MrpNo":
                    SW.SWComSearch("PurchaseCallSearch", "MrpNo", "MrpNo", "", "", "", "", "", "", "", "", "");
                    break;
                case "Employ":
                    SW.SWComSearch("PurchaseCallSearch", "PURINDENTEMPLOY", "Employ", "", "", "", "", "", "", "", "", "");

                    break;
                case "Approve":
                    SW.SWComSearch("PurchaseCallSearch", "PURINDENTAPPROVE", "Approve", "", "", "", "", "", "", "", "", "");
                    break;

                case "Item":

                    for (int i = 0; i < FlexGridPurIndNote.Rows.Count - 1; i++)
                    {
                        String Group = Convert.ToString(FlexGridPurIndNote[i + 1, 1]);
                        SW.SWComSearch("PurchaseCallSearch", "PURINDENTITEM", "Item", "", "", "", "", "", "", "", "", "");
                    }
                    break;
                case "Location":
                    SW.SWComSearch("PurchaseCallSearch", "PURINDENTLOCATION", "Location",MdlAuto.StrUserName, "", "", "", "", "", "", "", "");
                    break;
                case "Department":

                    //SW.SWComSearch("PurchaseCallSearch", "PURINDENTDEPARTMENT", "Department", MdlAuto.StrAccYear, TxtSPurIndNo.Text, TxtFrom.Text, TxtTo.Text, TxtItemCo.Text,TextLocationCode.Text,  "", "", "");
                    SW.SWComSearch("PurchaseCallSearch", "PURINDENTDEPARTMENT", "Department", MdlAuto.StrAccYear, TxtSPurIndNo.Text, textBox16.Text, textBox17.Text, TxtItemCo.Text, TextLocationCode.Text, "", "", "");

                    break;

                case "CodeN" :
                    //SW.SWComSearch("PurchaseCallSearch", "PURINDENTITEMCODE", "CodeN", MdlAuto.StrAccYear, TxtSPurIndNo.Text, TxtFrom.Text, TxtTo.Text, TxtDepCode.Text,TextLocationCode.Text, "", "", "");
                    SW.SWComSearch("PurchaseCallSearch", "PURINDENTITEMCODE", "CodeN", MdlAuto.StrAccYear, TxtSPurIndNo.Text, textBox16.Text, textBox17.Text, TxtDepCode.Text, TextLocationCode.Text, "", "", "");
                    break;

                case "LocationN" :
                    //SW.SWComSearch("PurchaseCallSearch", "INDENTLOCATION", "LocationN", MdlAuto.StrAccYear, TxtSPurIndNo.Text, TxtFrom.Text, TxtTo.Text, TxtDepCode.Text, TxtItemCo.Text, "", "", "");
                    SW.SWComSearch("PurchaseCallSearch", "INDENTLOCATION", "LocationN", MdlAuto.StrAccYear, TxtSPurIndNo.Text, textBox16.Text, textBox17.Text, TxtDepCode.Text, TxtItemCo.Text, "", "", "");
                    break;

            }

        }

        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "Purchase":
                    TxtSPurIndNo.Text = FrmViewNew.listvar;
                    TxtSPurIndNo.ForeColor = Color.Black;
                    break;
                case "MrpNo":
                    textBox19.Text = FrmViewNew.listvar;
                    MRP();
                    break;

                case "Employee":
                    txtEmpNo.Text = FrmViewNew.listvar;
                    txtEmpName.Text = FrmViewNew.ListSubVar;
                    TxtDeptCode.Text = FrmViewNew.ListSubVar1;
                    txtDept.Text = FrmViewNew.ListSubVar2;
                    FlexGridPurIndNote.Focus();
                    break;

                case "Employ":
                    TxtPrePareCode.Text = FrmViewNew.listvar;
                    txtPrepare.Text = FrmViewNew.ListSubVar;
                    FlexGridPurIndNote.Focus();
                    break;

                case "Approve":
                    TxtApprovedCode.Text = FrmViewNew.listvar;
                    txtApprove.Text = FrmViewNew.ListSubVar;
                    break;



                case "Item":

                    int CurRow = FlexGridPurIndNote.RowSel;
                    if (SW.SWFlexGridCheckReapted(FlexGridPurIndNote, FrmViewNew.listvar, 1))
                    {
                        //FlexGridPurIndNote[CurRow, 1] = FrmViewNew.listvar;
                        //FlexGridPurIndNote[CurRow, 2] = FrmViewNew.ListSubVar;
                        //FlexGridPurIndNote[CurRow, 3] = FrmViewNew.ListSubVar3;
                        //FlexGridPurIndNote[CurRow, 6] = FrmViewNew.ListSubVar1;
                        FlexGridPurIndNote[CurRow, 1] = FrmViewNew.listvar;
                        FlexGridPurIndNote[CurRow, 2] = FrmViewNew.ListSubVar2;
                        FlexGridPurIndNote[CurRow, 3] = FrmViewNew.ListSubVar;
                        FlexGridPurIndNote[CurRow, 4] = FrmViewNew.ListSubVar3;
                        FlexGridPurIndNote[CurRow, 7] = FrmViewNew.ListSubVar1;

                    }
                    else
                    {
                        MessageBox.Show("This Item Code Already Exist", SW.strCompanyName);
                    }
                    SW.SWRowHeaderNocomp(FlexGridPurIndNote);
                    FlexGridPurIndNote.Col = 5;
                    break;
                case "Location":
                    TxtLocationCode.Text = FrmViewNew.listvar;
                    TxtLocationName.Text = FrmViewNew.ListSubVar;
                    txtDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    txtEmpNo.Focus();
                    break;

                case "Department":
                    TxtDepCode.Text = FrmViewNew.listvar;
                    TxtDepart.Text = FrmViewNew.ListSubVar;
                    TxtDepart.ForeColor = Color.Black;
                    break;

                case "CodeN":
                    TxtItemCo.Text = FrmViewNew.listvar;
                    TxtItmName.Text = FrmViewNew.ListSubVar;
                    break;

                case "LocationN" :
                    TextLocationCode.Text = FrmViewNew.listvar;
                    TxtLocName.Text = FrmViewNew.ListSubVar;
                    break;
            }

        }

        public void DisplayDtTable(string PurchaseIndentNo)
        {

            DataTable DT = new DataTable();
            FlexGridPurIndNote.Rows.Count = 1;
            DT = BL.PurIndentselect("SelectDt", PurchaseIndentNo, "", "", "","", "", "","","");
            for (int i = 0; i < DT.Rows.Count; i++)
            {
                //FlexGridPurIndNote.Rows.Add();
                //FlexGridPurIndNote[i + 1, 1] = DT.Rows[i]["ItemCode"].ToString();
                //FlexGridPurIndNote[i + 1, 2] = DT.Rows[i]["ItemName"].ToString();
                //FlexGridPurIndNote[i + 1, 3] = DT.Rows[i]["Qty"].ToString();
                //if ((DT.Rows[i]["ReceivedQty"].ToString() == "") || (DT.Rows[i]["ReceivedQty"].ToString() == "NULL"))
                //{
                //    FlexGridPurIndNote[i + 1, 4] = "0.00";
                //}
                //else
                //{
                //    FlexGridPurIndNote[i + 1, 4] = DT.Rows[i]["ReceivedQty"].ToString();
                //}
                //FlexGridPurIndNote[i + 1, 6] = DT.Rows[i]["UOM"].ToString();
                //FlexGridPurIndNote[i + 1, 7] = DT.Rows[i]["Purpose"].ToString();
                //FlexGridPurIndNote[i + 1, 9] = DT.Rows[i]["Remarks"].ToString();
                //string date = DT.Rows[i]["RequiredOn"].ToString();
                //if ((DT.Rows[i]["RequiredOn"].ToString() == "") || (DT.Rows[i]["RequiredOn"].ToString() == "NULL"))
                //{

                //}
                //else
                //{
                //    FlexGridPurIndNote[i + 1, 8] = Convert.ToDateTime(DT.Rows[i]["RequiredOn"]).ToString("dd/MM/yyyy");
                //}
                FlexGridPurIndNote.Rows.Add();
                FlexGridPurIndNote[i + 1, 1] = DT.Rows[i]["ItemCode"].ToString();
                FlexGridPurIndNote[i + 1, 2] = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", DT.Rows[i]["ItemCode"].ToString());
                FlexGridPurIndNote[i + 1, 3] = DT.Rows[i]["ItemName"].ToString();
                FlexGridPurIndNote[i + 1, 4] = DT.Rows[i]["Qty"].ToString();
                if ((DT.Rows[i]["ReceivedQty"].ToString() == "") || (DT.Rows[i]["ReceivedQty"].ToString() == "NULL"))
                {
                    FlexGridPurIndNote[i + 1, 5] = "0.00";
                }
                else
                {
                    FlexGridPurIndNote[i + 1, 5] = DT.Rows[i]["ReceivedQty"].ToString();
                }
                FlexGridPurIndNote[i + 1, 7] = DT.Rows[i]["UOM"].ToString();
                FlexGridPurIndNote[i + 1, 8] = DT.Rows[i]["Purpose"].ToString();
                FlexGridPurIndNote[i + 1, 10] = DT.Rows[i]["Remarks"].ToString();
                string date = DT.Rows[i]["RequiredOn"].ToString();
                if ((DT.Rows[i]["RequiredOn"].ToString() == "") || (DT.Rows[i]["RequiredOn"].ToString() == "NULL"))
                {

                }
                else
                {
                    FlexGridPurIndNote[i + 1, 9] = Convert.ToDateTime(DT.Rows[i]["RequiredOn"]).ToString("dd/MM/yyyy");
                }

                SW.SWRowHeaderNocomp(FlexGridPurIndNote);
            }


        }
        public void MRP()
        {

            DataTable DT = new DataTable();
            FlexGridPurIndNote.Rows.Count = 1;
            DT = BL.PurIndentselect("MRP", textBox19.Text, "", "", "", "", "", "", "", "");
            for (int i = 0; i < DT.Rows.Count; i++)
            {
                //FlexGridPurIndNote.Rows.Add();
                //FlexGridPurIndNote[i + 1, 1] = DT.Rows[i]["MaterialCode"].ToString();//SW.SWGet_Name("MaterialCode", "tbl_bomdt", "MaterialName", DT.Rows[i]["MaterialName"].ToString() );
                //FlexGridPurIndNote[i + 1, 2] = DT.Rows[i]["MaterialName"].ToString();
                //if ((DT.Rows[i]["ToBePurchase"].ToString() == "") || (DT.Rows[i]["ToBePurchase"].ToString() == "NULL"))
                //{
                //    FlexGridPurIndNote[i + 1, 4] = "0.00";
                //}
                //else
                //{
                //    FlexGridPurIndNote[i + 1, 4] = DT.Rows[i]["ToBePurchase"].ToString();
                //}
                //FlexGridPurIndNote[i + 1, 6] = DT.Rows[i]["Uom"].ToString();
                FlexGridPurIndNote.Rows.Add();
                FlexGridPurIndNote[i + 1, 1] = DT.Rows[i]["MaterialCode"].ToString();//SW.SWGet_Name("MaterialCode", "tbl_bomdt", "MaterialName", DT.Rows[i]["MaterialName"].ToString() );
                FlexGridPurIndNote[i + 1, 2] = DT.Rows[i]["MaterialPartNo"].ToString();
                FlexGridPurIndNote[i + 1, 3] = DT.Rows[i]["MaterialName"].ToString();
                if ((DT.Rows[i]["ToBePurchase"].ToString() == "") || (DT.Rows[i]["ToBePurchase"].ToString() == "NULL"))
                {
                    FlexGridPurIndNote[i + 1, 5] = "0.00";
                }
                else
                {
                    FlexGridPurIndNote[i + 1, 5] = DT.Rows[i]["ToBePurchase"].ToString();
                }
                FlexGridPurIndNote[i + 1, 7] = DT.Rows[i]["Uom"].ToString();

                SW.SWRowHeaderNocomp(FlexGridPurIndNote);
            }

        }

        public void DisplayHeaderTable(string PurchaseIndentNo)
        {

            DataTable DT = new DataTable();
            DT = BL.PurIndentselect("SelectHd", PurchaseIndentNo, "", "", "", "", "", "","","");
            if (DT.Rows.Count > 0)
            {
                TxtApprovedCode.Text = DT.Rows[0]["Approved_By"].ToString();
                txtApprove.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", TxtApprovedCode.Text);
                CmbIndentType.Text = DT.Rows[0]["IndentType"].ToString();
                txtPrepare.Text = DT.Rows[0]["PreparedBy_Name"].ToString();
                TxtRemarks.Text = DT.Rows[0]["Remarks"].ToString();
                if (Convert.ToString(DT.Rows[0]["ChkMrp"]).ToString() == "1")
                {
                    ChkMRp.Checked = true;
                }
                else
                {
                    ChkMRp.Checked = false;
                }
                textBox19.Text = DT.Rows[0]["MrpNo"].ToString();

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
                CodeGen();
            }
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            string com = TxtLocationCode.Text + txtPurIndNo.Text + "/" + txtAccyr.Text;
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("PurchaseIndentNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("SubGroup_Code", typeof(string)));
            DtData.Columns.Add(new DataColumn("Item_Code", typeof(string)));
            DtData.Columns.Add(new DataColumn("CustomerPartNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("Qty", typeof(double)));
            DtData.Columns.Add(new DataColumn("ReceivedQty", typeof(double)));
            DtData.Columns.Add(new DataColumn("UOM", typeof(string)));
            DtData.Columns.Add(new DataColumn("Purpose", typeof(string)));
            DtData.Columns.Add(new DataColumn("Remarks", typeof(string)));
            DtData.Columns.Add(new DataColumn("Required_On", typeof(string)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));
            
            for (int i = 0; i < FlexGridPurIndNote.Rows.Count - 1; i++)
            {
                //DRow = DtData.NewRow();
                //DRow["PurchaseIndentNo"] = Convert.ToString(com);
                //DRow["SubGroup_Code"] = Convert.ToString(FlexGridPurIndNote[i + 1, 9]);
                //DRow["Item_Code"] = Convert.ToString(FlexGridPurIndNote[i + 1, 1]);
                //DRow["Qty"] = Convert.ToDouble(FlexGridPurIndNote[i + 1, 3]);
                //DRow["ReceivedQty"] = Convert.ToDouble(FlexGridPurIndNote[i + 1, 4]);
                //DRow["UOM"] = Convert.ToString(FlexGridPurIndNote[i + 1, 6]);
                //DRow["Purpose"] = Convert.ToString(FlexGridPurIndNote[i + 1, 7]);
                //DRow["Remarks"] = Convert.ToString(FlexGridPurIndNote[i + 1, 9]);
                //DRow["Required_On"] = Convert.ToString(FlexGridPurIndNote[i + 1, 8]);
                //DRow["SINO"] = Convert.ToInt32(i + 1);
                //DtData.Rows.Add(DRow);
                //DtAllocate = DtData;
                DRow = DtData.NewRow();
                DRow["PurchaseIndentNo"] = Convert.ToString(com);
                DRow["SubGroup_Code"] = Convert.ToString(FlexGridPurIndNote[i + 1, 10]);
                DRow["Item_Code"] = Convert.ToString(FlexGridPurIndNote[i + 1, 1]);
                DRow["CustomerPartNo"] = Convert.ToString(FlexGridPurIndNote[i + 1, 2]);
                DRow["Qty"] = Convert.ToDouble(FlexGridPurIndNote[i + 1, 4]);
                DRow["ReceivedQty"] = Convert.ToDouble(FlexGridPurIndNote[i + 1, 5]);
                DRow["UOM"] = Convert.ToString(FlexGridPurIndNote[i + 1, 7]);
                DRow["Purpose"] = Convert.ToString(FlexGridPurIndNote[i + 1, 8]);
                DRow["Remarks"] = Convert.ToString(FlexGridPurIndNote[i + 1, 10]);
                DRow["Required_On"] = Convert.ToString(FlexGridPurIndNote[i + 1, 9]);
                DRow["SINO"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }
            String Chkmrp;
            if (ChkMRp.Checked == true)
            {
                Chkmrp = "1";
            }
            else
            {
                Chkmrp = "0";
            }
            DtInsert = BL.PurIndentHd(com, txtAccyr.Text, txtDt.Text, txtPurIndNo.Text, txtEmpNo.Text,
            TxtDeptCode.Text, TxtPrePareCode.Text, TxtApprovedCode.Text, SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")),
            FlagType, DtAllocate, TxtLocationCode.Text, txtApprove.Text, txtPrepare.Text, CmbIndentType.Text, TxtRemarks.Text, Chkmrp, textBox19.Text);

            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {

                MessageBox.Show("PurchaseIndent No" + " " + com + " " + "" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);                
                FlexGridPurIndNote.Rows.Count = 1;
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Purchase", "Purchase Indent Note");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                TxtLocationCode.Focus();
                FillGrid();
                //filter();
                txtPrepare.Text = MdlAuto.StrUserName;
                TxtPrePareCode.Text = MdlAuto.StrLoginEmployeeCode;
                FlexGridPurIndNote.Rows.Count = 2;
                textreadonly(TxtLocationCode, txtEmpNo, "add");
                SW.AccyearValidation(textBox16, textBox17, dateTimePicker3, dateTimePicker4);
                dateTimePicker3.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
                //SW.AccyearValidation(TxtFrom, TxtTo, DTP3, DTP4);
                //DTP3.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
               // filter();
                
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                CodeGen();
                CmbIndentType.Enabled = true;
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }

        //private void Emt()
        //{
            //if (TxtSPurIndNo.Text == "Press F1 For Choose")
            //{
            //    TxtSPurIndNo.Text = "";
            //}
            //if (TxtDepart.Text == "Press F1 For Choose")
            //{
            //    TxtDepart.Text = "";
            //}
            
       // }

        //private void sShow()
        //{
        //    if (TxtSPurIndNo.Text == "")
        //    {
        //        TxtSPurIndNo.ForeColor = Color.Gray;
        //        TxtSPurIndNo.Text = "Press F1 For Choose";
        //        this.TxtSPurIndNo.Leave += new System.EventHandler(this.TxtSPurIndNo_Leave);
        //        this.TxtSPurIndNo.Enter += new System.EventHandler(this.TxtSPurIndNo_Enter);
        //    }
        //    if (TxtDepart.Text == "")
        //    {
        //        TxtDepart.ForeColor = Color.Gray;
        //        TxtDepart.Text = "Press F1 For Choose";
        //        this.TxtDepart.Leave += new System.EventHandler(this.TxtDepart_Leave);
        //        this.TxtDepart.Enter += new System.EventHandler(this.TxtDepart_Enter);
        //    }
        //}

        private void txtMatCode_KeyDown(object sender, KeyEventArgs e)
        {

            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Item");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Purchase");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void txtEmpNo_KeyDown(object sender, KeyEventArgs e)
        {

            if (BtnSubmit.Text == "&Submit")
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Employee");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Purchase");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            }

        }

        private void txtEmpNo_DoubleClick(object sender, EventArgs e)
        {

            if (BtnSubmit.Text == "&Submit")
            {
                Callsearch("Employee");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Purchase");
                FrmV.ShowDialog(this);
            }


        }

        private void txtPrepare_KeyDown(object sender, KeyEventArgs e)
        {

        }

        private void txtApprove_KeyDown(object sender, KeyEventArgs e)
        {

            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Approve");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Purchase");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }

        }



        private void txtApprove_DoubleClick(object sender, EventArgs e)
        {

            Callsearch("Approve");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Purchase");
            FrmV.ShowDialog(this);
        }



        private void DTP1_ValueChanged(object sender, EventArgs e)
        {

            txtDt.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");

        }

        private void txtEmpNo_KeyPress(object sender, KeyPressEventArgs e)
        {

            if (BtnSubmit.Text == "&Submit")
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Employee");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Purchase");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            }
        }

        private void txtDept_KeyPress(object sender, KeyPressEventArgs e)
        {

            e.Handled = true;

        }

        private void txtEmpName_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;

        }

        private void txtDt_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;


        }



        private void txtApprove_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Approve");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Purchase");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }

        }

        private void txtDt_Leave(object sender, EventArgs e)
        {
            if (txtDt.Text.Length < 10)
            {
                SW.IsDate(txtDt.Text);
                txtDt.Clear();
                txtDt.Focus();
            }
        }


        private void txtApprove_Enter(object sender, EventArgs e)
        {
            LblAppF1Help.Visible = true;
        }

        private void txtApprove_Leave(object sender, EventArgs e)
        {
            LblAppF1Help.Visible = false;
        }

        private void txtEmpNo_Enter(object sender, EventArgs e)
        {

            if (BtnSubmit.Text == "&Submit")
            {
                LblHelp.Visible = true;
            }

        }

        private void txtEmpNo_Leave(object sender, EventArgs e)
        {

            LblHelp.Visible = false;

        }

        private void FrmPurIndent_KeyPress(object sender, KeyPressEventArgs e)
        {

            if (e.KeyChar == 13)
            {
                SW.SWFormKeyPress(this, e.KeyChar);
            }
            SW.EscapeEvent(this, e);

        }



        private void FrmPurIndent_FormClosing(object sender, FormClosingEventArgs e)
        {
            e.Cancel = true;
            SW.SetFunctionalrights("Purchase", "Purchase Indent Note");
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
            if (TxtLocationCode.Text == "")
            {
                MessageBox.Show("Location should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                TxtLocationCode.Focus();
            }
            if (CmbIndentType.Text == "")
            {
                MessageBox.Show("Indent Type should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                CmbIndentType.Focus();
            }
            else
            {
               
                    if (SW.ValidateForm(this))
                    {
                        if ((SW.SWFlxGridValidate(FlexGridPurIndNote)))
                        {
                            //if (SW.ChkReverseData("This Purchase IndentNo", "Tbl_PurIndentApprove", "IndentNo", TxtLocationCode.Text + txtPurIndNo.Text + "/" + txtAccyr.Text, "", "", "Purchase Indent Approval"))
                        //{
                            if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                ChangeRecord(StrAction);

                            //}
                        }

                    }
                }

            }


        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    SW.SetFunctionalrights("Purchase", "Purchase Indent Note");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    FlexGridPurIndNote.Rows.Count = 1;
                    SW.SWCntrlsClear(this);
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                    TxtLocationCode.Focus();
                    txtPrepare.Text = MdlAuto.StrUserName;
                    TxtPrePareCode.Text = MdlAuto.StrLoginEmployeeCode;
                    FlexGridPurIndNote.Rows.Count = 2;
                    textreadonly(TxtLocationCode, txtEmpNo, "add");
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    CodeGen();
                    CmbIndentType.Enabled = true;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            TxtDepCode.Clear();
            SFill("Show");
            TxtSPurIndNo.Focus();
            //filter();
            //SW.AccyearValidation(TxtFrom, TxtTo, DTP3, DTP4);
            //DTP3.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));

            SW.AccyearValidation(textBox16, textBox17, dateTimePicker3, dateTimePicker4);
            dateTimePicker3.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
        }

        private void FillGrid()
        {
            DataTable Filldt = new DataTable();
            //FlexGrdPurIndNo.Rows.Count = 1;

            //sShow();
            Filldt = BL.PurIndentselect("FillGrid1", "", "", "", "",TxtItemCo.Text,TxtLocationCode.Text , MdlAuto.StrAccYear, CurrentPageIndex.ToString(), CmbPageSize.Text);

            if (Filldt.Rows.Count > 0)
            {
                FlexGrdPurIndNo.DataSource = Filldt;
                SW.SWRowHeaderNocomp(FlexGrdPurIndNo);
            }
            else
            {
                FlexGrdPurIndNo.DataSource = Filldt;
                FlexGrdPurIndNo.Refresh();
            }
            // FlexGrdPurIndNo.Rows.Count = 1;
            /*if (Filldt.Rows.Count > 0)
            {
                for (int i = 0; i < Filldt.Rows.Count; i++)
                {
                    FlexGrdPurIndNo.Rows.Add();
                    FlexGrdPurIndNo[i + 1, 0] = Filldt.Rows[i]["RowNumber"].ToString();
                    FlexGrdPurIndNo[i + 1, 1] = Filldt.Rows[i]["PurchaseIndentNo"].ToString();
                    FlexGrdPurIndNo[i + 1, 2] = Convert.ToDateTime(Filldt.Rows[i]["PurchaseIndentDate"]).ToString("dd/MM/yyyy");
                    FlexGrdPurIndNo[i + 1, 3] = Filldt.Rows[i]["EmployeeCode"].ToString();
                    FlexGrdPurIndNo[i + 1, 4] = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", Filldt.Rows[i]["EmployeeCode"].ToString());
                    FlexGrdPurIndNo[i + 1, 5] = Filldt.Rows[i]["DepartmentCode"].ToString();
                    FlexGrdPurIndNo[i + 1, 6] = SW.SWGet_Name("DepartmentName", "Tbl_DepartmentMaster", "DepartmentCode", Filldt.Rows[i]["DepartmentCode"].ToString());
                    FlexGrdPurIndNo[i + 1, 7] = Filldt.Rows[i]["LocationCode"].ToString();
                    FlexGrdPurIndNo[i + 1, 8] = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", Filldt.Rows[i]["LocationCode"].ToString());
                    FlexGrdPurIndNo[i + 1, 9] = Filldt.Rows[i]["Item_Code"].ToString();

                }



            }*/
        }




        private void TxtSPurIndNo_DoubleClick(object sender, EventArgs e)
        {

            Callsearch("Purchase");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Purchase");
            FrmV.ShowDialog(this);

        }

        //private void TxtSPurIndNo_Enter(object sender, EventArgs e)
        //{

        //    if (TxtSPurIndNo.Text == "Press F1 For Choose")
        //    {
        //        TxtSPurIndNo.Text = "";
        //        TxtSPurIndNo.ForeColor = Color.Gray;
        //    }

        //}

        private void TxtSPurIndNo_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Purchase");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Purchase");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }

        }

        private void TxtSPurIndNo_KeyPress(object sender, KeyPressEventArgs e)
        {

            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
            {
                Callsearch("Purchase");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Purchase");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }

        }

        //private void TxtSPurIndNo_Leave(object sender, EventArgs e)
        //{
        //    if (TxtSPurIndNo.Text.Length == 0)
        //    {
        //        TxtSPurIndNo.Text = "Press F1 For Choose";
        //        TxtSPurIndNo.ForeColor = Color.Gray;

        //    }

        //}

        //private void filter()
        //{
        //    TxtSPurIndNo.ForeColor = Color.Gray;
        //    TxtSPurIndNo.Text = "Press F1 For Choose";
        //    this.TxtSPurIndNo.Leave += new System.EventHandler(this.TxtSPurIndNo_Leave);
        //    this.TxtSPurIndNo.Enter += new System.EventHandler(this.TxtSPurIndNo_Enter);
        //    TxtDepart.ForeColor = Color.Gray;
        //    TxtDepart.Text = "Press F1 For Choose";
        //    this.TxtDepart.Leave += new System.EventHandler(this.TxtDepart_Leave);
        //    this.TxtDepart.Enter += new System.EventHandler(this.TxtDepart_Enter);
        //}

        private void TblCtrlPurIndNote_SelectedIndexChanged(object sender, EventArgs e)
        {

            if (TblCtrlPurIndNote.SelectedTab.Text == "Edit")
            {

                if (Convert.ToDouble(FlexGrdPurIndNo.Rows.Count) > 1)
                {
                    SW.AccyearValidation(textBox16, textBox17, dateTimePicker3, dateTimePicker4);
                    dateTimePicker3.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
                    //SW.AccyearValidation(TxtFrom, TxtTo, DTP3, DTP4);
                    //DTP3.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
                    txtPrepare.Text = MdlAuto.StrUserName;
                   // filter();
                    CmbPageSize.SelectedIndex = 0;
                    this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                    Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                    FillGrid();
                    TxtPageNo.Text = "1";
                    this.CurrentPageIndex = 1;
                    TxtPageNo.Text = CurrentPageIndex.ToString();
                    FillGrid();
                    TxtSPurIndNo.Clear();
                    TxtDepart.Clear();
                    TxtItemCo.Clear();
                    TxtLocationCode.Clear();
                    TxtLocationName.Clear();
                    txtPurIndNo.Clear();
                    txtAccyr.Clear();
                    txtEmpNo.Clear();
                    txtEmpName.Clear();
                    TxtDeptCode.Clear();
                    txtDept.Clear();
                    txtPrepare.Clear();
                    txtApprove.Clear();
                   // FlexGridPurIndNote.Clear();
                }

                else
                {
                    FillGrid();
                    TxtPageNo.ReadOnly = true;
                    CmbPageSize.SelectedIndex = 0;
                    this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                    Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                    TxtPageNo.Text = "1";
                    BtnFirst.Visible = false;
                    BtnLast.Visible = false;
                    BtnPrevious.Visible = false;
                    BtnNext.Visible = false;
                    SW.AccyearValidation(textBox16, textBox17, dateTimePicker3, dateTimePicker4);
                    dateTimePicker3.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
                    //SW.AccyearValidation(TxtFrom, TxtTo, DTP3, DTP4);
                    //DTP3.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
                   // filter();
                    CmbIndentType.Enabled = true;
                }
            }
            else
            {
                
                if (StrAction == "Cancel")
                {
                    int Currentrow = FlexGridPurIndNote.Row;

                    //StrAction = "Save";
                    // BtnSubmit.Text = "&Submit";

                    txtPrepare.Text = MdlAuto.StrUserName;

                    if (BtnSubmit.Text == "&Submit")
                    {
                        textreadonly(TxtLocationCode, txtEmpNo, "add");
                        //filter();

                    }
                }
            }
        }




        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {

            if (BtnSubmit.Text == "&Submit")
            {
                Callsearch("Location");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Purchase");
                FrmV.ShowDialog(this);
            }

        }

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {

            if (BtnSubmit.Text == "&Submit")
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Purchase");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }
            }

        }

        private void TxtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Purchase");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            }

        }

        private void TxtLocationCode_Enter(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                label1.Visible = true;
            }
        }

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                label1.Visible = false;
                // CodeGen();
            }
        }

        private void TxtFrom_Enter(object sender, EventArgs e)
        {

            SW.CheckDate(TxtFrom, TxtTo);

        }

        private void TxtFrom_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.CheckDateKeypress(TxtFrom, e);

        }

        private void TxtFrom_Leave(object sender, EventArgs e)
        {

            SW.CheckDate(TxtFrom, TxtTo);

        }
        private void TxtTo_Enter(object sender, EventArgs e)
        {

            SW.CheckDate(TxtFrom, TxtTo);

        }

        private void TxtTo_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.CheckDateKeypress(TxtTo, e);

        }

        private void TxtTo_Leave(object sender, EventArgs e)
        {

            if (TxtTo.Text != "")
            {
                if (SW.ValidateLeafYear(TxtTo) == false)
                {
                    SW.CheckDate(TxtFrom, TxtTo);
                }

                else
                {
                    MessageBox.Show("Invalidate Date");
                    TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                }
            }
        }



        private void DTP3_Validated(object sender, EventArgs e)
        {

            if (TxtFrom.Text != "")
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

        private void DTP3_ValueChanged(object sender, EventArgs e)
        {
            if (DTP3.Text != "")
            {
                TxtFrom.Text = Convert.ToDateTime(DTP3.Text).ToString("dd/MM/yyyy");
            }
        }

        private void DTP4_Validated(object sender, EventArgs e)
        {

            if (TxtTo.Text != "")
            {
                if (TxtFrom.Text != "")
                {
                    if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtFrom.Text), Convert.ToDateTime(TxtTo.Text), "From Date") == false)
                    {
                        TxtTo.Text = "";
                        TxtTo.Focus();
                    }
                }
            }

        }

        private void DTP4_ValueChanged(object sender, EventArgs e)
        {
            if (DTP4.Text != "")
            {
                TxtTo.Text = Convert.ToDateTime(DTP4.Text).ToString("dd/MM/yyyy");
            }

        }

        private void FrmPurIndent_Activated(object sender, EventArgs e)
        {

            String Temp = "";
            //Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPurchase", "Parent", "PurchaseIndent", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
            if (Temp == "")
            {
                MdlAuto.StrUpate = "1";
            }
            else
            {
                MdlAuto.StrUpate = "1";
            }
            String Temp1 = "";
            //Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPurchase", "Parent", "PurchaseIndent", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
            if (Temp1 == "")
            {
                MdlAuto.StrDelete = "1";
            }
            else
            {
                MdlAuto.StrDelete = "1";
            }

        }


        private void TxtLocationCode_TextChanged(object sender, EventArgs e)
        {
            txtPurIndNo.Focus();

        }

        private void txtEmpNo_TextChanged(object sender, EventArgs e)
        {
            FlexGridPurIndNote.Focus();
        }


        private void TxtDepart_DoubleClick(object sender, EventArgs e)
        {

            Callsearch("Department");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Purchase");
            FrmV.ShowDialog(this);

        }

        private void TxtDepart_Enter(object sender, EventArgs e)
        {

            if (TxtDepart.Text == "Press F1 For Choose")
            {
                TxtDepart.Text = "";
                TxtDepart.ForeColor = Color.Gray;

            }

        }

        private void TxtDepart_Leave(object sender, EventArgs e)
        {

            if (TxtDepart.Text.Length == 0)
            {
                TxtDepart.Text = "Press F1 For Choose";
                TxtDepart.ForeColor = Color.Gray;
            }

        }

        private void TxtDepart_KeyDown(object sender, KeyEventArgs e)
        {

            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Department");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Purchase");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }

        }

        private void TxtDepart_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Department");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Purchase");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }

        }

        private void SFill(String Event)
        {
            DataTable Filldt = new DataTable();

            //FlexGrdPurIndNo.Rows.Count = 1;
            if (Event == "Process")
            {
                //Filldt = BL.PurIndentselect("FillGrid", TxtSPurIndNo.Text, TxtFrom.Text, TxtTo.Text, TxtDepCode.Text,TxtItemCo.Text,TextLocationCode.Text, MdlAuto.StrAccYear, "","");
                Filldt = BL.PurIndentselect("FillGrid", TxtSPurIndNo.Text, textBox16.Text, textBox17.Text, TxtDepCode.Text, TxtItemCo.Text, TextLocationCode.Text, MdlAuto.StrAccYear, "", "");
            }
            else
            {
                Filldt = BL.PurIndentselect("Fill", "", "", "", "","", MdlAuto.StrAccYear, "", "","");
            }
            if (Filldt.Rows.Count > 0)
            {
                FlexGrdPurIndNo.DataSource = Filldt;
                SW.SWRowHeaderNocomp(FlexGrdPurIndNo);
            }
            if (Filldt.Rows.Count == 0)
            {
                FlexGrdPurIndNo.DataSource = Filldt;
                FlexGrdPurIndNo.Refresh();
            }
                /*for (int i = 0; i < Filldt.Rows.Count; i++)
                {
                    FlexGrdPurIndNo.Rows.Add();
                    FlexGrdPurIndNo[i + 1, 1] = Filldt.Rows[i]["PurchaseIndentNo"].ToString();
                    FlexGrdPurIndNo[i + 1, 2] = Convert.ToDateTime(Filldt.Rows[i]["PurchaseIndentDate"]).ToString("dd/MM/yyyy");
                    FlexGrdPurIndNo[i + 1, 3] = Filldt.Rows[i]["EmployeeCode"].ToString();
                    FlexGrdPurIndNo[i + 1, 4] = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", Filldt.Rows[i]["EmployeeCode"].ToString());
                    FlexGrdPurIndNo[i + 1, 5] = Filldt.Rows[i]["DepartmentCode"].ToString();
                    FlexGrdPurIndNo[i + 1, 6] = SW.SWGet_Name("DepartmentName", "Tbl_DepartmentMaster", "DepartmentCode", Filldt.Rows[i]["DepartmentCode"].ToString());
                    FlexGrdPurIndNo[i + 1, 7] = Filldt.Rows[i]["LocationCode"].ToString();
                    FlexGrdPurIndNo[i + 1, 8] = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", Filldt.Rows[i]["LocationCode"].ToString());
                    FlexGrdPurIndNo[i + 1, 9] = Filldt.Rows[i]["ItemCode"].ToString();
                    //FlexGrdPurIndNo[i + 1, 10] = Filldt.Rows[i]["ItemName"].ToString();

                }*/
                

            
        }

        private void button1_Click(object sender, EventArgs e)
        {

            //Emt();
            SFill("Process");
            //sShow();
        }

        private void FlexGridPurIndNote_Enter(object sender, EventArgs e)
        {

            //if (FlexGridPurIndNote.ColSel == 1)
            //{
            //    LblGrdF1Help2.Visible = true;
            //}
            //if (FlexGridPurIndNote.ColSel == 3)
            //{
            //    LblGrdF1Help2.Visible = true;
            //}
            //if (FlexGridPurIndNote.ColSel == 7)
            //{
            //    LblGrdF1Help2.Visible = true;
            //}
            //LblF3RowIns.Visible = true;
            if (FlexGridPurIndNote.Rows.Count > 1)
            {
                LblF2DelRow.Visible = true;
                LblGrdF1Help2.Visible = true;
                LblF3RowIns.Visible = true;
            }
            else
            {
                LblF2DelRow.Visible = false;
                LblGrdF1Help2.Visible = false;
                LblF3RowIns.Visible = false;
            }


        }

        private void FlexGridPurIndNote_Leave(object sender, EventArgs e)
        {
            LblF2DelRow.Visible = false;
            LblGrdF1Help2.Visible = false;
            LblF3RowIns.Visible = false;


        }

        private void FlexGridPurIndNote_Click(object sender, EventArgs e)
        {


        }

        private void FlexGridPurIndNote_KeyDown(object sender, KeyEventArgs e)
        {

            int selectedRow = FlexGridPurIndNote.Row;

            if (FlexGridPurIndNote.ColSel == 1)
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Item");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Purchase");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                      //  e.Handled = true;
                    }
                }
              //  e.Handled = true;
            }

         if (e.KeyCode == Keys.F2)
            {
                if (FlexGridPurIndNote.Rows.Count > 1)
                {
                    SW.C1RowDelete(FlexGridPurIndNote);
                    SW.SWRowHeaderNocomp(FlexGridPurIndNote);
                }
            }
            //if (FlexGridPurIndNote.ColSel == 7)
         if (FlexGridPurIndNote.ColSel == 8)

            {
                if (e.KeyCode == Keys.Delete)
                {
                    int Row = FlexGridPurIndNote.RowSel;
                    int Col = FlexGridPurIndNote.ColSel;

                    FlexGridPurIndNote.Clear(ClearFlags.Content, Row, Col);

                }
            }


            else if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(FlexGridPurIndNote);
                SW.SWRowHeaderNocomp(FlexGridPurIndNote);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FlexGridPurIndNote, FlexGridPurIndNote.Cols.Count, 13);
                SW.SWRowHeaderNocomp(FlexGridPurIndNote);
            }






        }


        public void C1RowDelete(C1.Win.C1FlexGrid.C1FlexGrid GV)
        {
            if ((GV.Rows.Count - GV.Rows.Fixed) > 1)
            {
                if (MessageBox.Show("Do you want to Delete the Row?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    GV.Rows.Remove(GV.RowSel);
                }
                else
                {
                    return;
                }
            }
            else if ((GV.Rows.Count - GV.Rows.Fixed) == 1)
            {
                if (MessageBox.Show("Do you want to Clear the Row?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                {

                    GV.Rows.Count = GV.Rows.Fixed;
                    GV.Rows.Count = 2;

                }
                else
                {
                    return;
                }
            }
        }
        private void FlexGridPurIndNote_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
            {

                if (FlexGridPurIndNote.ColSel == 1)
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Purchase");
                    FrmV.ShowDialog(this);
                }

            }

        }



        private void FlexGrdPurIndNo_Click(object sender, EventArgs e)
        {
           
        }

        #region Pagination

        private void CalculateTotalPages(int PageSize)
        {


            PageDt = BL.PurIndentselect("Fill", "", "", "", "","", MdlAuto.StrAccYear, "", "","");
            int rowCount = PageDt.Rows.Count;
            this.TotalPage = rowCount / PageSize;
            if (rowCount % PageSize > 0) // if remainder is more than  zero 
            {
                this.TotalPage += 1;
            }
        }



        private void BtnPrevious_Click(object sender, EventArgs e)
        {
            this.CurrentPageIndex = 1;
            TxtPageNo.Text = CurrentPageIndex.ToString();
            FillGrid();
        }

        private void BtnFirst_Click(object sender, EventArgs e)
        {

            if (this.CurrentPageIndex > 1)
            {
                this.CurrentPageIndex--;
                TxtPageNo.Text = CurrentPageIndex.ToString();
                FillGrid();
            }

        }

        private void BtnNext_Click(object sender, EventArgs e)
        {
            if (this.CurrentPageIndex < this.TotalPage)
            {
                this.CurrentPageIndex++;
                TxtPageNo.Text = CurrentPageIndex.ToString();
                FillGrid();

            }
        }

        private void BtnLast_Click(object sender, EventArgs e)
        {

            this.CurrentPageIndex = TotalPage;
            TxtPageNo.Text = CurrentPageIndex.ToString();
            FillGrid();
        }



        private void TxtPageNo_TextChanged(object sender, EventArgs e)
        {
            if (FlexGrdPurIndNo.Rows.Count > 1)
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
            if (FlexGrdPurIndNo.Rows.Count > 1)
            {

                if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
                {
                    if (Convert.ToInt32(TxtPageNo.Text) - 1 < this.TotalPage)
                    {
                        CurrentPageIndex = Convert.ToInt32(TxtPageNo.Text);
                        FillGrid();
                    }
                }
                else
                {
                    MessageBox.Show("Page Number Should Not be Empty");
                }

            }
        }

        private void TxtPageNo_Validated(object sender, EventArgs e)
        {
            if (FlexGrdPurIndNo.Rows.Count > 1)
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

        private void txtPageSize_KeyPress(object sender, KeyPressEventArgs e)
        {
            //  SW.SWNumeric(txtPageSize.Text, e);
        }

        private void comboBox1_SelectedIndexChanged(object sender, EventArgs e)
        {
            CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
            this.CurrentPageIndex = 1;
            Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
            if (this.TotalPage > 0)
            {
                TxtPageNo.Text = "1";
            }
            FillGrid();
            TxtPageNo_Validated("", e);
            TxtSPurIndNo.Focus();
            TxtPageNo.Text = "1";
           // filter();
            TxtDepCode.Clear();
        }

        #endregion

        private void FlexGridPurIndNote_DoubleClick(object sender, EventArgs e)
        {
           
                //if (FlexGridPurIndNote.ColSel == 1)
                //{
                //    Callsearch("Item");
                //    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Purchase");
                //    FrmV.ShowDialog(this);

                //}
           
        }

        private void Add_Click(object sender, EventArgs e)
        {

        }

        private void textreadonly(TextBox textvalue1, TextBox textvalue2, string auto)
        {
            if (auto == "update")
            {
                if (textvalue1.Text != "" && textvalue2.Text != "")
                {
                    textvalue1.Enabled = false;
                    textvalue1.BackColor = Color.LightGray;
                    textvalue2.Enabled = false;
                    textvalue2.BackColor = Color.LightGray;
                    Font font = new Font("Microsoft Sans Serif", 9.0f, FontStyle.Bold);
                    textvalue1.Font = font;
                    textvalue2.Font = font;
                }
            }
            else
            {
                textvalue1.Enabled = true;
                textvalue1.BackColor = Color.White;
                textvalue2.Enabled = true;
                textvalue2.BackColor = Color.White;
                Font font = new Font("Microsoft Sans Serif", 9.0f);
                textvalue1.Font = font;
                textvalue2.Font = font;

            }

        }

        private void Stringcheck()
        {
            for (int i = 0; i < FlexGridPurIndNote.Rows.Count - 1; i++)
            {
                //if (Convert.ToString(FlexGridPurIndNote[i + 1, 3]) == "")
                //{
                //    FlexGridPurIndNote[i + 1, 3] = "0.00";
                //}
                //if (Convert.ToString(FlexGridPurIndNote[i + 1, 4]) == "")
                //{
                //    FlexGridPurIndNote[i + 1, 4] = "0.00";
                //}
                if (Convert.ToString(FlexGridPurIndNote[i + 1, 4]) == "")
                {
                    FlexGridPurIndNote[i + 1, 4] = "0.00";
                }
                if (Convert.ToString(FlexGridPurIndNote[i + 1, 5]) == "")
                {
                    FlexGridPurIndNote[i + 1, 5] = "0.00";
                }
            }
        }




        private void FlexGridPurIndNote_AfterEdit(object sender, C1.Win.C1FlexGrid.RowColEventArgs e)
        {
            try
            {
                Stringcheck();
                if (FlexGridPurIndNote.ColSel == 8)
                {
                    for (int i = 0; i < FlexGridPurIndNote.Rows.Count - 1; i++)
                    {
                        if (!string.IsNullOrEmpty(Convert.ToString(txtDt.Text)))
                        {
                            if (!string.IsNullOrEmpty(Convert.ToString(FlexGridPurIndNote[i + 1, 1])))
                            {
                                if (!string.IsNullOrEmpty(Convert.ToString(FlexGridPurIndNote[i + 1, 9])))

                              //  if (!string.IsNullOrEmpty(Convert.ToString(FlexGridPurIndNote[i + 1, 8])))
                              //      //for (int j = 0; j < FlexGridPurIndNote.Rows.Count - 1; j++)
                              //      //{
                              //      // FlexGridPurIndNote[j + 1, 8] == SW.SWDateNow().ToString("dd/MM/yyyy");
                              //      //}

                              //  //FlexGridPurIndNote[i + 1, 8] == null;
                              ////if (!string.IsNullOrEmpty(Convert.ToString(FlexGridPurIndNote[i + 1, 8]) == "")))
                                 {
                                    //if (SW.EntryDtChk("Required On", Convert.ToDateTime(txtDt.Text), Convert.ToDateTime(FlexGridPurIndNote[i + 1, 8].ToString()), "Purchase indent Date") == false)
                                     if (SW.EntryDtChk("Required On", Convert.ToDateTime(txtDt.Text), Convert.ToDateTime(FlexGridPurIndNote[i + 1, 9].ToString()), "Purchase indent Date") == false)

                                    {
                                        int Row = FlexGridPurIndNote.RowSel;
                                        int Col = FlexGridPurIndNote.ColSel;

                                        FlexGridPurIndNote.Clear(ClearFlags.Content, Row, Col);

                                        //FlexGridPurIndNote[i + 1, 6] = SW.SWDateNow().ToString("dd/MM/yyyy");
                                    }
                                }
                            }
                        }
                        else
                        {
                            MessageBox.Show("Enter Purchase indent Date", SW.strCompanyName);
                            int Row = FlexGridPurIndNote.RowSel;
                            int Col = FlexGridPurIndNote.ColSel;

                            FlexGridPurIndNote.Clear(ClearFlags.Content, Row, Col);
                        }
                    }
                }
                
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

                
        }

        private void groupBox3_Enter(object sender, EventArgs e)
        {

        }

        private void FlexGridPurIndNote_LeaveCell(object sender, EventArgs e)
        {
           
        }

        private void FlexGrdPurIndNo_MouseClick(object sender, MouseEventArgs e)
        {
            try
            {
                if (FlexGrdPurIndNo.MouseRow > 0)
                {

                    for (int i = 0; i < FlexGrdPurIndNo.Rows.Count - 1; i++)
                    {
                        int Selectedrow = FlexGrdPurIndNo.Row;
                        if (Selectedrow >= 1)
                        {
                            if (Convert.ToString(FlexGrdPurIndNo[Selectedrow, 1]) != "")
                            {
                                if (FlexGrdPurIndNo.ColSel == 10)
                                {
                                    SW.SetFunctionalrights("Purchase", "Purchase Indent Note");
                                    StrAction = "Update";
                                    BtnSubmit.Text = "&Update";
                                    TxtLocationName.Text = Convert.ToString(FlexGrdPurIndNo[Selectedrow, 8]);

                                    String LocCode = SW.SWGet_Name("LocationCode", "Tbl_Location", "LocationName", TxtLocationName.Text);
                                    TxtLocationCode.Text = LocCode;
                                    string sp = (Convert.ToString(FlexGrdPurIndNo[Selectedrow, 1]));
                                    string[] sps;
                                    sps = sp.Split("/".ToCharArray());
                                    txtPurIndNo.Text = sps[0].ToString().Substring(Convert.ToUInt16(TxtLocationCode.Text.ToString().Length));
                                    txtAccyr.Text = sps[1];
                                    txtDt.Text = Convert.ToString(FlexGrdPurIndNo[Selectedrow, 2]);
                                   

                                    txtEmpName.Text = Convert.ToString(FlexGrdPurIndNo[Selectedrow, 4]);
                                    String EmpCode = SW.SWGet_Name("EmployeeCode", "Tbl_EmployeeMaster", "EmployeeName", txtEmpName.Text);
                                    txtEmpNo.Text = EmpCode;
                                    txtDept.Text = Convert.ToString(FlexGrdPurIndNo[Selectedrow, 6]);
                                    String Deptcode = SW.SWGet_Name("DepartmentCode", "Tbl_DepartmentMaster", "DepartmentName", txtDept.Text);
                                    TxtDeptCode.Text = Deptcode;
                                    
                                    //TxtLocationName.Text = Convert.ToString(FlexGrdPurIndNo[Selectedrow, 8]);
                                    CmbIndentType.Enabled = false;
                                    DisplayHeaderTable(Convert.ToString(FlexGrdPurIndNo[Selectedrow, 1]));
                                    DisplayDtTable(Convert.ToString(FlexGrdPurIndNo[Selectedrow, 1]));
                                    TblCtrlPurIndNote.SelectedTab = Add;
                                    textreadonly(TxtLocationCode, txtEmpNo, "update");
                                    txtEmpNo.Focus();
                                    SW.SWFormButtonStatus(this, "Update");
                                    textreadonly(TxtLocationCode, txtEmpNo, "update");
                                    FlexGrdPurIndNo.Col = 1;
                                }
                                else if (FlexGrdPurIndNo.ColSel == 11)
                                {
                                    SW.SetFunctionalrights("Purchase", "Purchase Indent Note");
                                    if (MdlAuto.StrDelete == "0")
                                    {
                                        MessageBox.Show("Delete not allowed", CompanyName);
                                        return;
                                    }
                                    FlexGrdPurIndNo.Col = 1;
                                    if (SW.ChkReverseData("This Purchase Indent No", "Tbl_PurIndentApprove", "IndentNo", Convert.ToString(FlexGrdPurIndNo[Selectedrow, 1]), "", "", "Purchase Indent Approval"))
                                    {

                                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                        {
                                           
                                            String StrDeleteErrorResult;
                                            DataTable DeleteDtData = new DataTable();
                                            DeleteDtData = BL.PurIndentselect("Delete", Convert.ToString(FlexGrdPurIndNo[Selectedrow, 1]), "", "", "","", MdlAuto.StrUserName, "", "","");
                                            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                            if (StrDeleteErrorResult == "547")
                                            {
                                                MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                            }
                                            else if (StrDeleteErrorResult == "No Error")
                                            {
                                                MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                                TxtSPurIndNo.Clear();
                                                FillGrid();
                                                FlexGridPurIndNote.Rows.Count = 1;
                                                SW.SWCntrlsClear(this);
                                                StrAction = "Save";
                                                SW.SWFormButtonStatus(this, "Save");
                                                TxtLocationCode.Focus();
                                                FillGrid();
                                                //SW.AccyearValidation(TxtFrom, TxtTo, DTP3, DTP4);
                                                SW.AccyearValidation(textBox16, textBox17, dateTimePicker3, dateTimePicker4);
                                                dateTimePicker3.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
                                                //DTP3.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
                                                //filter();
                                                txtPrepare.Text = MdlAuto.StrUserName;
                                                TxtPrePareCode.Text = MdlAuto.StrLoginEmployeeCode;
                                                FlexGridPurIndNote.Rows.Count = 2;
                                                textreadonly(TxtLocationCode, txtEmpNo, "add");
                                                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                                                if (FlexGrdPurIndNo.Rows.Count > 1)
                                                {
                                                    TxtPageNo.Text = "1";
                                                    TxtPageNo.ReadOnly = false;
                                                }
                                                else
                                                {
                                                    TxtPageNo.Text = "1";
                                                    TxtPageNo.ReadOnly = true;

                                                }
                                                FlexGrdPurIndNo.Col = 1;
                                                CmbIndentType.Enabled = true;
                                            }
                                            else
                                            {
                                                MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                                            }

                                        }
                                    }
                                }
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

        private void c1TextBox1_TextChanged(object sender, EventArgs e)
        {

        }

        private void FlexGridPurIndNote_MouseDoubleClick(object sender, MouseEventArgs e)
        {
            if ((FlexGridPurIndNote.MouseCol > 0) && (FlexGridPurIndNote.MouseRow > 0))
            {

                if (FlexGridPurIndNote.ColSel == 1)
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Purchase");
                    FrmV.ShowDialog(this);

                }
            }
        }

        private void TxtTo_Validated(object sender, EventArgs e)
        {
            
           
        }

        private void textBox3_KeyPress(object sender, KeyPressEventArgs e)
        {

            SW.FlexAllowNumeric(textBox3, e);
        }

        private void textBox3_Validated(object sender, EventArgs e)
        {
            SW.NumberFormat(textBox3);
        }

        private void FlexGridPurIndNote_SetupEditor(object sender, RowColEventArgs e)
        {
            //FlexGridPurIndNote.Cols[6].Editor = this.textBox1;
            //FlexGridPurIndNote.Cols[8].Editor = this.textBox2;
            //FlexGridPurIndNote.Cols[3].Editor = this.textBox3;
            FlexGridPurIndNote.Cols[7].Editor = this.textBox1;
            FlexGridPurIndNote.Cols[9].Editor = this.textBox2;
            FlexGridPurIndNote.Cols[4].Editor = this.textBox3;
        }

        private void FlexGriPurIndNote_Leave(object sender, EventArgs e)
        {

        }

        private void FlexGridPurIndNote_CellChecked(object sender, RowColEventArgs e)
        {
            
        }

        private void FlexGridPurIndNote_KeyPressEdit(object sender, KeyPressEditEventArgs e1)
        {

        }

        private void FlexGridPurIndNote_ChangeEdit(object sender, EventArgs e)
        {
          
        }

        private void TxtFrom_Validated(object sender, EventArgs e)
        {

        }

        private void FlexGridPurIndNote_BeforeEdit(object sender, RowColEventArgs e)
        {
             int CurrentRow = FlexGridPurIndNote.Row;
             if (CurrentRow >= 1)
             {
                 for (int i = 0; i < FlexGridPurIndNote.Rows.Count - 1; i++)
                 {
                     if (Convert.ToString(FlexGridPurIndNote[CurrentRow, 1]) == "")
                     {
                         e.Cancel = true;
                     }
                 }
             }
        }

        private void LblIndentType_Click(object sender, EventArgs e)
        {

        }

        private void LblS7_Click(object sender, EventArgs e)
        {

        }

        private void TxtItemCo_DoubleClick(object sender, EventArgs e)
        {

            Callsearch("CodeN");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Purchase");
            FrmV.ShowDialog(this);
        }

        private void TxtItemCo_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("CodeN");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Purchase");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtItemCo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
            {
                Callsearch("CodeN");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Purchase");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

        private void button2_Click(object sender, EventArgs e)
        {
            TxtSPurIndNo.Clear();
            TxtDepart.Clear();
            TxtDepCode.Clear();
            TxtItemCo.Clear();
            TxtItmName.Clear();
            TextLocationCode.Clear();
            TxtLocName.Clear();



        }

        private void TextLocationCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("LocationN");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Purchase");
            FrmV.ShowDialog(this);
        }

        private void TextLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("LocationN");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Purchase");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

        private void dateTimePicker3_ValueChanged(object sender, EventArgs e)
        {
            if (dateTimePicker3.Text != "")
            {
                textBox16.Text = Convert.ToDateTime(dateTimePicker3.Text).ToString("dd/MM/yyyy");
            }
        }

        private void dateTimePicker4_ValueChanged(object sender, EventArgs e)
        {
            if (dateTimePicker4.Text != "")
            {
                textBox17.Text = Convert.ToDateTime(dateTimePicker4.Text).ToString("dd/MM/yyyy");
            }
        }

        private void dateTimePicker3_Validated(object sender, EventArgs e)
        {

            if (textBox16.Text != "")
            {
                if (textBox17.Text != "")
                {
                    if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(textBox17.Text), Convert.ToDateTime(textBox16.Text), "To Date") == false)
                    {
                        textBox16.Text = "";
                        textBox16.Focus();
                    }
                }
            }
        }

        private void textBox17_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.CheckDateKeypress(textBox17, e);
        }

        private void textBox17_Leave(object sender, EventArgs e)
        {
            if (textBox17.Text != "")
            {
                if (SW.ValidateLeafYear(textBox17) == false)
                {
                    SW.CheckDate(textBox16, textBox17);
                }

                else
                {
                    MessageBox.Show("Invalidate Date");
                    textBox17.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                }
            }
        }

        private void textBox16_Enter(object sender, EventArgs e)
        {
            SW.CheckDate(textBox16, textBox17);

        }

        private void textBox16_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.CheckDateKeypress(textBox16, e);

        }

        private void textBox16_Leave(object sender, EventArgs e)
        {
            SW.CheckDate(textBox16, textBox17);
        }

        private void textBox17_Enter(object sender, EventArgs e)
        {
            SW.CheckDate(textBox16, textBox17);
        }

        private void dateTimePicker4_Validated(object sender, EventArgs e)
        {
            if (textBox17.Text != "")
            {
                if (textBox16.Text != "")
                {
                    if (SW.EntryDtChk("To Date", Convert.ToDateTime(textBox16.Text), Convert.ToDateTime(textBox17.Text), "From Date") == false)
                    {
                        textBox17.Text = "";
                        textBox17.Focus();
                    }
                }
            }
        }

        private void ChkMRp_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkMRp.Checked == true)
            {
                label18.Visible = true;
                textBox19.Visible = true;
            }
            else 
            {
                label18.Visible = false;
                textBox19.Visible = false;
            }

        }

        private void textBox19_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("MrpNo");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Purchase");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void textBox19_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("MrpNo");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Purchase");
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
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void textBox19_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("MrpNo");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Purchase");
                    FrmV.Show(this);
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }
    }

}