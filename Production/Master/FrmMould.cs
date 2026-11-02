using System;
using System.Collections.Generic;
using System.ComponentModel;

using System.Drawing;
using System.Linq;
using System.Text;
using System.Data.SqlClient;
using System.Windows.Forms;
using System.Data;

namespace SWOT_MFG
{
    public partial class FrmMould : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult;
        DataTable dt = new DataTable();
        DataTable DtData1 = new DataTable();
        DataTable DtAllocate1 = new DataTable();  
        DataRow DRow1 = null;
        public FrmMould()
        {
            InitializeComponent();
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

        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "Part":
                        SW.SWComSearch("SELECT * FROM(select Distinct a.Itemcode,a.ItemName From Tbl_ItemHd a, Tbl_BOMHd b where a.Itemcode=b.PartCode union select Distinct a.Itemcode,a.ItemName From Tbl_ItemHd a, Tbl_BOMdt b where a.Itemcode=b.PartCode)A", "Part", "a.ItemCode", "a.ItemName", this, "", "Item Code", "Item Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "Operation":
                        String St = Convert.ToString(GrdProduct.CurrentRow.Cells[0].Value);
                        SW.SWComSearch("Select Distinct a.OpCode,b.OperationName from Tbl_FlowProcessDt a,Tbl_Operation b where a.OpCode=b.OperationCode and a.itemcode= '" + St + "'", "Operation", "a.OpCode", "b.OperationName", this, "where", "Operation Code", "Operation Name", " ", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "MouldItem":
                        SW.SWComSearch("select Distinct a.Itemcode,a.ItemName From Tbl_ItemHd a where a.Itemcode not in (select MouldNo from Tbl_MouldHt b where a.Itemcode=b.MouldNo ) and a.MouldItems='Yes'", "MouldItem", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "Mould":
                        SW.SWComSearch("select distinct MouldNo,MouldName  from Tbl_MouldHt", "Mould", "MouldNo", "MouldName", this, "", "Mould No", "Mould Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                         case "Customer":
                        SW.SWComSearch(" Select CustomerCode,CustomerName from tbl_customerHt Where CustomerType='CUSTOMER'", "Customer", "CustomerCode", "CustomerName", this, "Where", "Customer Code", "Customer Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                        case "Vendor":
                        SW.SWComSearch("select PartyCode,PartyName from Tbl_VendorHd", "Vendor", "PartyCode", "PartyName", this, "", "Vendor Code", "Vendor Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                        case "OperationLocation":
                        SW.SWComSearch("select PartyCode,PartyName from Tbl_VendorHd", "OperationLocation", "PartyCode", "PartyName", this, "", "Vendor Code", "Vendor Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                        case "Grade":
                        SW.SWComSearch("select GradeCode,GradeName from Tbl_GradeMaster", "Grade", "GradeCode", "GradeName", this, "", "Grade Code", "Grade Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                        case "Standard":
                        SW.SWComSearch("select StandardCode,StandardName from Tbl_StandardMaster", "Standard", "StandardCode", "StandardName", this, "", "Standard Code", "Standard Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                        case "Core":
                        SW.SWComSearch("select StandardCode,StandardName from Tbl_StandardMaster", "Core", "StandardCode", "StandardName", this, "", "Standard Code", "Standard Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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
                         int RowCount = GrdProduct.RowCount;
                         if (SW.SWGridCheckReapted(GrdProduct, FrmView.listvar, 0))
                         {
                             if ((GrdProduct.CurrentCell.RowIndex + 1) == RowCount)
                             {
                                 RowCount = GrdProduct.RowCount;
                                 GrdProduct.Rows.Add();
                                 GrdProduct.Rows[RowCount - 1].Cells[0].Value = FrmView.listvar;
                                 GrdProduct.Rows[RowCount - 1].Cells[1].Value = FrmView.ListSubVar;
                             }
                             else
                             {
                                 GrdProduct.CurrentRow.Cells[0].Value = FrmView.listvar;
                                 GrdProduct.CurrentRow.Cells[1].Value = FrmView.ListSubVar;
                             }
                         }
                         else
                         {
                             MessageBox.Show("Product Code Already Exists", SW.strCompanyName);
                         }

                        break;

                    case "Operation":
                        int RowCount1 = GrdProduct.RowCount;
                        
                            if ((GrdProduct.CurrentCell.RowIndex + 1) == RowCount1)
                            {
                                RowCount = GrdProduct.RowCount;
                                GrdProduct.Rows.Add();
                                GrdProduct.Rows[RowCount1 - 1].Cells[3].Value = FrmView.listvar;
                                GrdProduct.Rows[RowCount1 - 1].Cells[4].Value = FrmView.ListSubVar;
                            }
                            else
                            {
                                GrdProduct.CurrentRow.Cells[3].Value = FrmView.listvar;
                                GrdProduct.CurrentRow.Cells[4].Value = FrmView.ListSubVar;
                            }
                      

                        break;
                    case "MouldItem":
                        if (SW.ChkRepeatData("Tbl_MouldHt", "MouldNo", FrmView.listvar))
                        {
                            txtMouldNo.Text = FrmView.listvar;
                            txtMouldName.Text = FrmView.ListSubVar;
                        }
                        TxtCompanyRef.Enabled = true;
                        break;
                    case "Mould":
                        TxtSToolCode.Text = FrmView.listvar;
                        break;
                    case "Customer":
                        TxtCustCode.Text = FrmView.listvar;
                        TxtCustName.Text = FrmView.ListSubVar;
                        break;
                    case "Vendor":
                        txtmafcode.Text = FrmView.listvar;
                        txtmafby.Text = FrmView.ListSubVar;
                        break;
                    case "OperationLocation":
                        TxtOL.Text = FrmView.ListSubVar;
                        break;
                    case "Grade":
                        TxtGrade.Text = FrmView.ListSubVar;
                        break;

                    case "Standard":
                        txtbasematerial.Text = FrmView.ListSubVar;
                        break;
                    case "Core":
                        txtcorematerial.Text = FrmView.ListSubVar;
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void DisplayCavity(string FlagType)
        {
            try
            {
                DataTable dt = new DataTable();
                dt = BL.SelectMould(txtMouldNo.Text, FlagType);
                GrdCavity.Rows.Clear();
                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i <= dt.Rows.Count - 1; i++)
                    {
                        GrdCavity.Rows.Add();
                        GrdCavity.Rows[i].Cells[0].Value = dt.Rows[i]["CavityType"].ToString();
                        GrdCavity.Rows[i].Cells[1].Value = dt.Rows[i]["NoCavity"].ToString();
                        GrdCavity.Rows[i].Cells[2].Value = dt.Rows[i]["BlockedCavity"].ToString();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayProduct(string FlagType)
        {
            try
            {
                DtData1 = BL.SelectMould(txtMouldNo.Text, FlagType);
                DataTable dt = new DataTable();
                dt = BL.SelectMould(txtMouldNo.Text, FlagType);
                GrdProduct.Rows.Clear();
                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i <= dt.Rows.Count - 1; i++)
                    {
                        GrdProduct.Rows.Add();
                        GrdProduct.Rows[i].Cells[0].Value = dt.Rows[i]["ItemCode"].ToString();
                        GrdProduct.Rows[i].Cells[1].Value = dt.Rows[i]["ItemName"].ToString();
                        GrdProduct.Rows[i].Cells[2].Value = dt.Rows[i]["OperationCode"].ToString();
                        GrdProduct.Rows[i].Cells[3].Value = dt.Rows[i]["OperationName"].ToString();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }


        public void DisplayHeaderTable(string FlagType)
        {
            try
            {
                DataTable dt = new DataTable();
                dt = BL.SelectMould(txtMouldNo.Text, FlagType);
                if (dt.Rows.Count > 0)
                {
                    txtMouldNo.Text = dt.Rows[0]["MouldNo"].ToString();
                    txtMouldName.Text = dt.Rows[0]["MouldName"].ToString();
                    CmbMouldOwnedBy.Text = dt.Rows[0]["MouldOwnedBy"].ToString();
                    TxtNoofShotsOpen.Text = dt.Rows[0]["NoShotOpening"].ToString();
                    TxtNoofShot.Text = dt.Rows[0]["NoShot"].ToString();
                    CmbMouldType.Text = dt.Rows[0]["MouldType"].ToString();
                    TxtServiceFrequency.Text = dt.Rows[0]["ServiceFrequency"].ToString();
                    if (!string.IsNullOrEmpty(txtlastservice.Text))
                    {
                        txtlastservice.Text = Convert.ToDateTime(dt.Rows[0]["LastServiceDate"]).ToString("dd/MM/yyyy");
                    }
                    else
                    {
                        txtlastservice.Text=dt.Rows[0]["LastServiceDate"].ToString();
                    }
                    CboType.Text = dt.Rows[0]["ServiceFrequencyType"].ToString();
                    TxtCustCode.Text = dt.Rows[0]["Customer"].ToString();
                    TxtCustName.Text = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", dt.Rows[0]["Customer"].ToString());
                    TxtMouldLife.Text = dt.Rows[0]["MouldLife"].ToString();
                    txtmafby.Text = SW.SWGet_Name("PartyName", "Tbl_VendorHd", "PartyCode", dt.Rows[0]["ManufacturedBy"].ToString());
                    txtmafcode.Text = dt.Rows[0]["ManufacturedBy"].ToString();
                    txtmafDt.Text = dt.Rows[0]["ManufacturedDate"].ToString();
                    cmbmaftype.Text = dt.Rows[0]["ManufactureType"].ToString();
                    txtbasematerial.Text = SW.SWGet_Name("StandardName", "Tbl_StandardMaster", "StandardCode", dt.Rows[0]["BaseMaterial"].ToString());
                    txtcorematerial.Text = SW.SWGet_Name("StandardName", "Tbl_StandardMaster", "StandardCode", dt.Rows[0]["CoreCavityMaterial"].ToString());
                    TxtMouldsize.Text = dt.Rows[0]["MouldSize"].ToString();
                    TxtMouldWeight.Text = dt.Rows[0]["Mouldweight"].ToString();
                    TxtTonnage.Text = dt.Rows[0]["MachineTonnage"].ToString();
                    TxtGrade.Text =  SW.SWGet_Name("GradeName", "Tbl_GradeMaster", "GradeCode", dt.Rows[0]["Grade"].ToString());
                    TxtOL.Text = SW.SWGet_Name("PartyName", "Tbl_VendorHd", " PartyCode", dt.Rows[0]["operatinglocation"].ToString());
                    TxtCy.Text = dt.Rows[0]["CycleTime"].ToString();
                    txtSW.Text = dt.Rows[0]["Shotweight"].ToString();
                    TxtRW.Text = dt.Rows[0]["RunnerWeight"].ToString();
                    TxtCW.Text = dt.Rows[0]["Componentweight"].ToString();
                    TxtRc.Text = dt.Rows[0]["Runningcondition"].ToString();
                    TxtCompanyRef.Text = dt.Rows[0]["CompanyRefNo"].ToString();
                    TxtCoolNip.Text = dt.Rows[0]["CoolingNipples"].ToString();
                    TxtRing.Text    = dt.Rows[0]["Ring"].ToString();
                    TxtNozz.Text    = dt.Rows[0]["Nozzle"].ToString();
                    TxtRunner.Text  = dt.Rows[0]["RunnerType"].ToString();
                    TxtHotzone.Text = dt.Rows[0]["ZoneHotRunner"].ToString();
                    CmbEjc.Text     = dt.Rows[0]["Ejector"].ToString();
                    CmbAirEjc.Text  = dt.Rows[0]["AirEjection"].ToString();
                    CmbPulling.Text = dt.Rows[0]["CorePulling"].ToString();
                    CmbMtc.Text     = dt.Rows[0]["MTC"].ToString();
                    TxtLift.Text = dt.Rows[0]["liftingtype"].ToString();


                    //if (StrAction != "Save")
                    //{
                    //    TxtCompanyRef.Enabled = false;
                    //}
                    //else
                    //{
                    //    TxtCompanyRef.Enabled = true;
                    //}
                }
                         
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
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

        private void InsertTable(string Flagtype)
        {
            DataTable DtData = new DataTable();
        
            DataRow DRow=null;
        // DataRow DRow1=null;
            DataTable DtAllocate = new DataTable();
            Blayer BL = new Blayer();
           
            DtData.Columns.Add(new DataColumn("MouldNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("CavityType", typeof(String)));
            DtData.Columns.Add(new DataColumn("NoCavity", typeof(String)));
            DtData.Columns.Add(new DataColumn("BlockedCavity", typeof(String)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));
            

            DtData.Rows.Clear();
            for(int i=0;i<GrdCavity.Rows.Count-1;i++)
            {
                DRow = DtData.NewRow();
                DRow["MouldNo"] = txtMouldNo.Text;
                DRow["CavityType"] = GrdCavity.Rows[i].Cells[0].Value;
                DRow["NoCavity"] = GrdCavity.Rows[i].Cells[1].Value;
                DRow["BlockedCavity"] = GrdCavity.Rows[i].Cells[2].Value;
                DRow["SINO"] = i+1;
                DtData.Rows.Add(DRow);
            }

           

          
            //for(int j=0;j<GrdProduct.Rows.Count-1;j++)
            //{
            //  DataRow DRow1 = DtData1.NewRow();
            //    DRow1["MouldNo"] = txtMouldNo.Text;
            //    DRow1["CavityType"] = TxtCavityType.Text;
            //    DRow1["ItemCode"] = Convert.ToString(GrdProduct.Rows[j].Cells[0].Value);
            //    DRow1["Qty"] = Convert.ToString(GrdProduct.Rows[j].Cells[0].Value);
            //    DRow1["Qty"] = Convert.ToString(GrdProduct.Rows[j].Cells[0].Value);
            //    //OperationCode
            //    DRow1["SINO"]= j+1;
            //    DtData1.Rows.Add(DRow1);

            //}
            String Grade, Base, Core,OperationLocation;
            Grade = SW.SWGet_Name("GradeCode", "Tbl_GradeMaster", "GradeName", TxtGrade.Text);
            Base=SW.SWGet_Name("StandardCode", "Tbl_StandardMaster", "StandardName", txtbasematerial.Text);
            Core = SW.SWGet_Name("StandardCode", "Tbl_StandardMaster", "StandardName", txtcorematerial.Text);
            OperationLocation = SW.SWGet_Name("PartyCode", "Tbl_VendorHd", "PartyName", TxtOL.Text);

            dt = BL.InsertMould(txtMouldNo.Text,txtMouldName.Text,CmbMouldOwnedBy.Text,TxtNoofShot.Text,CmbMouldType.Text,TxtServiceFrequency.Text,SWOT_MFG.MdlAuto.StrUserName,
                Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy"), Flagtype, DtData, DtAllocate1, TxtMouldLife.Text, CboType.Text, TxtCustCode.Text, txtlastservice.Text, TxtNoofShotsOpen.Text, 
                txtmafcode.Text, txtmafDt.Text, cmbmaftype.Text, Base, 
                Core,TxtMouldsize.Text,TxtMouldWeight.Text,TxtTonnage.Text,Grade,
                TxtCy.Text, txtSW.Text, TxtRW.Text, TxtCW.Text, OperationLocation, TxtRc.Text, TxtCompanyRef.Text, TxtCoolNip.Text, TxtRing.Text, TxtNozz.Text, TxtRunner.Text,
                TxtHotzone.Text, CmbEjc.Text, CmbAirEjc.Text, CmbPulling.Text, CmbMtc.Text, TxtLift.Text);

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SetFunctionalrights("Production", "Mould Details");
                SW.SWFormButtonStatus(this, StrAction);
                StrAction = "Save";
                BtnSubmit.Text = "&Submit";
                txtMouldNo.ReadOnly = false;
                SW.SWCntrlsClear(this);
                GrdCavity.Rows.Clear();
                cmbmaftype.SelectedIndex = -1;
                GrdProduct.Rows.Clear();
                DtAllocate1.Rows.Clear();
                DtData1.Rows.Clear();
                FillGrid();
                CmbMouldOwnedBy.SelectedIndex = -1;
                CmbMouldType.SelectedIndex = -1;
                TxtRc.SelectedIndex = -1;
                CboType.SelectedIndex = -1;
                txtMouldNo.Focus();
                TxtCompanyRef.Enabled = true;
                CmbEjc.SelectedIndex = -1;
                CmbAirEjc.SelectedIndex = -1;
                CmbPulling.SelectedIndex = -1;
                CmbMtc.SelectedIndex = -1;
            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
        }

        private void FrmTool_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWGridColor(GrdOperation);
                SW.SWRowHeaderNo(GrdOperation);
                SW.SWGridColor(GrdCavity);
                SW.SWRowHeaderNo(GrdCavity);
                SW.SWGridColor(GrdProduct);
                SW.SWRowHeaderNo(GrdProduct);
                SW.SetFunctionalrights("Production", "Mould Details");
                SW.SWDatePicker(this);
                SW.SWFormButtonStatus(this, "");
                FillGrid();
                CmbManufacturer();
                txtMouldNo.Focus();
                DtData1 = new DataTable();
                DtData1.Columns.Add(new DataColumn("MouldNo", typeof(String)));
                DtData1.Columns.Add(new DataColumn("CavityType", typeof(String)));
                DtData1.Columns.Add(new DataColumn("ItemCode", typeof(String)));
                DtData1.Columns.Add(new DataColumn("Qty", typeof(String)));
                DtData1.Columns.Add(new DataColumn("OperationCode", typeof(String)));
                DtData1.Columns.Add(new DataColumn("SINO", typeof(int)));
                TxtCompanyRef.Enabled = true;
                TxtNozz.SelectedIndex = -1;
                TxtRunner.SelectedIndex = -1;
                CmbEjc.SelectedIndex = -1;
                CmbAirEjc.SelectedIndex = -1;
                CmbPulling.SelectedIndex = -1;
                CmbMtc.SelectedIndex = -1;

            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void FrmTool_KeyPress(object sender, KeyPressEventArgs e)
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

        private void FrmTool_FormClosing(object sender, FormClosingEventArgs e)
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
                    cmd.Dispose();
                    con.Close();
                    Environment.Exit(0);
                }
                SW.SetFunctionalrights("Production", "Mould Details");
                e.Cancel = true;
                SW.SWCallSave(this, "EXIT");
                SW.SWFormButtonStatus(this, "Exit");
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
                if (CmbMouldOwnedBy.Text == "Customer")
                {
                    if (TxtCustCode.Text == "")
                    {
                        MessageBox.Show("Customer Code Should not Empty");
                        return;
                    }
                }

                //TxtNozz.SelectedIndex = -1;
                //TxtRunner.SelectedIndex = -1;
                //CmbEjc.SelectedIndex = -1;
                //CmbAirEjc.SelectedIndex = -1;
                //CmbPulling.SelectedIndex = -1;
                //CmbMtc.SelectedIndex = -1;

                if (BtnSubmit.Text == "&Submit")
                {
                    //if (SW.ChkRepeatData("Tbl_MouldHt", "MouldNo", txtMouldNo.Text))
                    //{
                        StrAction = "Save";
                    //}
                }
                else
                {
                    StrAction = "Update";
                }
                if (SW.ValidateForm(this))
                {
                    if (SW.SWGridValidate(GrdCavity))
                    {
                        if (CheckInnerGrid() == false)
                        {
                            MessageBox.Show("Output Product Details Missing Kindly Check it.", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                            return;
                        }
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private bool CheckInnerGrid()
        {
            bool Chk = false;            
            DataTable Found = new DataTable();

            for (int i = 0; i < GrdCavity.Rows.Count - 1; i++)
            {
                if (DtAllocate1.Rows.Count > 0)
                {
                    Chk = false;
                    for (int l = 0; l < DtAllocate1.Rows.Count; l++)
                    {
                        if (GrdCavity.Rows[i].Cells[0].Value.ToString() == DtAllocate1.Rows[l]["CavityType"].ToString())
                        {
                            Chk = true;
                        }

                    }
                }
                else
                {
                    Chk = false;
                }
            }
            return Chk;
        }
        private void FillGrid()
        {
            GrdOperation.Rows.Clear();
            DataTable dt = new DataTable();
            dt = BL.SelectMould("", "Fill");
            int row = dt.Rows.Count;
            GrdOperation.Rows.Clear();
            for (int i = 0; i < row; i++)
            {
                GrdOperation.Rows.Add();
                GrdOperation.Rows[i].Cells[0].Value = dt.Rows[i]["MouldNo"].ToString();
                GrdOperation.Rows[i].Cells[1].Value = dt.Rows[i]["MouldName"].ToString();
            }           
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("Production", "Mould Details");
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    GrdCavity.Rows.Clear();
                    GrdProduct.Rows.Clear();
                    BtnSubmit.Text = "&Submit";
                    CmbMouldOwnedBy.SelectedIndex = -1;
                    CmbMouldType.SelectedIndex = -1;
                    CboType.SelectedIndex = -1;
                    cmbmaftype.SelectedIndex = -1;
                    TxtRc.SelectedIndex = -1;
                    StrAction = "Save";
                    FillGrid();
                    txtMouldNo.ReadOnly = false;
                    txtMouldNo.Focus();
                    DtAllocate1.Rows.Clear();
                    DtData1.Rows.Clear();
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
            try
            {
                TxtSToolCode.Clear();
                FillGrid();
                TxtSToolCode.Focus();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }           
        }

        private void GrdOperation_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdOperation.CurrentRow.Cells[0].Value) != "" || Convert.ToString(GrdOperation.CurrentRow.Cells[0].Value) != null)
                {
                    if (GrdOperation.CurrentCell.ColumnIndex == 2)
                    {
                        SW.SetFunctionalrights("Production", "Mould Details");
                        //FrmTool_Activated("", e);
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        txtMouldNo.Text = Convert.ToString(GrdOperation.CurrentRow.Cells[0].Value);
                        txtMouldName.Text = Convert.ToString(GrdOperation.CurrentRow.Cells[1].Value);
                        DisplayHeaderTable("SelectHt");
                        DisplayCavity("SelectCavityDt");
                        DisplayProduct("SelectProductDt");
                        TbTool.SelectedTab = Add;
                        txtMouldNo.ReadOnly = true;
                        SW.SWFormButtonStatus(this, "Update");
                        txtMouldName.Focus();
                        GrdCavity.BringToFront();
                        //TxtCompanyRef.ReadOnly = false;
                       
                    }
                    else if (GrdOperation.CurrentCell.ColumnIndex == 3)
                    {
                        SW.SetFunctionalrights("Production", "Mould Details");
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            StrAction = "Delete";
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.SelectMould(Convert.ToString(GrdOperation.CurrentRow.Cells[0].Value), "Delete");
                           // DeleteDtData = BL.SelectToolNew(Convert.ToString(GrdOperation.CurrentRow.Cells[0].Value), "Delete Machine");
                            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                            if (StrDeleteErrorResult == "547")
                            {
                                MessageBox.Show("Referance Key Error", SW.strCompanyName);
                            }
                            else if (StrDeleteErrorResult == "No Error")
                            {
                                MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                TxtSToolCode.Clear();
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
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdOperation_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdOperation);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdOperation_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdOperation);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
     
        private void TbTool_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbTool.SelectedTab.Text == "Edit")
                {
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    FillGrid();
                    SW.SetFunctionalrights("Production", "Mould Details");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    GrpCavity.BringToFront();
                    GrpCavity.Visible = true;
                    GrpProduct.Visible = false;
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        SW.SWCntrlsClear(this);
                        
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        GrdCavity.Rows.Clear();
                        GrdProduct.Rows.Clear();
                        BtnSubmit.Text = "&Submit";
                        CmbMouldOwnedBy.SelectedIndex = -1;
                        CmbMouldType.SelectedIndex = -1;
                        CboType.SelectedIndex = -1;
                        cmbmaftype.SelectedIndex = -1;
                        StrAction = "Save";
                        FillGrid();
                        txtMouldNo.ReadOnly = false;
                        txtMouldNo.Focus();
                        DtAllocate1.Rows.Clear();
                        DtData1.Rows.Clear();
                        GrpCavity.Visible = true;
                        GrpProduct.Visible = false;
                        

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

        private void TxtSToolCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Mould");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Mould");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSToolCode_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtSToolCode, lblEdit, 0);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSToolCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Mould");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Mould");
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

        private void TxtSToolCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Mould");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Mould");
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

        private void TxtSToolCode_Leave(object sender, EventArgs e)
        {
            try
            {
                lblEdit.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSToolCode_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSToolCode.Text != "")
                {
                    GrdOperation.Rows.Clear();
                    DataTable dt = new DataTable();
                    dt = BL.SelectMould(FrmView.listvar, "SelectHt");
                    int row = dt.Rows.Count;                  
                    for (int i = 0; i < row; i++)
                    {
                        GrdOperation.Rows.Add();
                        GrdOperation.Rows[i].Cells[0].Value = dt.Rows[i]["MouldNo"].ToString();
                        GrdOperation.Rows[i].Cells[1].Value = dt.Rows[i]["MouldName"].ToString();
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

        private void txtToolCode_Validated(object sender, EventArgs e)
        {
            try
            {
                //if (txtMouldNo.Text != "" && (BtnSubmit.Text == "&Submit"))
                //{
                //    if (SW.ChkRepeatData("Tbl_MouldHt", "MouldNo", txtMouldNo.Text) == false)
                //    {
                //        txtMouldNo.Text = "";
                //        txtMouldNo.Focus();
                //    }
                //}
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtToolCode_Leave(object sender, EventArgs e)
        {

            try
            {
                if (txtMouldNo.Text != "" && (BtnSubmit.Text == "&Submit"))
                {
                    if (SW.ChkRepeatData("Tbl_MouldHt", "MouldNo", txtMouldNo.Text) == false)
                    {
                        txtMouldNo.Text = "";
                        txtMouldNo.Focus();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CboToolType_KeyDown(object sender, KeyEventArgs e)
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CboToolType_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmTool_Activated(object sender, EventArgs e)
        {
            try
            {
                //String Temp = "";
                //Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAdmin", "Parent", "Customer Work Order", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                //if (Temp == "")
                //{
                //    MdlAuto.StrUpate = "1";
                //}
                //else
                //{
                //    MdlAuto.StrUpate = "1";
                //}
                //String Temp1 = "";
                //Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAdmin", "Parent", "Customer Work Order", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                //if (Temp1 == "")
                //{
                //    MdlAuto.StrDelete = "0";
                //}
                //else
                //{
                //    MdlAuto.StrDelete = "1";
                //}

                MdlAuto.StrUpate = "1";
                MdlAuto.StrDelete = "1";
                
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdProduct_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdProduct, 0, 13);
                }
                if ((int)e.KeyCode == keyCode)
                {
                    if (GrdProduct.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("Part");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Mould");
                        FrmV.Show(this);
                    }
                    if (GrdProduct.CurrentCell.ColumnIndex == 3)
                    {
                        Callsearch("Operation");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Mould");
                        FrmV.Show(this);
                    }
                }
                else if (e.KeyCode == Keys.F2)
                {
                    SW.STRowDelete(GrdProduct);
                }
                else if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdProduct.Rows.Insert(GrdProduct.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GrdProduct);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdProduct_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    if (GrdProduct.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("Part");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Mould");
                        FrmV.Show(this);
                    }
                    if (GrdProduct.CurrentCell.ColumnIndex == 3)
                    {
                        Callsearch("Operation");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Mould");
                        FrmV.Show(this);
                    }
                }
                Total();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdProduct_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdProduct.CurrentCell.ColumnIndex == 0)
                {
                    lblHelp.Visible = true;
                    LblInsRow.Visible = true;
                    LblDelRow.Visible = true;
                }
                if (GrdProduct.CurrentCell.ColumnIndex == 1)
                {
                    lblHelp.Visible = true;
                }
                if (GrdProduct.CurrentCell.ColumnIndex == 8)
                {
                    if (Convert.ToString(GrdProduct.CurrentRow.Cells[0].Value) != "")
                    {
                        lblHelp.Visible = true;
                    }
                }
                LblInsRow.Visible = true;
                if (GrdProduct.RowCount > 1)
                {
                    LblDelRow.Visible = true;
                }
                else
                {
                    LblDelRow.Visible = false;
                }
                Total();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdProduct_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdProduct.CurrentCell.ColumnIndex == 0)
                {
                    lblHelp.Visible = true;
                    LblInsRow.Visible = true;
                    LblDelRow.Visible = true;
                }
                if (GrdProduct.CurrentCell.ColumnIndex == 1)
                {
                    lblHelp.Visible = true;
                }
                if (GrdProduct.CurrentCell.ColumnIndex == 8)
                {
                    if (Convert.ToString(GrdProduct.CurrentRow.Cells[0].Value) != "")
                    {
                        lblHelp.Visible = true;
                    }
                }
                LblInsRow.Visible = true;
                if (GrdProduct.RowCount > 1)
                {
                    LblDelRow.Visible = true;
                }
                else
                {
                    LblDelRow.Visible = false;
                }
                if (!string.IsNullOrEmpty(TxtTotalCavity.Text))
                {
                    Double qty = Convert.ToDouble(TxtTotalCavity.Text);
                    for (int i = 0; i < GrdProduct.Rows.Count - 1; i++)
                    {
                        if (Convert.ToDouble(GrdProduct.Rows[i].Cells[2].Value) != 0.00)
                        {
                            if (qty < Convert.ToDouble(GrdProduct.Rows[i].Cells[2].Value))
                            {
                                MessageBox.Show("Given Qty Exceeds Total Cavity Qty::" + qty, SW.strCompanyName);
                                GrdProduct.Rows[i].Cells[2].Value = 0.00;
                                return;
                            }
                        }

                    }
                }


                Total();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdProduct_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            //try
            //{
            //    if (GrdProduct.CurrentCell.ColumnIndex == 0)
            //    {
            //        Callsearch("Part");
            //        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Mould");
            //        FrmV.Show(this);
            //    }            
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void GrdCavity_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if ((int)e.KeyCode == (int)Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdCavity, 0, 13);
                }
                else if ((int)e.KeyCode == (int)Keys.F2)
                {
                    SW.STRowDelete(GrdCavity);
                }
                else if ((int)e.KeyCode == (int)Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdCavity.Rows.Insert(GrdCavity.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GrdCavity);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdProduct_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdProduct);
        }

        private void GrdProduct_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdProduct);
        }

        private void GrdCavity_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdCavity);
        }

        private void GrdCavity_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdCavity);
        }

        private void TxtServiceFrequency_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.NumbersOnly(Convert.ToString(TxtServiceFrequency.Text), e);
        }

        private void TxtNoofShots_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.NumbersOnly(Convert.ToString(TxtNoofShotsOpen.Text), e);
        }

        private void CmbMouldOwnedBy_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void CmbMouldType_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtMouldLife_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.NumbersOnly(Convert.ToString(TxtMouldLife.Text), e);
        }

        private void GrdCavity_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

            if (GrdCavity.CurrentCell.ColumnIndex == 3)
            {
                GrpCavity.Visible = false;
                GrpProduct.Visible = true;
                TxtCavityType.Text = Convert.ToString(GrdCavity.CurrentRow.Cells[0].Value);
                TxtTotalCavity.Text = Convert.ToString(Convert.ToDouble(GrdCavity.CurrentRow.Cells[1].Value) - Convert.ToDouble(GrdCavity.CurrentRow.Cells[2].Value));

                if (ChkInnerData(DtData1, "DtData1", TxtCavityType.Text) == true)
                {
                    FillInnerGrid(DtData1, "DtData1");
                }
                Total();
            }
        }
        private bool ChkInnerData(DataTable DataTab, String st, string RetCode)
        {

            bool ChkInnerData = false;

            if (Convert.ToString(GrdCavity.CurrentRow.Cells[0].Value) != String.Empty)
            {
                String str = null;
                str = DataTab.ToString();
                if (st == "DtData1")
                {                   
                    int inti = 0;
                    int intj = 0;
                    intj = DataTab.Rows.Count;
                    int intr = 0;
                    intr = 0;

                    for (inti = 0; inti <= intj - 1; inti++)
                    {
                        if (((DtData1.Rows[inti]["MouldNo"].ToString() == txtMouldNo.Text ) & (DtData1.Rows[inti]["CavityType"].ToString() == RetCode)))
                        {

                            ChkInnerData = true;
                            intr += 1;
                        }
                    }
                }
            }

            return ChkInnerData;

        }
        private void FillInnerGrid(DataTable DataTab2, String st)
        {
            try
            {

                if (Convert.ToString(GrdCavity.CurrentRow.Cells[0].Value) != String.Empty)
                {
                    String str = null;
                    str = DataTab2.ToString();
                    if (st == "DtData1")
                    {
                
                        GrdProduct.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab2.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ((DtData1.Rows[inti]["MouldNo"].ToString() == txtMouldNo.Text && (DtData1.Rows[inti]["CavityType"].ToString() == TxtCavityType.Text)))
                            {
                                GrdProduct.Rows.Add();
                                GrdProduct.Rows[intr].Cells[0].Value = DataTab2.Rows[inti]["ItemCode"].ToString();
                                GrdProduct.Rows[intr].Cells[1].Value = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", DataTab2.Rows[inti]["ItemCode"].ToString());
                                GrdProduct.Rows[intr].Cells[2].Value = DataTab2.Rows[inti]["Qty"].ToString();
                                GrdProduct.Rows[intr].Cells[3].Value = DataTab2.Rows[inti]["OperationCode"].ToString();
                                GrdProduct.Rows[intr].Cells[4].Value = SW.SWGet_Name("OperationName", "Tbl_operation", "OperationCode", DataTab2.Rows[inti]["OperationCode"].ToString());
                                intr += 1;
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

        private void BtOkRej_Click(object sender, EventArgs e)
        {

            


        }


        private void InnerDataDel(DataTable DT1)
        {
            try
            {
                String Mould = txtMouldNo.Text;
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData1.Rows[j - 1]["MouldNo"].ToString() == Mould) && (DtData1.Rows[j - 1]["CavityType"].ToString() == TxtCavityType.Text))
                        {
                            DtData1.Rows.Remove(DtData1.Rows[j - 1]);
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

        private void txtMouldNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("MouldItem");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Mould");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtMouldNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("MouldItem");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Mould");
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

        private void txtMouldNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("MouldItem");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Mould");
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

        private void BtnOk_Click(object sender, EventArgs e)
        {
            try
            {
               
                InnerDataDel(DtData1);
                Double qty = Convert.ToDouble(TxtTotalCavity.Text);
                Double count = 0.0;
                Double a = 0.0;
                
                for (int i = 0; i < GrdProduct.RowCount - 1; i++)
                {
                    DRow1 = DtData1.NewRow();
                    DRow1["MouldNo"] = txtMouldNo.Text;
                    DRow1["CavityType"] = TxtCavityType.Text;
                    DRow1["ItemCode"] = Convert.ToString(GrdProduct.Rows[i].Cells[0].Value);
                    DRow1["Qty"] = Convert.ToString(GrdProduct.Rows[i].Cells[2].Value);
                    DRow1["OperationCode"] = Convert.ToString(GrdProduct.Rows[i].Cells[3].Value);
                    DRow1["SINO"] = Convert.ToInt32(i + 1);
                    DtData1.Rows.Add(DRow1);
                    DtAllocate1 = DtData1;
                }
                GrdProduct.Rows.Clear();
                GrpProduct.Visible = false;
                GrpCavity.Visible = true;
            Skip:
                return;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        public void InnerData()
        {
            try
            {

                InnerDataDel(DtData1);
                Double qty = Convert.ToDouble(TxtTotalCavity.Text);
                Double count = 0.0;
                Double a = 0.0;

                //for (int i = 0; i < GrdProduct.Rows.Count - 1; i++)
                //{
                //    if (qty -Convert.ToDouble(GrdProduct.Rows[i].Cells[2].Value)!= 0 )
                //    {
                //        MessageBox.Show("Total Quantity mismatch with Total Cavity Qty::" + qty, SW.strCompanyName);
                //        return;
                //    }

                //}

                //if (qty < count)
                //{
                //    MessageBox.Show("Total Quantity mismatch with Total Cavity Qty::" + qty, SW.strCompanyName);
                //    return;
                //}

                for (int i = 0; i < GrdProduct.RowCount - 1; i++)
                {
                    DRow1 = DtData1.NewRow();
                    DRow1["MouldNo"] = txtMouldNo.Text;
                    DRow1["CavityType"] = TxtCavityType.Text;
                    DRow1["ItemCode"] = Convert.ToString(GrdProduct.Rows[i].Cells[0].Value);
                    if (GrdProduct.Rows[i].Cells[2].Value == "" || GrdProduct.Rows[i].Cells[2].Value == null)
                    {
                        DRow1["Qty"] = "0.00";
                    }
                    else
                    {
                        DRow1["Qty"] = Convert.ToString(GrdProduct.Rows[i].Cells[2].Value);
                    }
                    DRow1["OperationCode"] = Convert.ToString(GrdProduct.Rows[i].Cells[3].Value);
                    DRow1["SINO"] = Convert.ToInt32(i + 1);
                    DtData1.Rows.Add(DRow1);
                    DtAllocate1 = DtData1;
                }
                GrdProduct.Rows.Clear();
                GrpProduct.Visible = false;
                GrpCavity.Visible = true;
            Skip:
                return;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void Btncan_Click(object sender, EventArgs e)
        {
            InnerData();
            GrdProduct.Rows.Clear();
            GrpProduct.Visible = false;
            GrpCavity.Visible = true;
            
        }

        private void GrdProduct_DoubleClick(object sender, EventArgs e)
        {
            if (GrdProduct.CurrentCell.ColumnIndex == 0)
            {
                Callsearch("Part");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Mould");
                FrmV.Show(this);
            }
            if (GrdProduct.CurrentCell.ColumnIndex == 3)
            {
                Callsearch("Operation");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Mould");
                FrmV.Show(this);
            }
            Total();
        }
        private void Total()
        {
            Double Qty = 0.00;
              for (int i = 0; i < GrdProduct.Rows.Count - 1; i++)
                {
                    Qty = Qty+Convert.ToDouble(GrdProduct.Rows[i].Cells[2].Value);
                   
                }
              TxtTotalQty.Text = Qty.ToString();
        }

        private void CmbMouldOwnedBy_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (CmbMouldOwnedBy.Text == "Customer")
            {
                LblCust.Visible = true;
                TxtCustCode.Visible = true;
                TxtCustName.Visible = true;
                
            }
            else
            {
                LblCust.Visible = false;
                TxtCustCode.Visible = false;
                TxtCustName.Visible = false;
            }
        }

        private void TxtCustCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Customer");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Mould");
            FrmV.Show(this);
        }

        //private void TxtCustCode_Enter(object sender, EventArgs e)
        //{
        //    LblCHelp.Visible = true;
        //}

        //private void TxtCustCode_Leave(object sender, EventArgs e)
        //{
        //    LblCHelp.Visible = false;
        //}

        private void TxtCustCode_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Customer");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Mould");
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

        private void TxtCustCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Customer");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Mould");
                FrmV.Show(this);
            }
            e.Handled = true;
        }

        private void GrdCavity_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            if (GrdCavity.CurrentCell.ColumnIndex == 2)
            {
                for (int i = 0; i < GrdCavity.Rows.Count - 1; i++)
                {
                    if (Convert.ToDouble(GrdCavity.Rows[i].Cells[2].Value) > Convert.ToDouble(GrdCavity.Rows[i].Cells[1].Value))
                    {
                        GrdCavity.Rows[i].Cells[2].Value = "0.00";
                        MessageBox.Show("Blocked Cavity is Greather than No of Cavity");
                    }
                }
            }
        }

        private void GrdCavity_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (GrdCavity.CurrentCell.ColumnIndex == 2)
            {
                for (int i = 0; i < GrdCavity.Rows.Count - 1; i++)
                {
                    if (Convert.ToDouble(GrdCavity.Rows[i].Cells[2].Value) > Convert.ToDouble(GrdCavity.Rows[i].Cells[1].Value))
                    {
                        GrdCavity.Rows[i].Cells[2].Value = "0.00";
                        MessageBox.Show("Blocked Cavity is Greather than No of Cavity");
                    }
                }
            }
        }

        private void GrdCavity_CellEndEdit(object sender, DataGridViewCellEventArgs e)
        {
            if (GrdCavity.CurrentCell.ColumnIndex == 2)
            {
                for (int i = 0; i < GrdCavity.Rows.Count - 1; i++)
                {
                    if (Convert.ToDouble(GrdCavity.Rows[i].Cells[2].Value) > Convert.ToDouble(GrdCavity.Rows[i].Cells[1].Value))
                    {
                        GrdCavity.Rows[i].Cells[2].Value = "0.00";
                        MessageBox.Show("Blocked Cavity is Greather than No of Cavity");
                    }
                }
            }
        }

        private void groupBox2_Enter(object sender, EventArgs e)
        {

        }

        private void dateTimePicker1_ValueChanged(object sender, EventArgs e)
        {
            txtlastservice.Text = dateTimePicker1.Text;
        }

        private void DTP2_ValueChanged(object sender, EventArgs e)
        {
            txtmafDt.Text = DTP2.Text;
        }
        public void CmbManufacturer()
        {
            DataTable dt = new DataTable();
            dt = BL.SelectMould("", "Manufacture");
            if(dt.Rows.Count>0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    cmbmaftype.Items.Add(dt.Rows[i]["MouldName"].ToString());
                }

            }
        }

        private void txtmafby_DoubleClick(object sender, EventArgs e)
        {
            try
            {
            Callsearch("Vendor");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Mould");
            FrmV.Show(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtmafby_Click(object sender, EventArgs e)
        {
            
        }

        private void txtmafby_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Vendor");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Mould");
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

        private void txtmafby_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Vendor");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Mould");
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

        private void txtmafby_Enter(object sender, EventArgs e)
        {
            label19.Visible = true;
        }

        private void txtmafby_Leave(object sender, EventArgs e)
        {
            label19.Visible = false;
        }

        private void GrpCavity_Enter(object sender, EventArgs e)
        {

        }

        private void txtmafDt_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        e.Handled = true;
                        SW.SWDate(keyascii, txtmafDt);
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

        private void txtlastservice_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        e.Handled = true;
                        SW.SWDate(keyascii, txtlastservice);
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

        private void TxtNoofShot_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.NumbersOnly(Convert.ToString(TxtNoofShotsOpen.Text), e);
        }

        private void TxtGrade_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Grade");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Mould");
            FrmV.Show(this);
        }

        private void TxtGrade_Enter(object sender, EventArgs e)
        {
            LblGrade.Visible = true;
        }

        private void TxtGrade_Leave(object sender, EventArgs e)
        {
            LblGrade.Visible = false;
        }

        private void TxtGrade_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Grade");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Mould");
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

        private void TxtGrade_KeyPress(object sender, KeyPressEventArgs e)
        {

            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Grade");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Mould");
                FrmV.Show(this);
            }
            e.Handled = true;
        }

        private void txtbasematerial_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Standard");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Mould");
            FrmV.Show(this);

        }

        private void txtbasematerial_Enter(object sender, EventArgs e)
        {
            lblbase.Visible = true;
        }

        private void txtbasematerial_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Standard");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Mould");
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

        private void txtbasematerial_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Standard");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Mould");
                FrmV.Show(this);
            }
            e.Handled = true;

        }

        private void txtbasematerial_Leave(object sender, EventArgs e)
        {
            lblbase.Visible = false;
        }

        private void txtcorematerial_Enter(object sender, EventArgs e)
        {
            lblcore.Visible = true;
        }

        private void txtcorematerial_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Core");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Mould");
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

        private void txtcorematerial_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Core");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Mould");
                FrmV.Show(this);
            }
            e.Handled = true;
        }

        private void txtcorematerial_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Core");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Mould");
            FrmV.Show(this);
        }

        private void txtcorematerial_Leave(object sender, EventArgs e)
        {
            lblcore.Visible = true;
        }

        private void TxtCompanyRef_Leave(object sender, EventArgs e)
        {
            if (StrAction == "Save")
            {
                if (TxtCompanyRef.Text != "")
                {
                    if (SW.ChkRepeatData("tbl_mouldht", "CompanyRefNo", TxtCompanyRef.Text))
                    {

                    }
                    else
                    {
                        TxtCompanyRef.Clear();
                        TxtCompanyRef.Focus();
                    }

                }
            }
        }

        private void TxtOL_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("OperationLocation");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Mould");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtOL_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("OperationLocation");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Mould");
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

        private void TxtOL_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("OperationLocation");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Mould");
                FrmV.Show(this);
            }
            e.Handled = true;
        }

        private void TxtOL_Enter(object sender, EventArgs e)
        {
            label27.Visible = true;
        }

        private void TxtOL_Leave(object sender, EventArgs e)
        {
            label27.Visible = false;
        }

        private void TxtHotzone_TextChanged(object sender, EventArgs e)
        {
            if (TxtRunner.Text == "Hot")
            {
                TxtHotzone.ReadOnly = false;
            }
            else
            {
                TxtHotzone.ReadOnly = true;
            }
        }

        private void TxtHotzone_Enter(object sender, EventArgs e)
        {
            if (TxtRunner.Text == "Hot")
            {
                TxtHotzone.ReadOnly = false;
            }
            else
            {
                TxtHotzone.ReadOnly = true;
            }
        }

        private void TxtHotzone_KeyDown(object sender, KeyEventArgs e)
        {
             if (TxtRunner.Text == "Hot")
            {
                TxtHotzone.ReadOnly = false;
            }
            else
            {
                TxtHotzone.ReadOnly = true;
            }
        }

        private void TxtRunner_SelectedIndexChanged(object sender, EventArgs e)
        {

        }


    }
}
              
 
    

