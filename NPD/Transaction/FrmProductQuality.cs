using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;
using C1.Win.C1FlexGrid;

namespace SWOT_MFG
{
    public partial class FrmProductQuality : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        int _intIncNo;
        String StrAction, ErrorResult, TmpInc;
        DataTable dt = new DataTable();
        int IncNo;
        int i;

        public FrmProductQuality()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
            TxtPreparedBy.Text = MdlAuto.StrUserName;
        }

        private void FrmProductQuality_Load(object sender, EventArgs e)
        {
            try
            {
                GrdFill();
                GrdDetails();
                GrdUpdate();

                SW.SWRowHeaderNocomp1(GrdMSABias);
                SW.SWRowHeaderNoComp(FlxGrdBias);
                SW.SWRowHeaderNoComp(FlxGrdDoc);
                
              

                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                //AutoGen();
                CodeGen();
                FillGrid();
               
                TxtLocationCode.Focus();
                GrdMSABias[0, 0] = "SI.No";
                GrdMSABias[1, 0] = "SI.No";
                GrdMSABias.Cols[0].AllowMerging = true;
                GrdMSABias.Cols[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                TxtPreparedBy.Text = MdlAuto.StrUserName;

                SW.SWRowHeaderNocomp1(GrdMSABias);
                SW.SWRowHeaderNoComp(FlxGrdBias);
                SW.SWRowHeaderNoComp(FlxGrdDoc);


            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                //BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmProductQuality_FormClosing(object sender, FormClosingEventArgs e)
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
             
                SW.SetFunctionalrights("TS", "Process Input");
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

        private void CodeGen()
        {
            if (BtnSubmit.Text == "&Submit")
            {
                _intIncNo = SW.SWGetMaxCode("Tbl_ProductQualityHt", "IncNo", "LocationCode", "Accyear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
                TxtEntryNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo));
                TmpInc = Convert.ToString(String.Format("{0:D5}", _intIncNo));
                TxtEntryNo.Text = TmpInc.ToString();
                TxtEntryDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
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
            DataTable DtData1 = new DataTable();
            DataTable DtData2 = new DataTable();
          
            DataTable DtAllocate = new DataTable();
            DataTable DtAllocate1 = new DataTable();
            DataTable DtAllocate2 = new DataTable();
          
            String com = TxtLocationCode.Text + TxtEntryNo.Text + '/' + TxtAccYear.Text;
            DataRow DRow = null;
            DataRow DRow1 = null;
            DataRow DRow2 = null;
            DataRow DRow3 = null;
           
            DtData.Columns.Add(new DataColumn("EntryNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("Characteristics", typeof(string)));
            DtData.Columns.Add(new DataColumn("Requirement", typeof(string)));
            DtData.Columns.Add(new DataColumn("Requirement1", typeof(string)));
            DtData.Columns.Add(new DataColumn("Actual", typeof(string)));
            DtData.Columns.Add(new DataColumn("Actual1", typeof(string)));
            DtData.Columns.Add(new DataColumn("Remarks", typeof(string)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));

            for (int i = 1; i < GrdMSABias.Rows.Count - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["EntryNo"] = Convert.ToString(com);
                DRow["Characteristics"] = Convert.ToString(GrdMSABias[i + 1, 1]);
                DRow["Requirement"] = Convert.ToString(GrdMSABias[i + 1, 2]);
                DRow["Requirement1"] = Convert.ToString(GrdMSABias[i + 1, 3]);
                DRow["Actual"] = Convert.ToString(GrdMSABias[i + 1, 4]);
                DRow["Actual1"] = Convert.ToString(GrdMSABias[i + 1, 5]);
                DRow["Remarks"] = Convert.ToString(GrdMSABias[i + 1, 6]);
                DRow["SINo"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }

           
            DtData1.Columns.Add(new DataColumn("EntryNo", typeof(String)));
            DtData1.Columns.Add(new DataColumn("InitialProduction", typeof(String)));
            DtData1.Columns.Add(new DataColumn("AnyDeviation", typeof(String)));
            DtData1.Columns.Add(new DataColumn("Description", typeof(String)));



            for (int i = 0; i < FlxGrdBias.Rows.Count - 1; i++)
            {
                DRow1 = DtData1.NewRow();
                DRow1["EntryNo"] = Convert.ToString(com);
                DRow1["InitialProduction"] = Convert.ToString(FlxGrdBias[i + 1, 1]);
                DRow1["AnyDeviation"] = Convert.ToString(FlxGrdBias[i + 1, 2]);
                DRow1["Description"] = Convert.ToString(FlxGrdBias[i + 1, 3]);
                DtData1.Rows.Add(DRow1);
                DtAllocate1 = DtData1;


            }
            
            DtData2.Columns.Add(new DataColumn("EntryNo", typeof(String)));
            DtData2.Columns.Add(new DataColumn("GeneralDocument", typeof(String)));
            DtData2.Columns.Add(new DataColumn("CompDate", typeof(String)));
            DtData2.Columns.Add(new DataColumn("Remarks", typeof(String)));
           DtData2.Columns.Add(new DataColumn("SINO", typeof(int)));


           for (int i = 0; i < FlxGrdDoc.Rows.Count - 1; i++)
            {
                DRow2 = DtData2.NewRow();
                DRow2["EntryNo"] = Convert.ToString(com);
                DRow2["GeneralDocument"] = Convert.ToString(FlxGrdDoc[i + 1, 1]);
                DRow2["CompDate"] = Convert.ToString(FlxGrdDoc[i + 1, 2]);
                DRow2["Remarks"] = Convert.ToString(FlxGrdDoc[i + 1, 3]);
                DRow2["SINo"] = Convert.ToInt32(i + 1);
                DtData2.Rows.Add(DRow2);
                DtAllocate2 = DtData2;
            }




           DtInsert = BL.ProductQuality(TxtLocationCode.Text, com.ToString(), TxtPartNo.Text, TmpInc, TxtAccYear.Text, TxtCustomer.Text, CmbRequired.Text, CmbApproved.Text,
               TxtApprovalDt.Text, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), SWOT_MFG.MdlAuto.StrUserName, FlagType, DtAllocate, DtAllocate1, DtAllocate2, TxtApprovedBy.Text);

            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                DtData.Rows.Clear();
                
                GrdMSABias.Rows.Count = 2;
                FlxGrdBias.Rows.Count = 1;
                FlxGrdDoc.Rows.Count = 1;
                GrdFill();
                GrdDetails();
                GrdUpdate();
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                TxtLocationCode.Focus();
                FillGrid();
                CodeGen();
                TxtPreparedBy.Text = MdlAuto.StrUserName;

                //GrdMSABias.Clear();
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }

        private void FillGrid()
        {
            GrdEditMSABIAS.Rows.Count = 1;
            DataSet DS = new DataSet();
            DS = BL.SelectProductQuality("", "Fill");
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GrdEditMSABIAS.Rows.Add();
                    //GrdEditMSABIAS.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["EntryNo"].ToString();
                    GrdEditMSABIAS[i + 1, 1] = DS.Tables[0].Rows[i]["EntryNo"].ToString();
                    GrdEditMSABIAS[i + 1, 2] = DS.Tables[0].Rows[i]["PartNo"].ToString();
                    GrdEditMSABIAS[i + 1, 3] = SW.SWGet_Name("ItemName","Tbl_ItemHd","ItemCode",DS.Tables[0].Rows[i]["PartNo"].ToString());
                    GrdEditMSABIAS[i + 1, 4] = DS.Tables[0].Rows[i]["CustomerCode"].ToString();
                    GrdEditMSABIAS[i + 1, 5] = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", DS.Tables[0].Rows[i]["CustomerCode"].ToString());
               }
            }
            SW.SWRowHeaderNoComp(GrdEditMSABIAS);
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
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
                if (TxtCustomer.Text == "")
                {
                    MessageBox.Show("CustomerCode Should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtCustomer.Focus();
                    return;
                }
                else
                {
                    //if (SW.ValidateForm(this))
                    //{
                        if (SW.SWFlxGridValidate(GrdMSABias))
                        {
                            if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                ChangeRecord(StrAction);
                            }
                        }
                    }
                }
            //}

            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                TxtSEntryNo.Clear();
                FillGrid();
                TxtSEntryNo.Focus();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
            SW.SWRowHeaderNoComp(GrdEditMSABIAS);
        }

        public void DisplayHeaderTable(String EntryNo)
        {
            DataSet DS = new DataSet();
            DS = BL.SelectProductQuality(EntryNo, "SelectHd");
            if (DS.Tables[0].Rows.Count > 0)
            {
                if (Convert.ToString(DS.Tables[0].Rows[0]["EntryDate"]) == "")
                {
                    TxtEntryDate.Text = "";
                }
                else
                {
                    TxtEntryDate.Text = Convert.ToDateTime(DS.Tables[0].Rows[0]["EntryDate"]).ToString("dd/MM/yyyy");
                }
                 TxtPartNo.Text = DS.Tables[0].Rows[0]["PartNo"].ToString();
                 TxtPartName.Text = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", DS.Tables[0].Rows[i]["PartNo"].ToString());
                TxtCustomer.Text = DS.Tables[0].Rows[0]["CustomerCode"].ToString();
                TxtCustomerName.Text = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", DS.Tables[0].Rows[i]["CustomerCode"].ToString());
                TxtLocationCode.Text = DS.Tables[0].Rows[0]["LocationCode"].ToString();
                TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                TxtAccYear.Text = DS.Tables[0].Rows[0]["Accyear"].ToString();
                CmbRequired.Text = DS.Tables[0].Rows[0]["Required"].ToString();
                CmbApproved.Text = DS.Tables[0].Rows[0]["Approved"].ToString();

                if (Convert.ToString(DS.Tables[0].Rows[0]["ApprovalDate"]) == "")
                {
                    TxtApprovalDt.Text = "";
                }
                else
                {
                    TxtApprovalDt.Text = Convert.ToDateTime(DS.Tables[0].Rows[0]["ApprovalDate"]).ToString("dd/MM/yyyy");
                }
                TxtApprovedBy.Text = DS.Tables[0].Rows[0]["ApprovedBy"].ToString();
                

            }
        }

        public void DisplayDtTable(String EntryNo)
        {
            GrdMSABias.Rows.Count = 2;
            DataSet DS = new DataSet();
            DS = BL.SelectProductQuality(EntryNo, "SelectDt");
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                   GrdMSABias.Rows.Add();
                    GrdMSABias[i + 2, 1] = DS.Tables[0].Rows[i]["Characteristics"].ToString();
                    GrdMSABias[i + 2, 2] = DS.Tables[0].Rows[i]["Requirement"].ToString();
                    GrdMSABias[i + 2, 3] = DS.Tables[0].Rows[i]["Requirement1"].ToString();
                    GrdMSABias[i + 2, 4] = DS.Tables[0].Rows[i]["Actual"].ToString();
                    GrdMSABias[i + 2, 5] = DS.Tables[0].Rows[i]["Actual1"].ToString();
                    GrdMSABias[i + 2, 6] = DS.Tables[0].Rows[i]["Remarks"].ToString();

                }
            }
            SW.SWRowHeaderNocomp1(GrdMSABias);
        }

        public void DisplayDtTable1(String EntryNo)
        {
            FlxGrdBias.Rows.Count = 1;
            DataSet DS = new DataSet();
            DS = BL.SelectProductQuality(EntryNo, "SelectProcess");
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                   FlxGrdBias.Rows.Add();
                    FlxGrdBias[i + 1, 1] = DS.Tables[0].Rows[i]["InitialProduction"].ToString();
                    FlxGrdBias[i + 1, 2] = DS.Tables[0].Rows[i]["AnyDeviation"].ToString();
                    FlxGrdBias[i + 1, 3] = DS.Tables[0].Rows[i]["Description"].ToString();
                   
                }
            }
            SW.SWRowHeaderNoComp(FlxGrdBias);
        }


        public void DisplayDtTable2(String EntryNo)
        {
            FlxGrdDoc.Rows.Count = 1;
            DataSet DS = new DataSet();
            DS = BL.SelectProductQuality(EntryNo, "SelectInput");
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    FlxGrdDoc.Rows.Add();
                    FlxGrdDoc[i + 1, 1] = DS.Tables[0].Rows[i]["GeneralDocument"].ToString();
                    FlxGrdDoc[i + 1, 2] = DS.Tables[0].Rows[i]["CompDate"].ToString();
                    FlxGrdDoc[i + 1, 3] = DS.Tables[0].Rows[i]["Remarks"].ToString();

                }
            }
            SW.SWRowHeaderNoComp(FlxGrdDoc);
        }

        private void TxtCustomer_TextChanged(object sender, EventArgs e)
        {

        }

        private void FrmProductQuality_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
               
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
              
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

        private void TxtSEntryNo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSEntryNo.Text != "")
                {
                    GrdEditMSABIAS.Rows.Count = 1;
                    DataSet DS = new DataSet();
                    DS = BL.SelectProductQuality(TxtSEntryNo.Text, "SelectHd");
                    int row = DS.Tables[0].Rows.Count;
                    if (row > 0)
                    {
                        for (int i = 0; i < row; i++)
                        {
                            GrdEditMSABIAS.Rows.Add();
                            GrdEditMSABIAS[i + 1, 1] = DS.Tables[0].Rows[i]["EntryNo"].ToString();
                            GrdEditMSABIAS[i + 1, 2] = DS.Tables[0].Rows[i]["PartNo"].ToString();
                            GrdEditMSABIAS[i + 1, 3] = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", DS.Tables[0].Rows[i]["PartNo"].ToString());
                            GrdEditMSABIAS[i + 1, 4] = DS.Tables[0].Rows[i]["CustomerCode"].ToString();
                            GrdEditMSABIAS[i + 1, 5] = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", DS.Tables[0].Rows[i]["CustomerCode"].ToString());

                        }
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

                        SW.SWComSearch("select distinct LocationCode,Locationname from Tbl_Location", "Location", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "Part":
                        SW.SWComSearch("select distinct b.ItemCode,a.ItemName,b.CustomerCode,c.CustomerName from Tbl_ItemHd a, Tbl_NpdPartMaster b, Tbl_CustomerHt c where a.ItemCode=b.ItemCode and b.CustomerCode=c.CustomerCode and b.ItemCode not in (Select distinct d.PartNo from  Tbl_ProductQualityHt d where b.ItemCode=d.PartNo)", "Part", "b.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Asc", "b.CustomerCode", "Customer Code", "c.CustomerName", "Customer Name", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Entry":
                        SW.SWComSearch("select distinct EntryNo,EntryDate from Tbl_ProductQualityHt ", "Entry", "EntryNo", "EntryDate", this, "", "Entry No", "Entry Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "ApprovedBy":
                        SW.SWComSearch("select distinct EmployeeCode,EmployeeName from Tbl_EmployeeMaster ", "ApprovedBy", "EmployeeCode", "EmployeeName", this, "", "Employee Code", "Employee Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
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
                        TxtLocationCode.Text = FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar;
                        break;

                    case "Entry":
                        TxtSEntryNo.Text = FrmView.listvar;
                        break;
                    case "Part":
                        TxtPartNo.Text = FrmView.listvar;
                        TxtPartName.Text = FrmView.ListSubVar;
                        TxtCustomer.Text = FrmView.ListSubVar1;
                        TxtCustomerName.Text = FrmView.ListSubVar2;
                        break;
                    //case "Customer":
                    //    TxtCustomer.Text = FrmView.listvar;
                    //    TxtCustomerName.Text = FrmView.ListSubVar;
                    //    break;

                    case "ApprovedBy":
                        TxtApprovedBy.Text = FrmView.ListSubVar;
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductQuality");
                    FrmV.Show(this);

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductQuality");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductQuality");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtPartNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Part");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductQuality");
                    FrmV.Show(this);

                }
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
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    Callsearch("Part");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductQuality");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPartNo_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Part");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductQuality");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtCustomer_DoubleClick(object sender, EventArgs e)
        {
            //try
            //{
            //    if (BtnSubmit.Text == "&Submit")
            //    {
            //        Callsearch("Customer");
            //        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductQuality");
            //        FrmV.Show(this);

            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtCustomer_KeyPress(object sender, KeyPressEventArgs e)
        {
            //try
            //{
            //    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
            //    {
            //        Callsearch("Customer");
            //        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductQuality");
            //        FrmV.ShowDialog(this);
            //        e.Handled = true;
            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtCustomer_KeyDown(object sender, KeyEventArgs e)
        {
            //int keyCode = (int)Keys.F1;
            //if ((int)e.KeyCode == keyCode)
            //{
            //    Callsearch("Customer");
            //    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductQuality");
            //    FrmV.ShowDialog(this);
            //}
            //else
            //{
            //    e.SuppressKeyPress = false;
            //}
        }

        private void GrdMSABias_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F2)
            {
                if (GrdMSABias.Rows.Count > 1)
                {
                    SW.C1RowDelete(GrdMSABias);
                    SW.SWRowHeaderNocomp1(GrdMSABias);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                e.SuppressKeyPress = true;
                SW.C1RowInsert(GrdMSABias);
                SW.SWRowHeaderNocomp1(GrdMSABias);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(GrdMSABias, GrdMSABias.Cols.Count, 13);
                SW.SWRowHeaderNocomp1(GrdMSABias);
            }
            SW.SWRowHeaderNocomp1(GrdMSABias);
        }

        private void FlxGrdBias_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F2)
            {
                if (FlxGrdBias.Rows.Count > 1)
                {
                    SW.C1RowDelete(FlxGrdBias);
                    SW.SWRowHeaderNocomp(FlxGrdBias);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                e.SuppressKeyPress = true;
                SW.C1RowInsert(FlxGrdBias);
                SW.SWRowHeaderNocomp(FlxGrdBias);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FlxGrdBias, FlxGrdBias.Cols.Count, 13);
                SW.SWRowHeaderNocomp(FlxGrdBias);
            }
        }

        private void FlxGrdDoc_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F2)
            {
                if (FlxGrdDoc.Rows.Count > 1)
                {
                    SW.C1RowDelete(FlxGrdDoc);
                    SW.SWRowHeaderNocomp(FlxGrdDoc);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                e.SuppressKeyPress = true;
                SW.C1RowInsert(FlxGrdDoc);
                SW.SWRowHeaderNocomp(FlxGrdDoc);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FlxGrdDoc, FlxGrdDoc.Cols.Count, 13);
                SW.SWRowHeaderNocomp(FlxGrdDoc);
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    GrdMSABias.Rows.Count = 2;
                    GrdMSABias.Rows.Count = 3;
                    FlxGrdBias.Rows.Count = 1;
                    FlxGrdDoc.Rows.Count = 1;
                    StrAction = "Save";
                    TxtLocationCode.Focus();
                    FillGrid();
                    CodeGen();
                    FlxGrdDoc.Rows.Count = 1;
                    FlxGrdBias.Rows.Count = 1;
                    GrdDetails();
                    GrdUpdate();
                    TxtPreparedBy.Text = MdlAuto.StrUserName;
                    SW.SWRowHeaderNoComp(FlxGrdBias);
                    SW.SWRowHeaderNoComp(FlxGrdDoc);
                    SW.SWRowHeaderNocomp1(GrdMSABias);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
            //SW.SWRowHeaderNoComp1(GrdMSABias);
            //SW.SWRowHeaderNoComp(FlxGrdBias);
            //SW.SWRowHeaderNoComp(FlxGrdDoc);
        }

        private void GrdFill()
        {
            //GrdMSABias.Clear();
            GrdMSABias.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.Free;
            GrdMSABias.Rows[1].AllowMerging = true;
            GrdMSABias.Rows[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
         
            GrdMSABias.Cols[0].AllowMerging = true;
            GrdMSABias.Cols[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            GrdMSABias.Cols[1].AllowMerging = true;
            GrdMSABias.Cols[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            GrdMSABias.Cols[2].AllowMerging = true;
            GrdMSABias.Cols[2].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            GrdMSABias.Rows[0].AllowMerging = true;
            GrdMSABias.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
           

            GrdMSABias.Cols[3].AllowMerging = true;
            GrdMSABias.Cols[3].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            GrdMSABias.Cols[4].AllowMerging = true;
            GrdMSABias.Cols[4].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            GrdMSABias.Cols[5].AllowMerging = true;
            GrdMSABias.Cols[5].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            GrdMSABias.Cols[6].AllowMerging = true;
            GrdMSABias.Cols[6].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
          


            GrdMSABias[0, 0] = "SI.No";
            GrdMSABias[1, 0] = "SI.No";
            GrdMSABias[0, 1] = "Characteristics";
            GrdMSABias[1, 1] = "Characteristics";
            GrdMSABias[0, 2] = "Requirement";
            GrdMSABias[0, 3] = "Requirement";
            GrdMSABias[1, 2] = "PPK";
            GrdMSABias[1, 3] = "CPK";
            GrdMSABias[0, 4] = "Actual";
            GrdMSABias[0, 5] = "Actual";
            GrdMSABias[1, 4] = "PPK";
            GrdMSABias[1, 5] = "CPK";
            GrdMSABias[0, 6] = "Remarks";
            GrdMSABias[1, 6] = "Remarks";  

        }

        private void GrdDetails()
        {
            
            FlxGrdBias.Rows.Add(4);
            (FlxGrdBias[1, 1]) = "Dimensional Requirements";
            (FlxGrdBias[2, 1]) = "Visual Requirements";
            (FlxGrdBias[3, 1]) = "Laboratory Requirements";
            (FlxGrdBias[4, 1]) = "Performance test requirements ";

        }

        private void GrdUpdate()
        {

            FlxGrdDoc.Rows.Add(4);
            (FlxGrdDoc[1, 1]) = "Inspection Standard";
            (FlxGrdDoc[2, 1]) = "Post curing";
            (FlxGrdDoc[3, 1]) = "Product Testing / Material Testing";
            (FlxGrdDoc[4, 1]) = "Screen Printing";

        }



        private void GrdEditMSABIAS_MouseClick(object sender, MouseEventArgs e)
        {
            try
            {
                if (GrdEditMSABIAS.MouseRow > 0)
                {
                    int CurrentRow = GrdEditMSABIAS.Row;
                    if (CurrentRow >= 1)
                    {
                        if (Convert.ToString(GrdEditMSABIAS[CurrentRow, 1]) != "" || Convert.ToString(GrdEditMSABIAS[CurrentRow, 1]) != null)
                        {
                            if (GrdEditMSABIAS.ColSel == 6)
                            {
                                SW.SetFunctionalrights("Marketing", "Customer Schedule");
                                StrAction = "Update";
                                BtnSubmit.Text = "&Update";
                                string sp = Convert.ToString(GrdEditMSABIAS[CurrentRow, 1]);
                                string[] sps;
                                sps = sp.Split("/".ToCharArray());
                                TxtEntryNo.Text = Convert.ToString(GrdEditMSABIAS[CurrentRow, 1]).Substring(sps[0].Length - 5, 5);
                                DisplayHeaderTable(sp);
                                DisplayDtTable(sp);
                                DisplayDtTable1(sp);
                                DisplayDtTable2(sp);
                                TabFlowChart.SelectedTab = Add;

                                SW.SWFormButtonStatus(this, "Update");

                                GrdEditMSABIAS.Col = 1;
                                TxtPreparedBy.Text = MdlAuto.StrUserName;
                            }
                            else if (GrdEditMSABIAS.ColSel == 7)
                            {

                                StrAction = "Delete";
                                GrdEditMSABIAS.Col = 1;
                                string SchNo = Convert.ToString(GrdEditMSABIAS[CurrentRow, 1]);

                                //if (SW.ChkReverseData("This Schedule No", "Tbl_SchAmdHd", "MonthSchNo", Convert.ToString(GrdEditMSABIAS[CurrentRow, 1]), "", "", "Schedule Amendment"))
                                //{
                                if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                {
                                    String StrDeleteErrorResult;
                                    DataTable DeleteDtData = new DataTable();
                                    DeleteDtData = BL.DeleteProductQuality(Convert.ToString(GrdEditMSABIAS[CurrentRow, 1]), "Delete");

                                    StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                    if (StrDeleteErrorResult == "547")
                                    {
                                        MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                    }
                                    else if (StrDeleteErrorResult == "No Error")
                                    {
                                        MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                        TxtEntryNo.Clear();
                                        FillGrid();
                                        GrdEditMSABIAS.Rows.Count = 1;
                                        SW.SWCntrlsClear(this);
                                        StrAction = "Save";
                                        SW.SWFormButtonStatus(this, "Save");
                                        GrdEditMSABIAS.Rows.Count = 2;
                                        int Row = GrdEditMSABIAS.Row;

                                    }
                                    TxtPreparedBy.Text = MdlAuto.StrUserName;

                                    //else
                                    //{
                                    //    MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                                    //}
                                }
                            }
                        }
                    }
                }
            }


                    //}
            //}

            //}
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TabFlowChart_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TabFlowChart.SelectedTab.Text == "Edit")
                {
                    GrdEditMSABIAS.Rows.Count = 1;
                    FlxGrdBias.Rows.Count = 1;
                    FlxGrdDoc.Rows.Count = 1;
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    FillGrid();
                    GrdFill();
                    //GrdDetails();
                    //GrdUpdate();
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    CodeGen();
                    TxtPreparedBy.Text = MdlAuto.StrUserName;
                    GrdMSABias.Rows.Count = 2;
                    GrdMSABias.Rows.Count = 3;
                    SW.SWRowHeaderNocomp1(GrdMSABias);
                    FlxGrdBias.Rows.Add(4);
                    (FlxGrdBias[1, 1]) = "Dimensional Requirements";
                    (FlxGrdBias[2, 1]) = "Visual Requirements";
                    (FlxGrdBias[3, 1]) = "Laboratory Requirements";
                    (FlxGrdBias[4, 1]) = "Performance test requirements ";

                    FlxGrdDoc.Rows.Add(4);
                    (FlxGrdDoc[1, 1]) = "Inspection Standard";
                    (FlxGrdDoc[2, 1]) = "Post curing";
                    (FlxGrdDoc[3, 1]) = "Product Testing / Material Testing";
                    (FlxGrdDoc[4, 1]) = "Screen Printing";
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        GrdEditMSABIAS.Rows.Count = 1;
                        FlxGrdBias.Rows.Count = 1;
                        FlxGrdDoc.Rows.Count = 1;
                        SW.SWCntrlsClear(this);
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        CodeGen();
                        GrdFill();
                        //GrdDetails();
                        //GrdUpdate();
                        TxtPreparedBy.Text = MdlAuto.StrUserName;
                        GrdMSABias.Rows.Count = 2;
                        GrdMSABias.Rows.Count = 3;
                        SW.SWRowHeaderNocomp1(GrdMSABias);
                        FlxGrdBias.Rows.Add(4);
                        (FlxGrdBias[1, 1]) = "Dimensional Requirements";
                        (FlxGrdBias[2, 1]) = "Visual Requirements";
                        (FlxGrdBias[3, 1]) = "Laboratory Requirements";
                        (FlxGrdBias[4, 1]) = "Performance test requirements ";

                        FlxGrdDoc.Rows.Add(4);
                        (FlxGrdDoc[1, 1]) = "Inspection Standard";
                        (FlxGrdDoc[2, 1]) = "Post curing";
                        (FlxGrdDoc[3, 1]) = "Product Testing / Material Testing";
                        (FlxGrdDoc[4, 1]) = "Screen Printing";
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
            SW.SWRowHeaderNoComp(GrdEditMSABIAS);
        }

        private void CmbRequired_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void CmbApproved_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtSEntryNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Entry");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductQuality");
                    FrmV.Show(this);

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEntryNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    Callsearch("Entry");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductQuality");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEntryNo_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Entry");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductQuality");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtApprovedBy_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("ApprovedBy");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductQuality");
                    FrmV.Show(this);

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtApprovedBy_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("ApprovedBy");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductQuality");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtApprovedBy_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    Callsearch("ApprovedBy");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductQuality");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
    }
}
