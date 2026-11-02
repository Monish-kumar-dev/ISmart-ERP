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
    public partial class FrmQualityManual : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        int _intIncNo;
        String StrAction, ErrorResult, TmpInc;
        DataTable dt = new DataTable();
        int IncNo;
        int i;

        public FrmQualityManual()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
            TxtPrepared.Text = MdlAuto.StrUserName;
        }

        private void FrmQualityManual_Load(object sender, EventArgs e)
        {
            try
            {

                SW.SWRowHeaderNocomp(FlxGrdRaw);
                SW.SWRowHeaderNocomp(FlxGrdRubber);
                SW.SWRowHeaderNocomp(FlxGrdFinal);
                SW.SWRowHeaderNocomp(FlxGrdMaterial);
                SW.SWRowHeaderNocomp(FlxGrdCompounds);
                SW.SWRowHeaderNocomp(FlxGrdProducts);
                SW.SWRowHeaderNocomp(FlxGrdExternal);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                //AutoGen();
                FillGrid();
                CodeGen();
                TxtLocationCode.Focus();

                FlxGrdRaw.Rows.Count = 2;
                FlxGrdRubber.Rows.Count = 2;
                FlxGrdFinal.Rows.Count = 2;

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                //BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmQualityManual_FormClosing(object sender, FormClosingEventArgs e)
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
                _intIncNo = SW.SWGetMaxCode("Tbl_ManualHd", "IncNo", "LocationCode", "Accyear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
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
            DataTable DtData3 = new DataTable();
            DataTable DtData4 = new DataTable();
            DataTable DtData5 = new DataTable();
            DataTable DtData6 = new DataTable();
           
            DataTable DtAllocate = new DataTable();
            DataTable DtAllocate1 = new DataTable();
            DataTable DtAllocate2 = new DataTable();
            DataTable DtAllocate3 = new DataTable();
            DataTable DtAllocate4 = new DataTable();
            DataTable DtAllocate5 = new DataTable();
            DataTable DtAllocate6 = new DataTable();
           
            String com = TxtLocationCode.Text + TxtEntryNo.Text + '/' + TxtAccYear.Text;
            DataRow DRow = null;
            DataRow DRow1 = null;
            DataRow DRow2 = null;
            DataRow DRow3 = null;
            DataRow DRow4 = null;
            DataRow DRow5 = null;
            DataRow DRow6 = null;
          
            //DRow["EntryNo"] = Convert.ToString(TxtEntryNo.Text);
            DtData.Columns.Add(new DataColumn("EntryNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("TestName", typeof(string)));
            DtData.Columns.Add(new DataColumn("Testing", typeof(string)));
            DtData.Columns.Add(new DataColumn("MeasuringEquip", typeof(string)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));

            for (int i = 0; i < FlxGrdRaw.Rows.Count - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["EntryNo"] = Convert.ToString(com);
                DRow["TestName"] = Convert.ToString(FlxGrdRaw[i + 1, 1]);
                DRow["Testing"] = Convert.ToString(FlxGrdRaw[i + 1, 3]);
                DRow["MeasuringEquip"] = Convert.ToString(FlxGrdRaw[i + 1, 4]);
                DRow["SINo"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }


            DtData1.Columns.Add(new DataColumn("EntryNo", typeof(string)));
            DtData1.Columns.Add(new DataColumn("TestName", typeof(string)));
            DtData1.Columns.Add(new DataColumn("Testing", typeof(string)));
            DtData1.Columns.Add(new DataColumn("MeasuringEquip", typeof(string)));
            DtData1.Columns.Add(new DataColumn("SINO", typeof(int)));

            for (int i = 0; i < FlxGrdRubber.Rows.Count - 1; i++)
            {
                DRow1 = DtData1.NewRow();
                DRow1["EntryNo"] = Convert.ToString(com);
                DRow1["TestName"] = Convert.ToString(FlxGrdRubber[i + 1, 1]);
                DRow1["Testing"] = Convert.ToString(FlxGrdRubber[i + 1, 2]);
                DRow1["MeasuringEquip"] = Convert.ToString(FlxGrdRubber[i + 1, 3]);
                DRow1["SINo"] = Convert.ToInt32(i + 1);
                DtData1.Rows.Add(DRow1);
                DtAllocate1 = DtData1;
            }

            DtData2.Columns.Add(new DataColumn("EntryNo", typeof(string)));
            DtData2.Columns.Add(new DataColumn("TestName", typeof(string)));
            DtData2.Columns.Add(new DataColumn("Testing", typeof(string)));
            DtData2.Columns.Add(new DataColumn("MeasuringEquip", typeof(string)));
            DtData2.Columns.Add(new DataColumn("SINO", typeof(int)));



            for (int i = 0; i < FlxGrdFinal.Rows.Count - 1; i++)
            {
                DRow2 = DtData2.NewRow();
                DRow2["EntryNo"] = Convert.ToString(com);
                DRow2["TestName"] = Convert.ToString(FlxGrdFinal[i + 1, 1]);
                DRow2["Testing"] = Convert.ToString(FlxGrdFinal[i + 1, 2]);
                DRow2["MeasuringEquip"] = Convert.ToString(FlxGrdFinal[i + 1, 3]);
                DRow2["SINo"] = Convert.ToInt32(i + 1);
                DtData2.Rows.Add(DRow2);
                DtAllocate2 = DtData2;
            }


            DtData3.Columns.Add(new DataColumn("EntryNo", typeof(string)));
            DtData3.Columns.Add(new DataColumn("TestName", typeof(string)));
            DtData3.Columns.Add(new DataColumn("TestRefStandard", typeof(string)));
            DtData3.Columns.Add(new DataColumn("IRPTest", typeof(string)));
            DtData3.Columns.Add(new DataColumn("SINO", typeof(int)));



            for (int i = 0; i < FlxGrdMaterial.Rows.Count - 1; i++)
            {
                DRow3 = DtData3.NewRow();
                DRow3["EntryNo"] = Convert.ToString(com);
                DRow3["TestName"] = Convert.ToString(FlxGrdMaterial[i + 1, 1]);
                DRow3["TestRefStandard"] = Convert.ToString(FlxGrdMaterial[i + 1, 3]);
                DRow3["IRPTest"] = Convert.ToString(FlxGrdMaterial[i + 1, 4]);
                DRow3["SINo"] = Convert.ToInt32(i + 1);
                DtData3.Rows.Add(DRow3);
                DtAllocate3 = DtData3;
            }


            DtData4.Columns.Add(new DataColumn("EntryNo", typeof(string)));
            DtData4.Columns.Add(new DataColumn("TestName", typeof(string)));
            DtData4.Columns.Add(new DataColumn("TestRefStandard", typeof(string)));
            DtData4.Columns.Add(new DataColumn("IRPTest", typeof(string)));
            DtData4.Columns.Add(new DataColumn("SINO", typeof(int)));



            for (int i = 0; i < FlxGrdCompounds.Rows.Count - 1; i++)
            {
                DRow4= DtData4.NewRow();
                DRow4["EntryNo"] = Convert.ToString(com);
                DRow4["TestName"] = Convert.ToString(FlxGrdCompounds[i + 1, 1]);
                DRow4["TestRefStandard"] = Convert.ToString(FlxGrdCompounds[i + 1, 3]);
                DRow4["IRPTest"] = Convert.ToString(FlxGrdCompounds[i + 1, 4]);
                DRow4["SINo"] = Convert.ToInt32(i + 1);
                DtData4.Rows.Add(DRow4);
                DtAllocate4 = DtData4;
            }

            DtData5.Columns.Add(new DataColumn("EntryNo", typeof(string)));
            DtData5.Columns.Add(new DataColumn("TestName", typeof(string)));
            DtData5.Columns.Add(new DataColumn("TestRefStandard", typeof(string)));
            DtData5.Columns.Add(new DataColumn("IRPTest", typeof(string)));
            DtData5.Columns.Add(new DataColumn("SINO", typeof(int)));



            for (int i = 0; i < FlxGrdProducts.Rows.Count - 1; i++)
            {
                DRow5 = DtData5.NewRow();
                DRow5["EntryNo"] = Convert.ToString(com);
                DRow5["TestName"] = Convert.ToString(FlxGrdProducts[i + 1, 1]);
                DRow5["TestRefStandard"] = Convert.ToString(FlxGrdProducts[i + 1, 3]);
                DRow5["IRPTest"] = Convert.ToString(FlxGrdProducts[i + 1, 4]);
                DRow5["SINo"] = Convert.ToInt32(i + 1);
                DtData5.Rows.Add(DRow5);
                DtAllocate5= DtData5;
            }

            DtData6.Columns.Add(new DataColumn("EntryNo", typeof(string)));
            DtData6.Columns.Add(new DataColumn("TestName", typeof(string)));
            DtData6.Columns.Add(new DataColumn("ExternalStandard", typeof(string)));
            DtData6.Columns.Add(new DataColumn("SINO", typeof(int)));



            for (int i = 0; i < FlxGrdExternal.Rows.Count - 1; i++)
            {
                DRow6 = DtData6.NewRow();
                DRow6["EntryNo"] = Convert.ToString(com);
                DRow6["TestName"] = Convert.ToString(FlxGrdExternal[i + 1, 1]);
                DRow6["ExternalStandard"] = Convert.ToString(FlxGrdExternal[i + 1, 2]);
                DRow6["SINo"] = Convert.ToInt32(i + 1);
                DtData6.Rows.Add(DRow6); 
                DtAllocate6 = DtData6;
            }
            DtInsert = BL.InsertQualityManual(com.ToString(), (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), TmpInc, TxtCustomer.Text, TxtLocationCode.Text, TxtAccYear.Text,
                TxtPartNo.Text, TxtSubject.Text,
                TxtDocNo.Text, TxtIssue.Text, TxtIssueDt.Text, TxtRevNo.Text, TxtRevDate.Text, TxtPrepared.Text, TxtDesignation1.Text, TxtPreDate.Text,
                TxtApproved.Text, TxtDesignation2.Text, TxtAppDate.Text, SWOT_MFG.MdlAuto.StrUserName, FlagType, DtAllocate,
                DtAllocate1, DtAllocate2, DtAllocate3, DtAllocate4, DtAllocate5, DtAllocate6);

            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                DtData.Rows.Clear();
                FlxGrdRaw.Rows.Count = 1;
                FlxGrdRubber.Rows.Count = 1;
                FlxGrdFinal.Rows.Count = 1;
                FlxGrdMaterial.Rows.Count = 1;
                FlxGrdCompounds.Rows.Count = 1;
                FlxGrdProducts.Rows.Count = 1;
                FlxGrdExternal.Rows.Count = 1;
                FlxGrdRaw.Rows.Count = 2;
                FlxGrdRubber.Rows.Count = 2;
                FlxGrdFinal.Rows.Count = 2;
                FlxGrdMaterial.Rows.Count = 2;
                FlxGrdCompounds.Rows.Count = 2;
                FlxGrdProducts.Rows.Count = 2;
                FlxGrdExternal.Rows.Count = 2;
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                TxtLocationCode.Focus();
                FillGrid();
                CodeGen();
                TxtPrepared.Text = MdlAuto.StrUserName;
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }

        private void FillGrid()
        {

            DataTable Filldt = new DataTable();
            GrdEditQuaManual.Rows.Count = 1;

            Filldt = BL.selectQualityManual("Fill", "");
            if (Filldt.Rows.Count > 0)
            {
                for (int i = 0; i < Filldt.Rows.Count; i++)
                {
                    GrdEditQuaManual.Rows.Add();

                  
                    GrdEditQuaManual[i + 1, 1] = Filldt.Rows[i]["EntryNo"].ToString();
                    GrdEditQuaManual[i + 1, 2] = Filldt.Rows[i]["PartCode"].ToString();
                    GrdEditQuaManual[i + 1, 3] = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", Filldt.Rows[i]["PartCode"].ToString());
                    GrdEditQuaManual[i + 1, 4] = Filldt.Rows[i]["CustomerCode"].ToString();
                    GrdEditQuaManual[i + 1, 5] = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", Filldt.Rows[i]["CustomerCode"].ToString());

                }
                SW.SWRowHeaderNoComp(GrdEditQuaManual);
            }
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
                    TxtLocationCode.Focus();
                    return;
                }
                else
                {
                    //if (SW.ValidateForm(this))
                    //{
                        if (SW.SWFlxGridValidate(FlxGrdRaw))
                        {
                            if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                ChangeRecord(StrAction);
                            }
                        }
                    }
                }
            ////}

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
            SW.SWRowHeaderNoComp(GrdEditQuaManual);
        }

        public void DisplayHeaderTable(String FlagType, String EntryNo)
        {
            DataTable DS = new DataTable();
            DS = BL.selectQualityManual("SelectHd", EntryNo);
            if (DS.Rows.Count > 0)
            {

                if (Convert.ToString(DS.Rows[0]["EntryDate"]) == "")
                {
                    TxtEntryDate.Text = "";
                }
                else
                {
                    TxtEntryDate.Text = (Convert.ToDateTime(DS.Rows[0]["EntryDate"]).ToString("dd/MM/yyyy"));
                }
                TxtAccYear.Text = DS.Rows[0]["AccYear"].ToString();
                TxtCustomer.Text = DS.Rows[0]["CustomerCode"].ToString();
                TxtCustomerName.Text = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", DS.Rows[0]["CustomerCode"].ToString());
                TxtPartNo.Text = DS.Rows[0]["PartCode"].ToString();
                TxtPartName.Text = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", DS.Rows[0]["PartCode"].ToString());
                TxtLocationCode.Text = DS.Rows[0]["LocationCode"].ToString();
                TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", DS.Rows[0]["LocationCode"].ToString());

                TxtSubject.Text = DS.Rows[0]["Subject"].ToString();
                TxtDocNo.Text = DS.Rows[0]["DocNo"].ToString();
                if (Convert.ToString(DS.Rows[0]["IssueDt"]) == "")
                {
                    TxtIssueDt.Text = "";
                }
                else
                {
                    TxtIssueDt.Text = (Convert.ToDateTime(DS.Rows[0]["IssueDt"]).ToString("dd/MM/yyyy"));
                }

                TxtIssue.Text = DS.Rows[0]["IssueNo"].ToString();
                TxtRevNo.Text = DS.Rows[0]["RevNo"].ToString();
                if (Convert.ToString(DS.Rows[0]["RevDt"]) == "")
                {
                    TxtRevDate.Text = "";
                }
                else
                {
                    TxtRevDate.Text = (Convert.ToDateTime(DS.Rows[0]["RevDt"]).ToString("dd/MM/yyyy"));
                }
                TxtPrepared.Text = DS.Rows[0]["PreparedBy"].ToString();
                TxtDesignation1.Text = DS.Rows[0]["PreDesignation"].ToString();
                TxtPreDate.Text = DS.Rows[0]["PreDate"].ToString();
                TxtApproved.Text = DS.Rows[0]["ApprovedBy"].ToString();
                TxtDesignation2.Text = DS.Rows[0]["AppDesignation"].ToString();
                TxtAppDate.Text = DS.Rows[0]["AppDate"].ToString();

            }
        }

        public void DisplayDtTable(String FlagType, String EntryNo)
        {
            FlxGrdRaw.Rows.Count = 1;
            DataTable DS = new DataTable();
            DS = BL.selectQualityManual("SelectDt", EntryNo);
            int row = DS.Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    FlxGrdRaw.Rows.Add();
                    FlxGrdRaw[i + 1, 1] = DS.Rows[i]["TestName"].ToString();
                    FlxGrdRaw[i + 1, 3] = DS.Rows[i]["Testing"].ToString();
                    FlxGrdRaw[i + 1, 4] = DS.Rows[i]["MeasuringEquip"].ToString();
                }
            }
            SW.SWRowHeaderNoComp(FlxGrdRaw);
        }

        public void DisplayDtTable1(String FlagType, String EntryNo)
        {
            FlxGrdRubber.Rows.Count = 1;
            DataTable DS = new DataTable();
            DS = BL.selectQualityManual("SelectRubber", EntryNo);
            int row = DS.Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    FlxGrdRubber.Rows.Add();
                    FlxGrdRubber[i + 1, 1] = DS.Rows[i]["TestName"].ToString();
                    FlxGrdRubber[i + 1, 2] = DS.Rows[i]["Testing"].ToString();
                    FlxGrdRubber[i + 1, 3] = DS.Rows[i]["MeasuringEquip"].ToString();
                }
            }
            SW.SWRowHeaderNoComp(FlxGrdRubber);
        }

        public void DisplayDtTable2(String FlagType, String EntryNo)
        {
            FlxGrdFinal.Rows.Count = 1;
            DataTable DS = new DataTable();
            DS = BL.selectQualityManual("FinalProduct", EntryNo);
            int row = DS.Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    FlxGrdFinal.Rows.Add();
                    FlxGrdFinal[i + 1, 1] = DS.Rows[i]["TestName"].ToString();
                    FlxGrdFinal[i + 1, 2] = DS.Rows[i]["Testing"].ToString();
                    FlxGrdFinal[i + 1, 3] = DS.Rows[i]["MeasuringEquip"].ToString();
                }
            }
            SW.SWRowHeaderNoComp(FlxGrdFinal);
        }

        public void DisplayDtTable3(String FlagType, String EntryNo)
        {
            FlxGrdMaterial.Rows.Count = 1;
            DataTable DS = new DataTable();
            DS = BL.selectQualityManual("RawMaterail", EntryNo);
            int row = DS.Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    FlxGrdMaterial.Rows.Add();
                    FlxGrdMaterial[i + 1, 1] = DS.Rows[i]["TestName"].ToString();
                    FlxGrdMaterial[i + 1, 3] = DS.Rows[i]["TestRefStandard"].ToString();
                    FlxGrdMaterial[i + 1, 4] = DS.Rows[i]["IRPTest"].ToString();
                }
            }
            SW.SWRowHeaderNoComp(FlxGrdMaterial);
        }

        public void DisplayDtTable4(String FlagType, String EntryNo)
        {
            FlxGrdCompounds.Rows.Count = 1;
            DataTable DS = new DataTable();
            DS = BL.selectQualityManual("RubberCompounds", EntryNo);
            int row = DS.Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    FlxGrdCompounds.Rows.Add();
                    FlxGrdCompounds[i + 1, 1] = DS.Rows[i]["TestName"].ToString();
                    FlxGrdCompounds[i + 1, 3] = DS.Rows[i]["TestRefStandard"].ToString();
                    FlxGrdCompounds[i + 1, 4] = DS.Rows[i]["IRPTest"].ToString();
                }
            }
            SW.SWRowHeaderNoComp(FlxGrdCompounds);
        }

        public void DisplayDtTable5(String FlagType, String EntryNo)
        {
            FlxGrdProducts.Rows.Count = 1;
            DataTable DS = new DataTable();
            DS = BL.selectQualityManual("RubberCompounds1", EntryNo);
            int row = DS.Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    FlxGrdProducts.Rows.Add();
                    FlxGrdProducts[i + 1, 1] = DS.Rows[i]["TestName"].ToString();
                    FlxGrdProducts[i + 1, 3] = DS.Rows[i]["TestRefStandard"].ToString();
                    FlxGrdProducts[i + 1, 4] = DS.Rows[i]["IRPTest"].ToString();
                }
            }
            SW.SWRowHeaderNoComp(FlxGrdProducts);
        }


        public void DisplayDtTable6(String FlagType, String EntryNo)
        {
            FlxGrdExternal.Rows.Count = 1;
            DataTable DS = new DataTable();
            DS = BL.selectQualityManual("ExternalLab", EntryNo);
            int row = DS.Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    FlxGrdExternal.Rows.Add();
                    FlxGrdExternal[i + 1, 1] = DS.Rows[i]["TestName"].ToString();
                    FlxGrdExternal[i + 1, 2] = DS.Rows[i]["ExternalStandard"].ToString();
                    
                }
            }
            SW.SWRowHeaderNoComp(FlxGrdExternal);
        }

        private void FrmQualityManual_Activated(object sender, EventArgs e)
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
                        SW.SWComSearch("select distinct b.ItemCode,a.ItemName,b.CustomerCode,c.CustomerName from Tbl_ItemHd a, Tbl_NpdPartMaster b, Tbl_CustomerHt c where a.ItemCode=b.ItemCode and b.CustomerCode=c.CustomerCode and b.ItemCode not in (Select distinct d.PartCode from  Tbl_ManualHd d where b.ItemCode=d.PartCode)", "Part", "b.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Asc", "b.CustomerCode", "Customer Code", "c.CustomerName", "Customer Name", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Entry":
                        SW.SWComSearch("select distinct EntryNo,EntryDate from Tbl_ManualHd ", "Entry", "EntryNo", "EntryDate", this, "", "Entry No", "Entry Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;


                    case "ApprovedBy":
                        SW.SWComSearch("select distinct EmployeeCode,EmployeeName from Tbl_EmployeeMaster ", "ApprovedBy", "EmployeeCode", "EmployeeName", this, "", "Employee Code", "Employee Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    //case "Customer":
                    //    SW.SWComSearch("select distinct CustomerCode,CustomerName from Tbl_Customer ", "Customer", "CustomerCode", "CustomerName", this, "", "Customer Code", "Customer Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    //    break;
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
                    case "ApprovedBy":
                        TxtApproved.Text = FrmView.ListSubVar;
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "QualityManual");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "QualityManual");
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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "QualityManual");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "QualityManual");
                    FrmV.Show(this);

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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "QualityManual");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtPartNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    Callsearch("Part");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "QualityManual");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustomer_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Customer");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "QualityManual");
                    FrmV.Show(this);

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustomer_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    Callsearch("Customer");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "QualityManual");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustomer_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Customer");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "QualityManual");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtSEntryNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Entry");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "QualityManual");
                    FrmV.Show(this);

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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "QualityManual");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtSEntryNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    Callsearch("Entry");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "QualityManual");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    //SW.SetFunctionalrights("NPD", "APQP");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    FlxGrdRaw.Rows.Count = 1;
                    FlxGrdRubber.Rows.Count = 1;
                    FlxGrdFinal.Rows.Count = 1;
                    FlxGrdMaterial.Rows.Count = 1;
                    FlxGrdCompounds.Rows.Count = 1;
                    FlxGrdProducts.Rows.Count = 1;
                    FlxGrdExternal.Rows.Count = 1;
                    FlxGrdRaw.Rows.Count = 2;
                    FlxGrdRubber.Rows.Count = 2;
                    FlxGrdFinal.Rows.Count = 2;
                    FlxGrdMaterial.Rows.Count = 2;
                    FlxGrdCompounds.Rows.Count = 2;
                    FlxGrdProducts.Rows.Count = 2;
                    FlxGrdExternal.Rows.Count = 2;
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    CodeGen();
                    TxtPrepared.Text = MdlAuto.StrUserName;
                }

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
            SW.SWRowHeaderNoComp(FlxGrdRaw);
            SW.SWRowHeaderNoComp(FlxGrdRubber);
            SW.SWRowHeaderNoComp(FlxGrdFinal);
            SW.SWRowHeaderNoComp(FlxGrdMaterial);
            SW.SWRowHeaderNoComp(FlxGrdCompounds);
            SW.SWRowHeaderNoComp(FlxGrdProducts);
            SW.SWRowHeaderNoComp(FlxGrdExternal);
        }

        private void TxtSEntryNo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSEntryNo.Text != "")
                {

                    GrdEditQuaManual.Rows.Count = 1;
                    DataTable Filldt = new DataTable();
                    string Search = Convert.ToString(TxtSEntryNo.Text);
                    Filldt = BL.selectQualityManual("SelectHd", TxtSEntryNo.Text);
                    int row = Filldt.Rows.Count;
                    if (row > 0)
                    {
                        for (int i = 0; i < row; i++)
                        {
                            GrdEditQuaManual.Rows.Add();
                            GrdEditQuaManual[i + 1, 1] = Filldt.Rows[i]["EntryNo"].ToString();
                            GrdEditQuaManual[i + 1, 2] = Filldt.Rows[i]["PartCode"].ToString();
                            GrdEditQuaManual[i + 1, 3] = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", Filldt.Rows[i]["PartCode"].ToString());
                            GrdEditQuaManual[i + 1, 4] = Filldt.Rows[i]["CustomerCode"].ToString();
                            GrdEditQuaManual[i + 1, 5] = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", Filldt.Rows[i]["CustomerCode"].ToString());

                        }
                    }
                }
                SW.SWRowHeaderNoComp(GrdEditQuaManual);
            }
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
                    SW.SWCntrlsClear(this);
                    //FlxGrdMeasureSysAnalysis.Rows.Count = 1;

                    CodeGen();
                    StrAction = "Save";
                    FillGrid();
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    TxtPrepared.Text = MdlAuto.StrUserName;
                    FlxGrdRaw.Rows.Count = 1;
                    FlxGrdRubber.Rows.Count = 1;
                    FlxGrdFinal.Rows.Count = 1;
                    FlxGrdMaterial.Rows.Count = 1;
                    FlxGrdCompounds.Rows.Count = 1;
                    FlxGrdProducts.Rows.Count = 1;
                    FlxGrdExternal.Rows.Count = 1;
                    FlxGrdRaw.Rows.Count = 2;
                    FlxGrdRubber.Rows.Count = 2;
                    FlxGrdFinal.Rows.Count = 2;
                    FlxGrdMaterial.Rows.Count = 2;
                    FlxGrdCompounds.Rows.Count = 2;
                    FlxGrdProducts.Rows.Count = 2;
                    FlxGrdExternal.Rows.Count = 2;
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        SW.SWCntrlsClear(this);
                        //  FlxGrdMeasureSysAnalysis.Rows.Count = 1;
                        CodeGen();
                        ///AutoGen();
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        TxtPrepared.Text = MdlAuto.StrUserName;
                        FlxGrdRaw.Rows.Count = 1;
                        FlxGrdRubber.Rows.Count = 1;
                        FlxGrdFinal.Rows.Count = 1;
                        FlxGrdMaterial.Rows.Count = 1;
                        FlxGrdCompounds.Rows.Count = 1;
                        FlxGrdProducts.Rows.Count = 1;
                        FlxGrdExternal.Rows.Count = 1;
                        FlxGrdRaw.Rows.Count = 2;
                        FlxGrdRubber.Rows.Count = 2;
                        FlxGrdFinal.Rows.Count = 2;
                        FlxGrdMaterial.Rows.Count = 2;
                        FlxGrdCompounds.Rows.Count = 2;
                        FlxGrdProducts.Rows.Count = 2;
                        FlxGrdExternal.Rows.Count = 2;
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
            SW.SWRowHeaderNoComp(GrdEditQuaManual);
        }

        private void FlxGrdFinal_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F2)
            {
                if (FlxGrdFinal.Rows.Count > 1)
                {
                    SW.C1RowDelete(FlxGrdFinal);
                    SW.SWRowHeaderNocomp(FlxGrdFinal);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                e.SuppressKeyPress = true;
                SW.C1RowInsert(FlxGrdFinal);
                SW.SWRowHeaderNocomp(FlxGrdFinal);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FlxGrdFinal, FlxGrdFinal.Cols.Count, 13);
                SW.SWRowHeaderNocomp(FlxGrdFinal);
            }
        }

        private void FlxGrdRubber_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F2)
            {
                if (FlxGrdRubber.Rows.Count > 1)
                {
                    SW.C1RowDelete(FlxGrdRubber);
                    SW.SWRowHeaderNocomp(FlxGrdRubber);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                e.SuppressKeyPress = true;
                SW.C1RowInsert(FlxGrdRubber);
                SW.SWRowHeaderNocomp(FlxGrdRubber);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FlxGrdRubber, FlxGrdRubber.Cols.Count, 13);
                SW.SWRowHeaderNocomp(FlxGrdRubber);
            }
        }

        private void FlxGrdRaw_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F2)
            {
                if (FlxGrdRaw.Rows.Count > 1)
                {
                    SW.C1RowDelete(FlxGrdRaw);
                    SW.SWRowHeaderNocomp(FlxGrdRaw);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                e.SuppressKeyPress = true;
                SW.C1RowInsert(FlxGrdRaw);
                SW.SWRowHeaderNocomp(FlxGrdRaw);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FlxGrdRaw, FlxGrdRaw.Cols.Count, 13);
                SW.SWRowHeaderNocomp(FlxGrdRaw);
            }
        }

        private void GrdEditQuaManual_MouseClick(object sender, MouseEventArgs e)
        {
            try
            {
                int selectedRow = GrdEditQuaManual.Row;
                if (GrdEditQuaManual.MouseRow > 0)
                {
                    if (selectedRow >= 1)
                    {
                        if (Convert.ToString(GrdEditQuaManual[selectedRow, 1]) != "")
                        {
                            if (GrdEditQuaManual.ColSel == 6)
                            {
                                StrAction = "Update";
                                BtnSubmit.Text = "&Update";
                                string sp = (Convert.ToString(GrdEditQuaManual[selectedRow, 1]));
                                string[] sps;
                                sps = sp.Split("/".ToCharArray());
                                TxtEntryNo.Text = Convert.ToString(GrdEditQuaManual[selectedRow, 1]).Substring(sps[0].Length - 5, 5);
                                DisplayHeaderTable("SelectHd", Convert.ToString(GrdEditQuaManual[selectedRow, 1]));
                                DisplayDtTable("SelectDt", Convert.ToString(GrdEditQuaManual[selectedRow, 1]));
                                DisplayDtTable1("SelectRubber", Convert.ToString(GrdEditQuaManual[selectedRow, 1]));
                                DisplayDtTable2("FinalProduct", Convert.ToString(GrdEditQuaManual[selectedRow, 1]));
                                DisplayDtTable3("RawMaterail", Convert.ToString(GrdEditQuaManual[selectedRow, 1]));
                                DisplayDtTable4("RubberCompounds", Convert.ToString(GrdEditQuaManual[selectedRow, 1]));
                                DisplayDtTable5("Final", Convert.ToString(GrdEditQuaManual[selectedRow, 1]));
                                DisplayDtTable6("ExternalLab", Convert.ToString(GrdEditQuaManual[selectedRow, 1]));

                                TabFlowChart.SelectedTab = Add;

                                SW.SWFormButtonStatus(this, "Update");
                                TxtPrepared.Text = MdlAuto.StrUserName;
                            }
                            else if (GrdEditQuaManual.ColSel == 7)
                            {


                                string Entry = Convert.ToString(GrdEditQuaManual[selectedRow, 1]);
                                string TblPlanNo = SW.SWGet_Name("EntryNo", "Tbl_Feasibility", "EntryNo", Entry);
                                //if (Entry == TblPlanNo)
                                //{

                                if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                {
                                    String StrDeleteErrorResult;
                                    DataTable DeleteDtData = new DataTable();
                                    DeleteDtData = BL.DeleteQualityManual(Convert.ToString(GrdEditQuaManual[selectedRow, 1]), "Delete");
                                    StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);

                                    MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                    //DtData.Rows.Clear();
                                    GrdEditQuaManual.Rows.Count = 1;
                                    GrdEditQuaManual.Rows.Count = 2;
                                    SW.SWCntrlsClear(this);
                                    StrAction = "Save";
                                    SW.SWFormButtonStatus(this, "Save");
                                    FillGrid();
                                    TxtPrepared.Text = MdlAuto.StrUserName;
                                }
                            }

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

        private void label23_Click(object sender, EventArgs e)
        {

        }

        private void FlxGrdExternal_Click(object sender, EventArgs e)
        {

        }

        private void FlxGrdMaterial_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F2)
            {
                if (FlxGrdMaterial.Rows.Count > 1)
                {
                    SW.C1RowDelete(FlxGrdMaterial);
                    SW.SWRowHeaderNocomp(FlxGrdMaterial);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                e.SuppressKeyPress = true;
                SW.C1RowInsert(FlxGrdMaterial);
                SW.SWRowHeaderNocomp(FlxGrdMaterial);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FlxGrdMaterial, FlxGrdMaterial.Cols.Count, 13);
                SW.SWRowHeaderNocomp(FlxGrdMaterial);
            }
        }

        private void FlxGrdCompounds_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F2)
            {
                if (FlxGrdCompounds.Rows.Count > 1)
                {
                    SW.C1RowDelete(FlxGrdCompounds);
                    SW.SWRowHeaderNocomp(FlxGrdCompounds);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                e.SuppressKeyPress = true;
                SW.C1RowInsert(FlxGrdCompounds);
                SW.SWRowHeaderNocomp(FlxGrdCompounds);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FlxGrdCompounds, FlxGrdCompounds.Cols.Count, 13);
                SW.SWRowHeaderNocomp(FlxGrdCompounds);
            }
        }

        private void FlxGrdProducts_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F2)
            {
                if (FlxGrdProducts.Rows.Count > 1)
                {
                    SW.C1RowDelete(FlxGrdProducts);
                    SW.SWRowHeaderNocomp(FlxGrdProducts);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                e.SuppressKeyPress = true;
                SW.C1RowInsert(FlxGrdProducts);
                SW.SWRowHeaderNocomp(FlxGrdProducts);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FlxGrdProducts, FlxGrdProducts.Cols.Count, 13);
                SW.SWRowHeaderNocomp(FlxGrdProducts);
            }
        }

        private void FlxGrdExternal_KeyDown(object sender, KeyEventArgs e)
        {

        }

        private void FlxGrdExternal_KeyDown_1(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F2)
            {
                if (FlxGrdExternal.Rows.Count > 1)
                {
                    SW.C1RowDelete(FlxGrdExternal);
                    SW.SWRowHeaderNocomp(FlxGrdExternal);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                e.SuppressKeyPress = true;
                SW.C1RowInsert(FlxGrdExternal);
                SW.SWRowHeaderNocomp(FlxGrdExternal);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FlxGrdExternal, FlxGrdExternal.Cols.Count, 13);
                SW.SWRowHeaderNocomp(FlxGrdExternal);
            }
        }

        private void TxtApproved_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("ApprovedBy");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "QualityManual");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtApproved_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("ApprovedBy");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "QualityManual");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtApproved_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    Callsearch("ApprovedBy");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "QualityManual");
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
