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
    public partial class FrmQPS : Form
    {
        SWOTCommon SW = new SWOTCommon();
        DbLayer db = new DbLayer();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        int _intIncNo;
        String TmpInc;
        private int CurrentPageIndex = 1;
        private int TotalPage = 0;
        SqlCommand cmd;
        DataTable dt = new DataTable();
        DataTable DtInsert = new DataTable();
        DataTable DtData1 = new DataTable();
        DataTable DtData6 = new DataTable();
        DataTable DtData = new DataTable();
        DataTable DtAllocate6 = new DataTable();
        DataRow DRow1;
        SqlDataAdapter sda;
        SqlDataReader dr;

        public FrmQPS(string EntryNo = "")
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
            TxtPreparedBy.Text = MdlAuto.StrUserName;
           
            if (!String.IsNullOrEmpty(EntryNo))
            {
                string sp = (Convert.ToString(EntryNo));
                string[] sps;
                sps = sp.Split("/".ToCharArray());
                int Count = sps.Length;

                //String AppLocCode = SW.SWGet_Name("LocationCode", "Tbl_NPDPCPLHd", "PCPLNo", sp);

                TxtQPSNo.Text = Convert.ToString(EntryNo).Substring(sps[0].Length - 5, 5);
                TxtAccYear.Text = sps[1];
                //TxtAccYear.Text = "2018-2019";
                // TxtAmndNo.Text = sps[0].ToString().Substring(Convert.ToUInt16(AppLocCode.ToString().Length))+"/"+TxtAccYear.Text;
                DisplayHeaderTable(EntryNo);
                DisplayDtTable(EntryNo);
                DisplayDtTable1(EntryNo);
                //FGrdSpecification.Rows.Count = 2;
                DisplayDtTable2(EntryNo);
                DisplayDtTable3(EntryNo);
                DisplayDtTable4(EntryNo);
                DisplayDtTable5(EntryNo);
                DisplayDtTable6(EntryNo);
                BtnSubmit.Text = "&Update";
                StrAction = "Update";
                label17.Visible = true;
                label35.Visible = true;
                //lblAppHelp.Visible = true;
                //CmbStatus.Visible = true;
                //CmbStatus.Text = "No";
                //TxtApprovedBy.Visible = true;
                //string EmployeeCode = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);
                //string EmployeeName = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", EmployeeCode);
                //TxtApprovedBy.Text = EmployeeName;

               
            }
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

        private void CodeGen()
        {
            _intIncNo = SW.SWGetMaxCode("Tbl_QPSHd", "IncNo", "LocationCode", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
            TxtQPSNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo));
            DTPQPSDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
            TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
            TxtIncMat.Text = TxtQPSNo.Text;
        }

        public void ChangeRecord(String StrAction)
        {
            try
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
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }


        private void InsertTable(string FlagType)
        {
            if (StrAction == "Save")
            {
                CodeGen();
            }

            int chk1 = 0;
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
             DataTable DtData1 = new DataTable();
            DataTable DtAllocate1 = new DataTable();
            DataTable DtData2 = new DataTable();
            DataTable DtAllocate2 = new DataTable();
            DataTable DtData3 = new DataTable();
            DataTable DtAllocate3 = new DataTable();
            DataTable DtData4 = new DataTable();
            DataTable DtAllocate4 = new DataTable();
            DataTable DtData5 = new DataTable();
            DataTable DtAllocate5 = new DataTable();
            DataTable DtData6 = new DataTable();
            DataTable DtAllocate6 = new DataTable();
            string com = TxtLocationCode.Text + TxtQPSNo.Text + '/' + TxtAccYear.Text;

            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("QPSNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("Description", typeof(string)));
            DtData.Columns.Add(new DataColumn("Required", typeof(string)));
            DtData.Columns.Add(new DataColumn("Acceptable", typeof(string)));
            DtData.Columns.Add(new DataColumn("Pending", typeof(string)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));


            for (int i = 0; i < FGrdPPCapability.Rows.Count - 1; i++)
            {
                   DRow = DtData.NewRow();
                    DRow["QPSNo"] = com.ToString();
                    DRow["Description"] = Convert.ToString(FGrdPPCapability[i + 1, 1]);
                    DRow["Required"] = Convert.ToString(FGrdPPCapability[i + 1, 2]);
                    DRow["Acceptable"] = Convert.ToString(FGrdPPCapability[i + 1, 3]);
                    DRow["Pending"] = Convert.ToString(FGrdPPCapability[i + 1, 4]);
                    DRow["SINO"] = Convert.ToInt32(i + 1);
                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;
                }
              


           DataRow DRow1 = null;
            DtData1.Columns.Add(new DataColumn("QPSNo", typeof(string)));
            DtData1.Columns.Add(new DataColumn("Description", typeof(string)));
            DtData1.Columns.Add(new DataColumn("Sample", typeof(string)));
            DtData1.Columns.Add(new DataColumn("Characteristics", typeof(string)));
            DtData1.Columns.Add(new DataColumn("Acceptable", typeof(string)));
            DtData1.Columns.Add(new DataColumn("Pending", typeof(string)));
            DtData1.Columns.Add(new DataColumn("SINO", typeof(int)));


            for (int i = 0; i < FlxGrdProduction.Rows.Count - 1; i++)
            {
                    DRow1 = DtData1.NewRow();
                    DRow1["QPSNo"] = com.ToString();
                    DRow1["Description"] = Convert.ToString(FlxGrdProduction[i + 1, 1]);
                    DRow1["Sample"] = Convert.ToString(FlxGrdProduction[i + 1, 2]);
                    DRow1["Characteristics"] = Convert.ToString(FlxGrdProduction[i + 1, 3]);
                    DRow1["Acceptable"] = Convert.ToString(FlxGrdProduction[i + 1, 4]);
                    DRow1["Pending"] = Convert.ToString(FlxGrdProduction[i + 1, 5]);
                    DRow1["SINO"] = Convert.ToInt32(i + 1);

                 
                    DtData1.Rows.Add(DRow1);
                    DtAllocate1 = DtData1;
                }


            DataRow DRow2 = null;
            DtData2.Columns.Add(new DataColumn("QPSNo", typeof(string)));
            DtData2.Columns.Add(new DataColumn("Description", typeof(string)));
            DtData2.Columns.Add(new DataColumn("Required", typeof(string)));
            DtData2.Columns.Add(new DataColumn("Acceptable", typeof(string)));
            DtData2.Columns.Add(new DataColumn("Pending", typeof(string)));
            DtData2.Columns.Add(new DataColumn("SINO", typeof(int)));




            for (int i = 0; i < FlxGrdGuage.Rows.Count - 1; i++)
            {
                DRow2 = DtData2.NewRow();
                DRow2["QPSNo"] = com.ToString();
                DRow2["Description"] = Convert.ToString(FlxGrdGuage[i + 1, 1]);
                DRow2["Required"] = Convert.ToString(FlxGrdGuage[i + 1, 2]);
                DRow2["Acceptable"] = Convert.ToString(FlxGrdGuage[i + 1, 3]);
                DRow2["Pending"] = Convert.ToString(FlxGrdGuage[i + 1, 4]);
                DRow2["SINO"] = Convert.ToInt32(i + 1);


                DtData2.Rows.Add(DRow2);
                DtAllocate2 = DtData2;
            }

            DataRow DRow3 = null;
            DtData3.Columns.Add(new DataColumn("QPSNo", typeof(string)));
            DtData3.Columns.Add(new DataColumn("Description", typeof(string)));
            DtData3.Columns.Add(new DataColumn("Required", typeof(string)));
            DtData3.Columns.Add(new DataColumn("Acceptable", typeof(string)));
            DtData3.Columns.Add(new DataColumn("Pending", typeof(string)));
            DtData3.Columns.Add(new DataColumn("SINO", typeof(int)));



            for (int i = 0; i < FlxGrdProcess.Rows.Count - 1; i++)
            {
                DRow3 = DtData3.NewRow();
                DRow3["QPSNo"] = com.ToString();
                DRow3["Description"] = Convert.ToString(FlxGrdProcess[i + 1, 1]);
                DRow3["Required"] = Convert.ToString(FlxGrdProcess[i + 1, 2]);
                DRow3["Acceptable"] = Convert.ToString(FlxGrdProcess[i + 1, 3]);
                DRow3["Pending"] = Convert.ToString(FlxGrdProcess[i + 1, 4]);
                DRow3["SINO"] = Convert.ToInt32(i + 1);


                DtData3.Rows.Add(DRow3);
                DtAllocate3 = DtData3;
            }

            DataRow DRow4 = null;
            DtData4.Columns.Add(new DataColumn("QPSNo", typeof(string)));
            DtData4.Columns.Add(new DataColumn("Description", typeof(string)));
            DtData4.Columns.Add(new DataColumn("Required", typeof(string)));
            DtData4.Columns.Add(new DataColumn("Acceptable", typeof(string)));
            DtData4.Columns.Add(new DataColumn("Pending", typeof(string)));
            DtData4.Columns.Add(new DataColumn("SINO", typeof(int)));



            for (int i = 0; i < FlxGrdPacking.Rows.Count - 1; i++)
            {
                DRow4 = DtData4.NewRow();
                DRow4["QPSNo"] = com.ToString();
                DRow4["Description"] = Convert.ToString(FlxGrdPacking[i + 1, 1]);
                DRow4["Required"] = Convert.ToString(FlxGrdPacking[i + 1, 2]);
                DRow4["Acceptable"] = Convert.ToString(FlxGrdPacking[i + 1, 3]);
                DRow4["Pending"] = Convert.ToString(FlxGrdPacking[i + 1, 4]);
                DRow4["SINO"] = Convert.ToInt32(i + 1);


                DtData4.Rows.Add(DRow4);
                DtAllocate4 = DtData4;
            }

            DataRow DRow5 = null;
            DtData5.Columns.Add(new DataColumn("QPSNo", typeof(string)));
            DtData5.Columns.Add(new DataColumn("WorkingProcedure", typeof(string)));
            DtData5.Columns.Add(new DataColumn("SINO", typeof(int)));




            for (int i = 0; i < FlxGrdSign.Rows.Count - 1; i++)
            {
                DRow5 = DtData5.NewRow();
                DRow5["QPSNo"] = com.ToString();
                DRow5["WorkingProcedure"] = Convert.ToString(FlxGrdSign[i + 1, 1]);
                DRow5["SINO"] = Convert.ToInt32(i + 1);



                DtData5.Rows.Add(DRow5);
                DtAllocate5 = DtData5;
            }

            DataRow DRow6 = null;
            DtData6.Columns.Add(new DataColumn("QPSNo", typeof(string)));
            DtData6.Columns.Add(new DataColumn("TeamMember", typeof(string)));
            DtData6.Columns.Add(new DataColumn("Approved", typeof(string)));
            DtData6.Columns.Add(new DataColumn("Remarks", typeof(string)));
            DtData6.Columns.Add(new DataColumn("SINO", typeof(int)));



            for (int i = 0; i < GrdSign.Rows.Count - 1; i++)
            {
                DRow6 = DtData6.NewRow();
                DRow6["QPSNo"] = com.ToString();
                DRow6["TeamMember"] = Convert.ToString(GrdSign[i + 1, 1]);
                DRow6["Approved"] = Convert.ToString(GrdSign[i + 1, 2]);
                DRow6["Remarks"] = Convert.ToString(GrdSign[i + 1, 3]);
                DRow6["SINO"] = Convert.ToInt32(i + 1);
                DtData6.Rows.Add(DRow6);
                DtAllocate6 = DtData6;
            }



            DtInsert = BL.InsertNPDQPS(com.ToString(), (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), TxtQPSNo.Text, TxtAccYear.Text,
            TxtLocationCode.Text, TxtCustCode.Text, TxtPartNo.Text, SWOT_MFG.MdlAuto.StrUserName, CmbApproved.Text,
            Approveddt.Text, FlagType, DtAllocate, DtAllocate1, DtAllocate2, DtAllocate3, DtAllocate4, DtAllocate5, TxtLocationName.Text, TxtCustName.Text, TxtPartName.Text,
            TxtPreparedBy.Text,TxtApprovedBy.Text,DtAllocate6);

            //Error Status
            ErrorResult = BL.checkErrorinDatatable(DtInsert);

            if (ErrorResult == "No Error")
            {
                MessageBox.Show("" + "'" + TxtQPSNo.Text + "'" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                //if ((BtnSubmit.Text == "&Update"))
                //{
                //    if (Convert.ToString(GrdSign.Cols[2].ToString()) != "No")
                //    {
                //        this.Refresh();
                //        this.Close();
                //        QPSApproval QPSApp = new QPSApproval();
                //        QPSApp.Dock = DockStyle.None;
                //        QPSApp.Location = new Point(1, 0);
                //        QPSApp.StartPosition = FormStartPosition.CenterParent;
                //        QPSApp.BringToFront();
                //        QPSApp.Show();
                //    }
                //}

                DtData.Rows.Clear();
                FGrdPPCapability.Rows.Count = 1;
                FlxGrdProduction.Rows.Count = 1;
                FlxGrdGuage.Rows.Count = 1;
                FlxGrdProcess.Rows.Count = 1;
                FlxGrdPacking.Rows.Count = 1;
                FlxGrdSign.Rows.Count = 1;
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Marketing", "Customer Enquiry");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FillGrid();
                DTPQPSDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                FGrdPPCapability.Rows.Count = 2;
                GrdSign.Rows.Count = 1;
                TxtLocationCode.Focus();
                TxtPreparedBy.Text = MdlAuto.StrUserName;
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }

        }
        public void call()
        {
            StrAction = "Update";
            BtnSubmit.Text = "&Update";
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
                    FGrdPPCapability.Rows.Count = 1;
                    FGrdPPCapability.Rows.Count = 2;
                    FlxGrdProduction.Rows.Count = 1;
                    FlxGrdProduction.Rows.Count = 2;
                    FlxGrdGuage.Rows.Count = 1;
                    FlxGrdGuage.Rows.Count = 2;
                    FlxGrdProcess.Rows.Count = 1;
                    FlxGrdProcess.Rows.Count = 2;
                    FlxGrdPacking.Rows.Count = 1;
                    FlxGrdPacking.Rows.Count = 2;
                    FlxGrdSign.Rows.Count = 1;
                    FlxGrdSign.Rows.Count = 2;
                    GrdSign.Rows.Count = 1;
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                    //AutoGen();
                    TxtLocationCode.Focus();
                    FillGrid();
                    TxtPreparedBy.Text = MdlAuto.StrUserName;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                //BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void FillGrid()
        {
            FlexEditPLCP.Rows.Count = 1;
            DataSet DS = new DataSet();
            DS = BL.selectNPDQPS("Fill", "", "", "", "", DTPEFrom.Text, DTPETo.Text);
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    FlexEditPLCP.Rows.Add();
                    //GrdSProcessInput.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["EntryNo"].ToString();
                    FlexEditPLCP[i + 1, 1] = DS.Tables[0].Rows[i]["QPSNo"].ToString();
                    FlexEditPLCP[i + 1, 2] = Convert.ToDateTime(DS.Tables[0].Rows[i]["QPSDate"]).ToString("dd/MM/yyyy");
                    FlexEditPLCP[i + 1, 3] = DS.Tables[0].Rows[i]["CustomerCode"].ToString();
                    FlexEditPLCP[i + 1, 4] = DS.Tables[0].Rows[i]["PartNo"].ToString();
                    //FlexEditPLCP[i + 1, 4] = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", DS.Tables[0].Rows[i]["CustomerCode"].ToString());

                }
            }
            SW.SWRowHeaderNoComp(FlexEditPLCP);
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
                }
                else
                {
                    if (SW.ValidateForm(this))
                    {
                        if (SW.SWFlxGridValidate(FGrdPPCapability))
                        {
                            if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                ChangeRecord(StrAction);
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

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                TxtELocationCode.Clear();
                TxtELocationName.Clear();
                    TxtECustCode.Clear();
                    TxtECustName.Clear();
                        TxtEPartNo.Clear();
                        TxtEPartName.Clear();
                        TxtEEntryNo.Clear();
                FillGrid();
                TxtELocationCode.Focus();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
            SW.SWRowHeaderNoComp(FlexEditPLCP);
        }
        public void DisplayHeaderTable(String QPSNo)
        {
            DataSet DS = new DataSet();
            DS = BL.selectNPDQPS("SelectHd",QPSNo, "", "", "","","");
            if (DS.Tables[0].Rows.Count > 0)
            {
                if (Convert.ToString(DS.Tables[0].Rows[0]["QPSDate"]) == "")
                {
                    DTPQPSDate.Text = "";
                }
                else
                {
                    DTPQPSDate.Text = Convert.ToDateTime(DS.Tables[0].Rows[0]["QPSDate"]).ToString("dd/MM/yyyy");
                }
                //  TxtEntryNo.Text = DS.Tables[0].Rows[0]["EntryNo"].ToString();
                TxtPartNo.Text = DS.Tables[0].Rows[0]["PartNo"].ToString();
                TxtPartName.Text = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", DS.Tables[0].Rows[0]["PartNo"].ToString());
                TxtCustCode.Text = DS.Tables[0].Rows[0]["CustomerCode"].ToString();
                TxtCustName.Text = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", DS.Tables[0].Rows[0]["CustomerCode"].ToString());
                TxtLocationCode.Text = DS.Tables[0].Rows[0]["LocationCode"].ToString();
                TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", DS.Tables[0].Rows[0]["LocationCode"].ToString());
                CmbApproved.Text = DS.Tables[0].Rows[0]["Approved"].ToString();
                if (Convert.ToString(DS.Tables[0].Rows[0]["ApprovedDt"]) == "")
                {
                    Approveddt.Text = "";
                }
                else
                {
                    Approveddt.Text = Convert.ToDateTime(DS.Tables[0].Rows[0]["ApprovedDt"]).ToString("dd/MM/yyyy");
                }
                TxtPreparedBy.Text = DS.Tables[0].Rows[0]["PreparedBy"].ToString();
                TxtApprovedBy.Text = DS.Tables[0].Rows[0]["ApprovedBy"].ToString();

            }
        }

        public void DisplayDtTable(String QPSNo)
        {
            FGrdPPCapability.Rows.Count = 1;
            DataSet DS = new DataSet();
            DS = BL.selectNPDQPS("SelectDt", QPSNo, "", "", "","","");
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    FGrdPPCapability.Rows.Add();
                    FGrdPPCapability[i + 1, 1] = DS.Tables[0].Rows[i]["Description"].ToString();
                    FGrdPPCapability[i + 1, 2] = DS.Tables[0].Rows[i]["Required"].ToString();
                    FGrdPPCapability[i + 1, 3] = DS.Tables[0].Rows[i]["Acceptable"].ToString();
                    FGrdPPCapability[i + 1, 4] = DS.Tables[0].Rows[i]["Pending"].ToString();

                }
            }
            SW.SWRowHeaderNoComp(FGrdPPCapability);
        }

        public void DisplayDtTable1(String QPSNo)
        {
            FlxGrdProduction.Rows.Count = 1;
            DataSet DS = new DataSet();
            DS = BL.selectNPDQPS("SelectProduction", QPSNo, "", "", "","","");
          
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    FlxGrdProduction.Rows.Add();
                    FlxGrdProduction[i + 1, 1] = DS.Tables[0].Rows[i]["Description"].ToString();
                    FlxGrdProduction[i + 1, 2] = DS.Tables[0].Rows[i]["Sample"].ToString();
                    FlxGrdProduction[i + 1, 3] = DS.Tables[0].Rows[i]["Characteristics"].ToString();
                    FlxGrdProduction[i + 1, 4] = DS.Tables[0].Rows[i]["Acceptable"].ToString();
                    FlxGrdProduction[i + 1, 5] = DS.Tables[0].Rows[i]["Pending"].ToString();
                  
                }
            }
            SW.SWRowHeaderNoComp(FlxGrdProduction);
        }


        public void DisplayDtTable2(String QPSNo)
        {
            FlxGrdGuage.Rows.Count = 1;
            DataSet DS = new DataSet();
            DS = BL.selectNPDQPS("SelectGuage", QPSNo, "", "", "","","");
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    FlxGrdGuage.Rows.Add();
                    FlxGrdGuage[i + 1, 1] = DS.Tables[0].Rows[i]["Description"].ToString();
                    FlxGrdGuage[i + 1, 2] = DS.Tables[0].Rows[i]["Required"].ToString();
                    FlxGrdGuage[i + 1, 3] = DS.Tables[0].Rows[i]["Acceptable"].ToString();
                    FlxGrdGuage[i + 1, 4] = DS.Tables[0].Rows[i]["Pending"].ToString();
                   

                }
            }
            SW.SWRowHeaderNoComp(FlxGrdGuage);
        }

        public void DisplayDtTable3(String QPSNo)
        {
            FlxGrdProcess.Rows.Count = 1;
            DataSet DS = new DataSet();
            DS = BL.selectNPDQPS("SelectProcess", QPSNo, "", "", "","","");
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    FlxGrdProcess.Rows.Add();
                    FlxGrdProcess[i + 1, 1] = DS.Tables[0].Rows[i]["Description"].ToString();
                    FlxGrdProcess[i + 1, 2] = DS.Tables[0].Rows[i]["Required"].ToString();
                    FlxGrdProcess[i + 1, 3] = DS.Tables[0].Rows[i]["Acceptable"].ToString();
                    FlxGrdProcess[i + 1, 4] = DS.Tables[0].Rows[i]["Pending"].ToString();


                }
            }
            SW.SWRowHeaderNoComp(FlxGrdProcess);
        }

        public void DisplayDtTable4(String QPSNo)
        {
            FlxGrdPacking.Rows.Count = 1;
            DataSet DS = new DataSet();
            DS = BL.selectNPDQPS("SelectPacking", QPSNo, "", "", "","","");
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    FlxGrdPacking.Rows.Add();
                    FlxGrdPacking[i + 1, 1] = DS.Tables[0].Rows[i]["Description"].ToString();
                    FlxGrdPacking[i + 1, 2] = DS.Tables[0].Rows[i]["Required"].ToString();
                    FlxGrdPacking[i + 1, 3] = DS.Tables[0].Rows[i]["Acceptable"].ToString();
                    FlxGrdPacking[i + 1, 4] = DS.Tables[0].Rows[i]["Pending"].ToString();


                }
            }
            SW.SWRowHeaderNoComp(FlxGrdPacking);
        }

        public void DisplayDtTable5(String QPSNo)
        {
            FlxGrdSign.Rows.Count = 1;
            DataSet DS = new DataSet();
            DS = BL.selectNPDQPS("NPDWorking", QPSNo, "", "", "", "", "");
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    FlxGrdSign.Rows.Add();
                    FlxGrdSign[i + 1, 1] = DS.Tables[0].Rows[i]["WorkingProcedure"].ToString();
                }
            }
            SW.SWRowHeaderNoComp(FlxGrdSign);
        }


        public void DisplayDtTable6(String QPSNo)
        {
            GrdSign.Rows.Count = 1;
            DataSet DS = new DataSet();
            DS = BL.selectNPDQPS("NPDSign", QPSNo, "", "", "", "", "");
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GrdSign.Rows.Add();
                    GrdSign[i + 1, 1] = DS.Tables[0].Rows[i]["TeamMember"].ToString();
                    GrdSign[i + 1, 2] = DS.Tables[0].Rows[i]["Approved"].ToString();
                    GrdSign[i + 1, 3] = DS.Tables[0].Rows[i]["Remarks"].ToString();

                }
            }
            SW.SWRowHeaderNoComp(GrdSign);
        }
        private void FrmQPS_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                //    Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsTIS", "Parent", "Process Input", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                // Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsTIS", "Parent", "Process Input", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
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
                        SW.SWComSearch("Select distinct b.ItemCode,a.ItemName,b.CustomerCode,c.CustomerName from Tbl_ItemHd a,Tbl_NpdPartMaster b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and b.CustomerCode=c.CustomerCode and b.ItemCode not in (select distinct d.PartNo from Tbl_QPSHd d where b.ItemCode=d.PartNo)", "Part", "b.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Asc", "b.CustomerCode", "Customer Code", "c.CustomerName", "Customer Name", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Entry":
                        string str4 = "select distinct QPSNo from Tbl_QPSHd where  QPSDate between convert(datetime, '" + (DTPEFrom.Text) + "',103) and convert(datetime,'" + (DTPETo.Text) + "',103) ";


                        if (TxtECustCode.Text != "")
                        {
                            str4 = str4 + "and" + " " + "CustomerCode=" + "'" + TxtECustCode.Text + "'";
                        }
                        if (TxtELocationCode.Text != "")
                        {
                            str4 = str4 + "and" + " " + "LocationCode=" + "'" + TxtELocationCode.Text + "'";
                        }
                        if (TxtEPartNo.Text != "")
                        {
                            str4 = str4 + "and" + " " + "PartNo=" + "'" + TxtEPartNo.Text + "'";
                        }

                        SW.SWComSearch(str4, "Entry", "QPSNo", "", this, "where", "Entry No", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        //SW.SWComSearch("select distinct QPSNo,PartNo,CustomerName from Tbl_QPSHd ", "Entry", "QPSNo", "PartNo", this, "", "Entry No", "Part No", "Asc", "CustomerName", "Customer Name", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Customer":
                        SW.SWComSearch("select distinct CustomerCode,CustomerName from Tbl_Customer ", "Customer", "CustomerCode", "CustomerName", this, "", "Customer Code", "Customer Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "SPart":
                        string str2 = "select distinct PartNo,PartName from Tbl_QPSHd where  QPSDate between convert(datetime, '" + (DTPEFrom.Text) + "',103) and convert(datetime,'" + (DTPETo.Text) + "',103) ";


                        if (TxtECustCode.Text != "")
                        {
                            str2 = str2 + "and" + " " + "CustomerCode=" + "'" + TxtECustCode.Text + "'";
                        }
                        if (TxtELocationCode.Text != "")
                        {
                            str2 = str2 + "and" + " " + "LocationCode=" + "'" + TxtELocationCode.Text + "'";
                        }
                        if (TxtEEntryNo.Text != "")
                        {
                            str2 = str2 + "and" + " " + "QPSNo=" + "'" + TxtEEntryNo.Text + "'";
                        }

                        SW.SWComSearch(str2, "SPart", "PartNo", "PartName", this, "where", "PartNo", "PartName", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");



                        //SW.SWComSearch("select distinct PartNo,PartName from Tbl_QPSHd ", "SPart", "PartNo", "PartName", this, "", "Part No", "Part Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "SLocation":

                        string str1 = "select distinct LocationCode,Locationname from Tbl_QPSHd where  QPSDate between convert(datetime, '" + (DTPEFrom.Text) + "',103) and convert(datetime,'" + (DTPETo.Text) + "',103) ";


                        if (TxtECustCode.Text != "")
                        {
                            str1 = str1 + "and" + " " + "CustomerCode=" + "'" + TxtECustCode.Text + "'";
                        }
                        if (TxtEPartNo.Text != "")
                        {
                            str1 = str1 + "and" + " " + "PartNo=" + "'" + TxtEPartNo.Text + "'";
                        }
                        if (TxtEEntryNo.Text != "")
                        {
                            str1 = str1 + "and" + " " + "QPSNo=" + "'" + TxtEEntryNo.Text + "'";
                        }
                       
                        SW.SWComSearch(str1, "SLocation", "LocationCode", "Locationname", this, "where", "LocationCode", "Locationname", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

   //SW.SWComSearch("select distinct LocationCode,LocationName from Tbl_QPSHd ", "SLocation", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "SCustomer":
                        string str3 = "select distinct CustomerCode,CustomerName from Tbl_QPSHd where  QPSDate between convert(datetime, '" + (DTPEFrom.Text) + "',103) and convert(datetime,'" + (DTPETo.Text) + "',103) ";


                        if (TxtEPartNo.Text != "")
                        {
                            str3 = str3 + "and" + " " + "PartNo=" + "'" + TxtEPartNo.Text + "'";
                        }
                        if (TxtELocationCode.Text != "")
                        {
                            str3 = str3 + "and" + " " + "LocationCode=" + "'" + TxtELocationCode.Text + "'";
                        }
                        if (TxtEEntryNo.Text != "")
                        {
                            str3 = str3 + "and" + " " + "QPSNo=" + "'" + TxtEEntryNo.Text + "'";
                        }

                        SW.SWComSearch(str3, "SCustomer", "CustomerCode", "CustomerName", this, "where", "CustomerCode", "CustomerName", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");



                        //SW.SWComSearch("select distinct CustomerCode,CustomerName from Tbl_QPSHd ", "Customer", "CustomerCode", "CustomerName", this, "", "Customer Code", "Customer Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "ApprovedBy":
                        SW.SWComSearch("select distinct EmployeeCode,EmployeeName from Tbl_EmployeeMaster ", "ApprovedBy", "EmployeeCode", "EmployeeName", this, "", "Employee Code", "Employee Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "Employee":
                        SW.SWComSearch("Select distinct c.EmployeeCode,b.EmployeeCode from Tbl_NPDCFTHd a,Tbl_NPDCFTDt b,Tbl_EmployeeMaster c where a.CFTNo=b.CFTNo and b.EmployeeCode=c.EmployeeName and a.PartNo='" + TxtPartNo.Text + "'", "Employee", "c.EmployeeCode", "b.EmployeeCode", this, "", "Employee Code", "Employee Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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
                        TxtEEntryNo.Text = FrmView.listvar;
                        break;
                    case "Part":
                        TxtPartNo.Text = FrmView.listvar;
                        TxtPartName.Text = FrmView.ListSubVar;
                        TxtCustCode.Text = FrmView.ListSubVar1;
                        TxtCustName.Text = FrmView.ListSubVar2;
                        CmbApproved.Text = SW.SWGet_Name("Status", "Tbl_NPDPCPLHd", "PartNo", FrmView.listvar);
                        if (CmbApproved.Text == "Yes")
                        {
                            CmbApproved.BackColor = Color.Green;
                            CmbApproved.SelectedItem = false;
                        }

                        else if (CmbApproved.Text == "No")
                        {
                            CmbApproved.BackColor = Color.Red;
                        }

                        var dbDate = SW.SWGet_Name("PCPLDate", "Tbl_NPDPCPLHd", "PartNo", FrmView.listvar);
                        
                        if (string.IsNullOrEmpty(dbDate))
                        {
                            // No date in database → fill current date
                            Approveddt.Text = DateTime.Now.ToString("dd/MM/yyyy");
                        }
                        else
                        {
                            // Database date exists → show that
                            Approveddt.Text = Convert.ToDateTime(dbDate).ToString("dd/MM/yyyy");
                        }

                        break;
                    //case "Customer":
                    //    TxtCustCode.Text = FrmView.listvar;
                    //    TxtCustName.Text = FrmView.ListSubVar;
                    //    break;

                    case "SPart":
                        TxtEPartNo.Text = FrmView.listvar;
                        TxtEPartName.Text = FrmView.ListSubVar;
                        break;
                    case "SLocation":
                        TxtELocationCode.Text = FrmView.listvar;
                        TxtELocationName.Text = FrmView.ListSubVar;
                        break;
                    case "SCustomer":
                        TxtECustCode.Text = FrmView.listvar;
                        TxtECustName.Text = FrmView.ListSubVar;
                        break;
                    case "ApprovedBy":
                        TxtApprovedBy.Text = FrmView.ListSubVar;
                        break;
                    case "Employee":
                        int selectedRow = GrdSign.Row;
                        if (SW.SWFlexGridCheckReapted(GrdSign, FrmView.ListSubVar, 1))
                        {
                            GrdSign[selectedRow, 1] = FrmView.ListSubVar;
                            GrdSign[selectedRow, 2] = "Waiting";
                C1.Win.C1FlexGrid.CellStyle cs = this.GrdSign.Styles.Add("myStyle");
	            cs.Font = new Font("Tahoma", 10, FontStyle.Bold);
                //cs.ForeColor = Color.Green;
                cs.BackColor = Color.Green;
                this.GrdSign.SetCellStyle(1, 2, "myStyle");
                            
                        }
                        else
                        {
                            MessageBox.Show("This Employee Name are Already Exist", SW.strCompanyName);
                        }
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "QPS");
                    FrmV.Show(this);

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Customer");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "QPS");
                    FrmV.Show(this);

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void TxtPartNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Part");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "QPS");
                    FrmV.Show(this);

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtELocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("SLocation");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "QPS");
                    FrmV.Show(this);

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtECustCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("SCustomer");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "QPS");
                    FrmV.Show(this);

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEPartNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("SPart");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "QPS");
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
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "QPS");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Customer");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "QPS");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;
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
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Part");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "QPS");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void TxtELocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("SLocation");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "QPS");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtECustCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("SCustomer");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "QPS");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEPartNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("SPart");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "QPS");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "QPS");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Customer");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "QPS");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPartNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Part");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "QPS");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtELocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("SLocation");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "QPS");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtECustCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("SCustomer");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "QPS");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEPartNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("SPart");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "QPS");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEEntryNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Entry");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "QPS");
                    FrmV.Show(this);

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEEntryNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Entry");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "QPS");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEEntryNo_KeyPress(object sender, KeyPressEventArgs e)
        {

            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Entry");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "QPS");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FGrdPPCapability_KeyDown(object sender, KeyEventArgs e)
        {
            int selectedRow = FGrdPPCapability.Row;
            int keyCode = (int)Keys.F1;
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FGrdPPCapability, FGrdPPCapability.Cols.Count, 13);
            }
            else
            {
                e.SuppressKeyPress = false;
            }

            if (e.KeyCode == Keys.F2)
            {
                if (MessageBox.Show("Do you want to Delete the Row?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    SW.C1RowDelete(FGrdPPCapability);
                }
            }

            if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(FGrdPPCapability);

            }
            SW.SWRowHeaderNocomp(FGrdPPCapability);
        }

        private void FlxGrdProduction_KeyDown(object sender, KeyEventArgs e)
        {
            int selectedRow = FlxGrdProduction.Row;
            int keyCode = (int)Keys.F1;
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FlxGrdProduction, FlxGrdProduction.Cols.Count, 13);
            }
            else
            {
                e.SuppressKeyPress = false;
            }

            if (e.KeyCode == Keys.F2)
            {
                if (MessageBox.Show("Do you want to Delete the Row?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    SW.C1RowDelete(FlxGrdProduction);
                }
            }

            if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(FlxGrdProduction);

            }
            SW.SWRowHeaderNocomp(FlxGrdProduction);
        }

        private void FlxGrdGuage_KeyDown(object sender, KeyEventArgs e)
        {
            int selectedRow = FlxGrdGuage.Row;
            int keyCode = (int)Keys.F1;
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FlxGrdGuage, FlxGrdGuage.Cols.Count, 13);
            }
            else
            {
                e.SuppressKeyPress = false;
            }

            if (e.KeyCode == Keys.F2)
            {
                if (MessageBox.Show("Do you want to Delete the Row?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    SW.C1RowDelete(FlxGrdGuage);
                }
            }

            if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(FlxGrdGuage);

            }
            SW.SWRowHeaderNocomp(FlxGrdGuage);
        }

        private void FlxGrdProcess_KeyDown(object sender, KeyEventArgs e)
        {
            int selectedRow = FlxGrdProcess.Row;
            int keyCode = (int)Keys.F1;
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FlxGrdProcess, FlxGrdProcess.Cols.Count, 13);
            }
            else
            {
                e.SuppressKeyPress = false;
            }

            if (e.KeyCode == Keys.F2)
            {
                if (MessageBox.Show("Do you want to Delete the Row?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    SW.C1RowDelete(FlxGrdProcess);
                }
            }

            if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(FlxGrdProcess);

            }
            SW.SWRowHeaderNocomp(FlxGrdProcess);
        }

        private void FlxGrdPacking_KeyDown(object sender, KeyEventArgs e)
        {
            int selectedRow = FlxGrdPacking.Row;
            int keyCode = (int)Keys.F1;
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FlxGrdPacking, FlxGrdPacking.Cols.Count, 13);
            }
            else
            {
                e.SuppressKeyPress = false;
            }

            if (e.KeyCode == Keys.F2)
            {
                if (MessageBox.Show("Do you want to Delete the Row?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    SW.C1RowDelete(FlxGrdPacking);
                }
            }

            if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(FlxGrdPacking);

            }
            SW.SWRowHeaderNocomp(FlxGrdPacking);
        }

        private void FlxGrdSign_KeyDown(object sender, KeyEventArgs e)
        {
            int selectedRow = FlxGrdSign.Row;
            int keyCode = (int)Keys.F1;
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FlxGrdSign, FlxGrdSign.Cols.Count, 13);
            }
            else
            {
                e.SuppressKeyPress = false;
            }

            if (e.KeyCode == Keys.F2)
            {
                if (MessageBox.Show("Do you want to Delete the Row?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    SW.C1RowDelete(FlxGrdSign);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                e.SuppressKeyPress = true;
                SW.C1RowInsert(FlxGrdSign);
                SW.SWRowHeaderNocomp(FlxGrdSign);
            }
           
            SW.SWRowHeaderNocomp(FlxGrdSign);
        }

        private void FlexEditPLCP_MouseClick(object sender, MouseEventArgs e)
       {
            try
            {
                if (FlexEditPLCP.MouseRow > 0)
                {
                    int CurrentRow = FlexEditPLCP.Row;
                    if (CurrentRow >= 1)
                    {
                        if (Convert.ToString(FlexEditPLCP[CurrentRow, 1]) != "" || Convert.ToString(FlexEditPLCP[CurrentRow, 1]) != null)
                        {
                            if (FlexEditPLCP.ColSel == 5)
                            {
                                SW.SetFunctionalrights("Marketing", "Customer Schedule");
                                //  MonthlySchedule_Activated("", e);
                                StrAction = "Update";
                                BtnSubmit.Text = "&Update";
                                string sp = Convert.ToString(FlexEditPLCP[CurrentRow, 1]);
                                string[] sps;
                                sps = sp.Split("/".ToCharArray());
                                TxtQPSNo.Text = Convert.ToString(FlexEditPLCP[CurrentRow, 1]).Substring(sps[0].Length - 5, 5);
                                //TxtSchAcc.Text = sps[1];
                                DisplayHeaderTable(sp);
                                DisplayDtTable(sp);
                                DisplayDtTable1(sp);
                                DisplayDtTable2(sp);
                                DisplayDtTable3(sp);
                                DisplayDtTable4(sp);
                                DisplayDtTable5(sp);
                                DisplayDtTable6(sp);
                                tabControl1.SelectedTab = Add;

                                SW.SWFormButtonStatus(this, "Update");
                                TxtPreparedBy.Text = MdlAuto.StrUserName;

                                FlexEditPLCP.Col = 1;
                            }
                            else if (FlexEditPLCP.ColSel == 6)
                            {

                                StrAction = "Delete";
                                FlexEditPLCP.Col = 1;
                                string SchNo = Convert.ToString(FlexEditPLCP[CurrentRow, 1]);
                                //string TblSchNo = SW.SWGet_Name("MonthSchNo", "Tbl_SchMonthHd", "MonthSchNo", SchNo);
                                //if (SchNo == TblSchNo)
                                //{
                                //if (SW.ChkReverseData("This Schedule No", "Tbl_SchAmdHd", "MonthSchNo", Convert.ToString(FlexEditPLCP[CurrentRow, 1]), "", "", "Schedule Amendment"))
                                //{
                                    if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                    {
                                        String StrDeleteErrorResult;
                                        DataTable DeleteDtData = new DataTable();
                                        DeleteDtData = BL.DeleteNPDQPS(Convert.ToString(FlexEditPLCP[CurrentRow, 1]), "Delete","","","","","");

                                        StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                        if (StrDeleteErrorResult == "547")
                                        {
                                            MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                        }
                                        else if (StrDeleteErrorResult == "No Error")
                                        {
                                            MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                            TxtQPSNo.Clear();
                                            FillGrid();
                                            FlexEditPLCP.Rows.Count = 1;
                                            SW.SWCntrlsClear(this);
                                            StrAction = "Save";
                                            SW.SWFormButtonStatus(this, "Save");
                                            FlexEditPLCP.Rows.Count = 2;
                                            int Row = FlexEditPLCP.Row;
                                            TxtPreparedBy.Text = MdlAuto.StrUserName;
                                            //SW.AccyearValidation(TxtFrom, TxtTo, DTP4, DTP5);
                                            //DTP4.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));


                                        }
                                        else
                                        {
                                            MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                                        }
                                    }

                                    //}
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

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            FlexEditPLCP.Rows.Count = 1;

            DataSet DS = new DataSet();
            DS = BL.selectNPDQPS("Get", TxtEEntryNo.Text, TxtELocationCode.Text, TxtECustCode.Text, TxtEPartNo.Text, DTPEFrom.Text, DTPETo.Text);

            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    FlexEditPLCP.Rows.Add();
                    // FlexAppotEdit[i + 1, 0] = DS.Rows[i]["RowNumber"].ToString();

                    FlexEditPLCP[i + 1, 1] = DS.Tables[0].Rows[i]["QPSNo"].ToString();
                    FlexEditPLCP[i + 1, 2] = Convert.ToDateTime(DS.Tables[0].Rows[i]["QPSDate"]).ToString("dd/MM/yyyy");
                    FlexEditPLCP[i + 1, 3] = DS.Tables[0].Rows[i]["CustomerCode"].ToString();
                    FlexEditPLCP[i + 1, 4] = DS.Tables[0].Rows[i]["CustomerName"].ToString();
                }
            }
            SW.SWRowHeaderNocomp(FlexEditPLCP);
        }

        private void FrmQPS_Load(object sender, EventArgs e)
        {
            try
            {


                SW.SWRowHeaderNoComp(FGrdPPCapability);
                SW.SWRowHeaderNoComp(FlxGrdProduction);
                SW.SWRowHeaderNoComp(FlxGrdGuage);
                SW.SWRowHeaderNocomp(FlxGrdProcess);
                SW.SWRowHeaderNoComp(FlxGrdPacking);
                SW.SWRowHeaderNocomp(FlxGrdSign);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");

                //DataRow DRow6 = null;
                DtData6.Columns.Add(new DataColumn("QPSNo", typeof(string)));
                DtData6.Columns.Add(new DataColumn("TeamMember", typeof(string)));
                DtData6.Columns.Add(new DataColumn("Approved", typeof(string)));
                DtData6.Columns.Add(new DataColumn("Remarks", typeof(string)));
                DtData6.Columns.Add(new DataColumn("SINO", typeof(int)));

                GrdSign.Cols[2].Editor = CmbStatus;

                //AutoGen();
                FillGrid();
                if (TxtQPSNo.Text == "")
                {
                    CodeGen();
                }
                TxtLocationCode.Focus();
                TxtPreparedBy.Text = MdlAuto.StrUserName;
             
               
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                //BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void tabControl1_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (tabControl1.SelectedTab.Text == "Edit")
                {
                    SW.SWCntrlsClear(this);
                    //FlxGrdMeasureSysAnalysis.Rows.Count = 1;

                    CodeGen();
                    StrAction = "Save";
                    FillGrid();
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    TxtPreparedBy.Text = MdlAuto.StrUserName;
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
                        TxtPreparedBy.Text = MdlAuto.StrUserName;
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
            SW.SWRowHeaderNoComp(FlexEditPLCP);
        }

        private void label12_Click(object sender, EventArgs e)
        {

        }

        private void TxtApprovedBy_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                Callsearch("ApprovedBy");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "QPS");
                FrmV.Show(this);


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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "QPS");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void button1_Click(object sender, EventArgs e)
        {
            FillGrid();
            SW.SWRowHeaderNoComp(FlexEditPLCP);
            TxtELocationCode.Clear();
            TxtELocationName.Clear();
            TxtECustCode.Clear();
            TxtECustName.Clear();
            TxtEPartNo.Clear();
            TxtEPartName.Clear();
            TxtEEntryNo.Clear();
        }

        private void button2_Click(object sender, EventArgs e)
        {
            SFill();
        }

        private void SFill()
        {
            FlexEditPLCP.Rows.Count = 1;
            DataSet DS = new DataSet();
            DS = BL.selectNPDQPS("Get", TxtEEntryNo.Text, TxtELocationCode.Text, TxtECustCode.Text, TxtEPartNo.Text, DTPEFrom.Text, DTPETo.Text);
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    FlexEditPLCP.Rows.Add();
                    FlexEditPLCP[i + 1, 1] = DS.Tables[0].Rows[i]["QPSNo"].ToString();
                    FlexEditPLCP[i + 1, 2] = DS.Tables[0].Rows[i]["QPSDate"].ToString();
                    FlexEditPLCP[i + 1, 3] = DS.Tables[0].Rows[i]["CustomerCode"].ToString();
                    FlexEditPLCP[i + 1, 4] = DS.Tables[0].Rows[i]["PartNo"].ToString();
                }
            }
            SW.SWRowHeaderNocomp(FlexEditPLCP);

        }

        private void dateTimePicker3_ValueChanged(object sender, EventArgs e)
        {
            Approveddt.Text = Convert.ToDateTime((dateTimePicker3.Text)).ToString("dd/MM/yyyy");
        }

        private void GrdSign_DoubleClick(object sender, EventArgs e)
        {
            int selectedRow = GrdSign.Row;
            if (GrdSign.ColSel == 1)
            {
                {
                    Callsearch("Employee");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "QPS");
                    FrmV.ShowDialog(this);
                }
            }
        }

        private void GrdSign_KeyDown(object sender, KeyEventArgs e)
        {
         if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
            }
        if (e.KeyCode == Keys.F1)
            {
                if (GrdSign.ColSel == 1)
                {
                    Callsearch("Employee");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "QPS");
                    FrmV.Show(this);
                }
            }
        if (e.KeyCode == Keys.F2)
            {
                if (GrdSign.Rows.Count > 1)
                {
                    SW.C1RowDelete(GrdSign);
                    SW.SWRowHeaderNocomp(GrdSign);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                e.SuppressKeyPress = true;
                SW.C1RowInsert(GrdSign);
                SW.SWRowHeaderNocomp(GrdSign);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(GrdSign, GrdSign.Cols.Count, 13);
                SW.SWRowHeaderNocomp(GrdSign);
            }
        }

        private void CmbApproved_SelectedIndexChanged(object sender, EventArgs e)
        {
           
        }

        private void CmbApproved_Leave(object sender, EventArgs e)
        {
            if (CmbApproved.Text == "Yes")
            {
                CmbApproved.BackColor = Color.Green;
                CmbApproved.SelectedItem = false;
            }

            else if (CmbApproved.Text == "No")
            {
                CmbApproved.BackColor = Color.Red;
            }
        }

        private void CmbApproved_BackColorChanged(object sender, EventArgs e)
        {
            if (CmbApproved.Text == "Yes")
            {
                CmbApproved.BackColor = Color.Green;
                CmbApproved.SelectedItem = false;
            }

            else if (CmbApproved.Text == "No")
            {
                CmbApproved.BackColor = Color.Red;
            }
        }

        private void CmbApproved_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = false;
        }

        private void GrdSign_Click(object sender, EventArgs e)
        {
            //int selectedRow = GrdSign.Row;
            //if (Convert.ToString(GrdSign[selectedRow, 2]) == "Yes")
            //{
            //     C1.Win.C1FlexGrid.CellStyle cs = this.GrdSign.Styles.Add("myStyle");
            //    cs.Font = new Font("Tahoma", 10, FontStyle.Bold);
            //    cs.BackColor = Color.Green;
            //    this.GrdSign.SetCellStyle(selectedRow, 2, "myStyle");
            //}
            //else if (Convert.ToString(GrdSign[selectedRow, 2]) == "Waiting")
            //    {
            //    C1.Win.C1FlexGrid.CellStyle cs = this.GrdSign.Styles.Add("myStyle");
            //    cs.Font = new Font("Tahoma", 10, FontStyle.Bold);
            //    cs.BackColor = Color.OrangeRed;
            //    this.GrdSign.SetCellStyle(selectedRow, 2, "myStyle");
                   
            //    }
            //else if (Convert.ToString(GrdSign[selectedRow, 2]) == "No")
            //    {
            //    C1.Win.C1FlexGrid.CellStyle cs = this.GrdSign.Styles.Add("myStyle");
            //    cs.Font = new Font("Tahoma", 10, FontStyle.Bold);
            //    cs.BackColor = Color.Red;
            //    this.GrdSign.SetCellStyle(selectedRow, 2, "myStyle");
               
            //    }
            }

        private void GrdSign_Leave(object sender, EventArgs e)
        {
            //int selectedRow = GrdSign.Row;
            //if (Convert.ToString(GrdSign[selectedRow, 2]) == "Yes")
            //{
            //    C1.Win.C1FlexGrid.CellStyle cs = this.GrdSign.Styles.Add("myStyle");
            //    cs.Font = new Font("Tahoma", 10, FontStyle.Bold);
            //    cs.BackColor = Color.Green;
            //    this.GrdSign.SetCellStyle(selectedRow, 2, "myStyle");
            //}
            //else if (Convert.ToString(GrdSign[selectedRow, 2]) == "Waiting")
            //{
            //    C1.Win.C1FlexGrid.CellStyle cs = this.GrdSign.Styles.Add("myStyle");
            //    cs.Font = new Font("Tahoma", 10, FontStyle.Bold);
            //    cs.BackColor = Color.OrangeRed;
            //    this.GrdSign.SetCellStyle(1, 2, "myStyle");

            //}
            //else if (Convert.ToString(GrdSign[selectedRow, 2]) ==  "No")
            //{
            //    C1.Win.C1FlexGrid.CellStyle cs = this.GrdSign.Styles.Add("myStyle");
            //    cs.Font = new Font("Tahoma", 10, FontStyle.Bold);
            //    cs.BackColor = Color.Red;
            //    this.GrdSign.SetCellStyle(selectedRow, 2, "myStyle");

            //}
        }

        private void GrdSign_KeyPress(object sender, KeyPressEventArgs e)
        {
            //int selectedRow = GrdSign.Row;
            //if (Convert.ToString(GrdSign[selectedRow, 2]) == "Yes")
            //{
            //    C1.Win.C1FlexGrid.CellStyle cs = this.GrdSign.Styles.Add("myStyle");
            //    cs.Font = new Font("Tahoma", 10, FontStyle.Bold);
            //    cs.BackColor = Color.Green;
            //    this.GrdSign.SetCellStyle(selectedRow, 2, "myStyle");
            //}
            //else if (Convert.ToString(GrdSign[selectedRow, 2]) == "Waiting")
            //{
            //    C1.Win.C1FlexGrid.CellStyle cs = this.GrdSign.Styles.Add("myStyle");
            //    cs.Font = new Font("Tahoma", 10, FontStyle.Bold);
            //    cs.BackColor = Color.OrangeRed;
            //    this.GrdSign.SetCellStyle(selectedRow, 2, "myStyle");

            //}
            //else if (Convert.ToString(GrdSign[selectedRow, 2]) == "No")
            //{
            //    C1.Win.C1FlexGrid.CellStyle cs = this.GrdSign.Styles.Add("myStyle");
            //    cs.Font = new Font("Tahoma", 10, FontStyle.Bold);
            //    cs.BackColor = Color.Red;
            //    this.GrdSign.SetCellStyle(selectedRow, 2, "myStyle");

            //}

            ////if (CmbStatus.Text == "Yes")
            ////{
            ////    C1.Win.C1FlexGrid.CellStyle cs = this.GrdSign.Styles.Add("myStyle");
            ////    cs.Font = new Font("Tahoma", 10, FontStyle.Bold);
            ////    cs.BackColor = Color.Green;
            ////    this.GrdSign.SetCellStyle(1, 2, "myStyle");
            ////}
            ////else if (CmbStatus.Text == "Waiting")
            ////{
            ////    C1.Win.C1FlexGrid.CellStyle cs = this.GrdSign.Styles.Add("myStyle");
            ////    cs.Font = new Font("Tahoma", 10, FontStyle.Bold);
            ////    cs.BackColor = Color.OrangeRed;
            ////    this.GrdSign.SetCellStyle(1, 2, "myStyle");

            ////}
            ////else if (CmbStatus.Text == "No")
            ////{
            ////    C1.Win.C1FlexGrid.CellStyle cs = this.GrdSign.Styles.Add("myStyle");
            ////    cs.Font = new Font("Tahoma", 10, FontStyle.Bold);
            ////    cs.BackColor = Color.Red;
            ////    this.GrdSign.SetCellStyle(1, 2, "myStyle");

            ////}
        }

        private void CmbStatus_SelectedIndexChanged(object sender, EventArgs e)
        {
            //int selectedRow = GrdSign.Row;
            //if (Convert.ToString(GrdSign[selectedRow, 2]) == "Yes")
            //{
            //    C1.Win.C1FlexGrid.CellStyle cs = this.GrdSign.Styles.Add("myStyle");
            //    cs.Font = new Font("Tahoma", 10, FontStyle.Bold);
            //    cs.BackColor = Color.Green;
            //    this.GrdSign.SetCellStyle(selectedRow, 2, "myStyle");
            //}
            //else if (Convert.ToString(GrdSign[selectedRow, 2]) == "Waiting")
            //{
            //    C1.Win.C1FlexGrid.CellStyle cs = this.GrdSign.Styles.Add("myStyle");
            //    cs.Font = new Font("Tahoma", 10, FontStyle.Bold);
            //    cs.BackColor = Color.OrangeRed;
            //    this.GrdSign.SetCellStyle(selectedRow, 2, "myStyle");

            //}
            //else if (Convert.ToString(GrdSign[selectedRow, 2]) == "No")
            //{
            //    C1.Win.C1FlexGrid.CellStyle cs = this.GrdSign.Styles.Add("myStyle");
            //    cs.Font = new Font("Tahoma", 10, FontStyle.Bold);
            //    cs.BackColor = Color.Red;
            //    this.GrdSign.SetCellStyle(selectedRow, 2, "myStyle");

            //}
        }

        private void CmbStatus_Leave(object sender, EventArgs e)
        {
            //int selectedRow = GrdSign.Row;
            //if (Convert.ToString(GrdSign[selectedRow, 2]) == "Yes")
            //{
            //    C1.Win.C1FlexGrid.CellStyle cs = this.GrdSign.Styles.Add("myStyle");
            //    cs.Font = new Font("Tahoma", 10, FontStyle.Bold);
            //    cs.BackColor = Color.Green;
            //    this.GrdSign.SetCellStyle(selectedRow, 2, "myStyle");
            //}
            //else if (Convert.ToString(GrdSign[selectedRow, 2]) == "Waiting")
            //{
            //    C1.Win.C1FlexGrid.CellStyle cs = this.GrdSign.Styles.Add("myStyle");
            //    cs.Font = new Font("Tahoma", 10, FontStyle.Bold);
            //    cs.BackColor = Color.OrangeRed;
            //    this.GrdSign.SetCellStyle(selectedRow, 2, "myStyle");

            //}
            //else if (Convert.ToString(GrdSign[selectedRow, 2]) == "No")
            //{
            //    C1.Win.C1FlexGrid.CellStyle cs = this.GrdSign.Styles.Add("myStyle");
            //    cs.Font = new Font("Tahoma", 10, FontStyle.Bold);
            //    cs.BackColor = Color.Red;
            //    this.GrdSign.SetCellStyle(selectedRow, 2, "myStyle");

            //}
        }

        private void CmbStatus_KeyPress(object sender, KeyPressEventArgs e)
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
        }
    }

