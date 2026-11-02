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
using System.IO;


namespace SWOT_MFG
{
    public partial class FrmNPDFeasibility : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult, TmpInc, ErrorResult;
        int IncNo;
        int _intIncNo;
        DataTable dt = new DataTable();
        DataSet dt1 = new DataSet();
        SqlConnection con;
        SqlCommand cmd;
        SqlDataReader TheReader;
        String FilePath = "";
        DataTable DtData7 = new DataTable();
        DataTable DtAllocate7 = new DataTable();
        DataRow DRow7;
        String UplodeFile = "";
        string FileExtension = "";
        DataTable DtData8 = new DataTable();
        DataTable DtAllocate8 = new DataTable();
        DataTable DtAllocate = new DataTable();
        //DataTable DtData2 = new DataTable();
        DataRow DRow8;
        ////DataRow DRow2;

        private int _activeRowIndex = -1;

        public FrmNPDFeasibility()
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


        private void FrmFR_Load(object sender, EventArgs e)
        {
            try
            {
                GrdFill();

                //GrdFill1();
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                //AutoGen();
                FillGrid();
                CodeGen();
                TxtLocationCode.Focus();
               
                SW.SWRowHeaderNocomp1(GrdProdCapacity);
                SW.SWRowHeaderNo(GrdFeasibilityRev);
                //BtnPreview.Enabled = false;

                DtData7.Columns.Add(new DataColumn("InnEnquiryNo", typeof(String)));
                DtData7.Columns.Add(new DataColumn("InnEnquiryDate", typeof(String)));
                DtData7.Columns.Add(new DataColumn("InnCustomerCode", typeof(String)));
                DtData7.Columns.Add(new DataColumn("InnCustomerName", typeof(String)));
                DtData7.Columns.Add(new DataColumn("InnPartCode", typeof(String)));
                DtData7.Columns.Add(new DataColumn("InnPartName", typeof(String)));
                DtData7.Columns.Add(new DataColumn("DocNo", typeof(String)));
                DtData7.Columns.Add(new DataColumn("DocName", typeof(String)));
                DtData7.Columns.Add(new DataColumn("DocUpload", typeof(String)));

                DtData8.Columns.Add(new DataColumn("Description", typeof(string)));
                DtData8.Columns.Add(new DataColumn("Requirement", typeof(string)));



                DtData.Columns.Add(new DataColumn("EntryNo", typeof(string)));
                DtData.Columns.Add(new DataColumn("Description", typeof(string)));
                DtData.Columns.Add(new DataColumn("Requirement", typeof(string)));
                DtData.Columns.Add(new DataColumn("Availability", typeof(string)));
                DtData.Columns.Add(new DataColumn("Remarks", typeof(string)));
                DtData.Columns.Add(new DataColumn("SINO", typeof(int)));


                DtData2.Columns.Add(new DataColumn("EntryNo", typeof(string)));
                DtData2.Columns.Add(new DataColumn("ProcessesIdentified", typeof(string)));
                DtData2.Columns.Add(new DataColumn("EquipmentReq", typeof(string)));
                DtData2.Columns.Add(new DataColumn("Available", typeof(string)));
                DtData2.Columns.Add(new DataColumn("Remarks", typeof(string)));
                DtData2.Columns.Add(new DataColumn("SINO", typeof(int)));




                //DataTable DtData2 = new DataTable();

                //{
                //    GrdEquipReq.Rows.Count = 3;
                //    GrdEquipReq.Rows.Fixed = 2;
                //    int s = 0;

                //    s = DtData2.Rows.Count * 1;
                //    GrdEquipReq.Cols.Count = s + 4;
                //    //GrdProcessPart.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                //    GrdEquipReq.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.RestrictCols;
                //    GrdEquipReq[0, 0] = "SI.No";
                //    GrdEquipReq[1, 0] = "SI.No";
                //    GrdEquipReq.Cols[0].AllowMerging = true;
                //    GrdEquipReq.Cols[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;




                //    GrdEquipReq.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.RestrictCols;
                //    GrdEquipReq[0, 1] = "ProcessesIdentified";
                //    GrdEquipReq[1, 1] = "ProcessesIdentified";
                //    GrdEquipReq.Cols[1].AllowMerging = true;
                //    GrdEquipReq.Cols[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

                //    GrdEquipReq.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.RestrictCols;
                //    GrdEquipReq[0, 2] = "EquipmentReq";
                //    GrdEquipReq[1, 2] = "EquipmentReq";
                //    GrdEquipReq.Cols[2].AllowMerging = true;
                //    GrdEquipReq.Cols[2].StyleNew.TextAlign = TextAlignEnum.CenterCenter;


                //    for (int i = 3; i < s + 4; i++)
                //    {
                //        GrdEquipReq[0, i] = "Available";
                //    }


                //    GrdEquipReq[1, 0] = "SI.No";
                //    GrdEquipReq[1, 1] = "ProcessesIdentified";
                //    GrdEquipReq[1, 2] = "EquipmentReq";
                //    GrdEquipReq[1, 3] = "NonAvailable";


                //    GrdEquipReq.Cols.Add();
                //    //    GrdProcessPart.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.None;
                //    GrdEquipReq.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.RestrictCols;
                //    GrdEquipReq[0, GrdEquipReq.Cols.Count - 1] = "Remarks";
                //    GrdEquipReq[1, GrdEquipReq.Cols.Count - 1] = "Remarks";
                //    GrdEquipReq.Cols[GrdEquipReq.Cols.Count - 1].AllowMerging = true;
                //    GrdEquipReq.Cols[GrdEquipReq.Cols.Count - 1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

                //    for (int i = 0; i <= 2; i++)
                //    {
                //        GrdEquipReq.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.RestrictCols;
                //        GrdEquipReq.Rows[i].AllowMerging = true;

                //        //GrdProcessPart.Rows[i].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                //    }
                //    GrdEquipReq.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                //    GrdEquipReq.Cols[GrdEquipReq.Cols.Count - 1].AllowMerging = true;


                SW.SWRowHeaderNoComp(GrdItemsReq);
                SW.SWRowHeaderNoComp(GrdItemSourcing);
                SW.SWRowHeaderNoComp(GrdOutSourcing);
                SW.SWRowHeaderNoComp(GrdDiesReq);
                SW.SWRowHeaderNoComp(GrdInstReq);
                SW.SWRowHeaderNoComp(GrdEquipReq);
                SW.SWRowHeaderNo(GrdFeasibilityRev);
                //SW.SWRowHeaderNocomp(GrdEquipReq);
                //SW.SWRowHeaderNocomp(GrdProdCapacity);

                //}





                DataTable DtData5 = new DataTable();

                {
                    GrdProdCapacity.Rows.Count = 3;
                    GrdProdCapacity.Rows.Fixed = 2;
                    int s = 0;

                    s = DtData5.Rows.Count * 1;
                    //GrdProdCapacity.Cols.Count = s + 7;
                    GrdProdCapacity.Cols.Count = s + 8;
                    //GrdProcessPart.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;


                    GrdProdCapacity.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.RestrictCols;
                    GrdProdCapacity[0, 0] = "SI.No";
                    GrdProdCapacity[1, 0] = "SI.No";
                    GrdProdCapacity.Cols[0].AllowMerging = true;
                    GrdProdCapacity.Cols[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;




                  /*  GrdProdCapacity.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.RestrictCols;
                    GrdProdCapacity[0, 1] = "Process Description";
                    GrdProdCapacity[1, 1] = "Process Description";
                    GrdProdCapacity.Cols[1].AllowMerging = true;
                    GrdProdCapacity.Cols[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

                    GrdProdCapacity.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.RestrictCols;
                    GrdProdCapacity[0, 2] = "Output / Hour in Nos";
                    GrdProdCapacity[1, 2] = "Output / Hour in Nos";
                    GrdProdCapacity.Cols[2].AllowMerging = true;
                    GrdProdCapacity.Cols[2].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

                    GrdProdCapacity.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.RestrictCols;
                    GrdProdCapacity[0, 6] = "Machines Available";
                    GrdProdCapacity[1, 6] = "Machines Available";
                    GrdProdCapacity.Cols[6].AllowMerging = true;
                    GrdProdCapacity.Cols[6].StyleNew.TextAlign = TextAlignEnum.CenterCenter;*/


                    GrdProdCapacity.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.RestrictCols;
                    GrdProdCapacity[0, 1] = "Process Description";
                    GrdProdCapacity[1, 1] = "Process Description";
                    GrdProdCapacity.Cols[1].AllowMerging = true;
                    GrdProdCapacity.Cols[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

                    GrdProdCapacity.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.RestrictCols;
                    GrdProdCapacity[0, 2] = "Machines Description";
                    GrdProdCapacity[1, 2] = "Machines Description";
                    GrdProdCapacity.Cols[2].AllowMerging = true;
                    GrdProdCapacity.Cols[2].StyleNew.TextAlign = TextAlignEnum.CenterCenter;


                    GrdProdCapacity.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.RestrictCols;
                    GrdProdCapacity[0, 3] = "Output / Hour in Nos";
                    GrdProdCapacity[1, 3] = "Output / Hour in Nos";
                    GrdProdCapacity.Cols[3].AllowMerging = true;
                    GrdProdCapacity.Cols[3].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

                    GrdProdCapacity.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.RestrictCols;
                    GrdProdCapacity[0, 7] = "Machines Available";
                    GrdProdCapacity[1, 7] = "Machines Available";
                    GrdProdCapacity.Cols[7].AllowMerging = true;
                    GrdProdCapacity.Cols[7].StyleNew.TextAlign = TextAlignEnum.CenterCenter;


                    //objectList = setupMyBusinessObject();

                    //GrdProdCapacity.DataSource = objectList;

                    //GrdProdCapacity.AutoSizeCols();
                    //int RowCount = GrdProdCapacity.RowSel;
                    //GrdProdCapacity.Cols[6].AllowEditing = false;


                    //GrdProdCapacity.Cols[6].Editor = CmbProduction;
                    GrdProdCapacity.Cols[7].Editor = CmbProduction;


                    //GrdProdCapacity.Rows[RowCount - 1].ComboList = "yes/No";

                    // GrdProdCapacity.Rows[RowCount - 1].ComboList.ToList();
                    //GrdProdCapacity.Rows[RowCount - 1].ComboList = "Yes";
                    //GrdProdCapacity.Rows[RowCount - 1].ComboList = "No";
                    //GrdProdCapacity.Cols[6].ComboList.
                    //GrdProdCapacity.Cols[6].ComboList = "No";
                    //GrdProdCapacity.Cols[6].ComboList.ToList();



                    //for (int i = 3; i < s + 6; i++)
                     for (int i = 3; i < s + 7; i++)
                    {
                        GrdProdCapacity[0, i] = "Capacity Per Machine";
                    }


                   /* GrdProdCapacity[1, 0] = "SI.No";
                    GrdProdCapacity[1, 1] = "Process Description";
                    GrdProdCapacity[1, 2] = "Output / Hour in Nos";
                    GrdProdCapacity[1, 3] = "For One Shifts";
                    GrdProdCapacity[1, 4] = "For Two Shifts";
                    GrdProdCapacity[1, 5] = "For Three Shifts";
                    //GrdProdCapacity[1, 7] = "No Of Quantity";*/

                     GrdProdCapacity[1, 0] = "SI.No";
                     GrdProdCapacity[1, 1] = "Process Description";
                     GrdProdCapacity[1, 2] = "Machines Description";
                     GrdProdCapacity[1, 3] = "Output / Hour in Nos";
                     GrdProdCapacity[1, 4] = "For One Shifts";
                     GrdProdCapacity[1, 5] = "For Two Shifts";
                     GrdProdCapacity[1, 6] = "For Three Shifts";
                     //GrdProdCapacity[1, 7] = "No Of Quantity";

                    GrdProdCapacity.Cols.Add();
                    //    GrdProcessPart.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.None;
                    GrdProdCapacity.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.RestrictCols;
                    GrdProdCapacity[0, GrdProdCapacity.Cols.Count - 1] = "No Of Quantity";
                    GrdProdCapacity[1, GrdProdCapacity.Cols.Count - 1] = "No Of Quantity";
                    GrdProdCapacity.Cols[GrdProdCapacity.Cols.Count - 1].AllowMerging = true;
                    GrdProdCapacity.Cols[GrdProdCapacity.Cols.Count - 1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

                    for (int i = 0; i <= 2; i++)
                    {
                        GrdProdCapacity.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.RestrictCols;
                        GrdProdCapacity.Rows[i].AllowMerging = true;

                        //GrdProcessPart.Rows[i].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                    }
                    GrdProdCapacity.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                    GrdProdCapacity.Cols[GrdProdCapacity.Cols.Count - 1].AllowMerging = true;

                    GrdProdCapacity.Cols[1].AllowEditing = false;
                    GrdProdCapacity.Cols[2].AllowEditing = false;

                    GrdProdCapacity.Cols[0].Width = 70;
                    GrdProdCapacity.Cols[1].Width = 250;
                    GrdProdCapacity.Cols[2].Width = 250;
                    GrdProdCapacity.Cols[3].Width = 300;
                    GrdProdCapacity.Cols[4].Width = 300;
                    GrdProdCapacity.Cols[5].Width = 300;
                    GrdProdCapacity.Cols[6].Width = 300;
                    GrdProdCapacity.Cols[7].Width = 300;
                    GrdProdCapacity.Cols[8].Width = 300;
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

        private void FrmFR_FormClosing(object sender, FormClosingEventArgs e)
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
                //e.Cancel = true;
                // BtnCancel_Click("Cancel", e);
                //SW.SWFormButtonStatus(this, "Exit");
                SW.SetFunctionalrights("NPD", "Feasibility Review");
                e.Cancel = true;
                SW.SWCallSave(this, "EXIT");
                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                // BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CodeGen()
        {
            if (BtnSubmit.Text == "&Submit")
            {
                _intIncNo = SW.SWGetMaxCode("Tbl_NpdFeasibility", "IncNo", "LocationCode", "Accyear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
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
        DataTable DtData = new DataTable();
        DataRow DRow = null;
        DataTable DtData2 = new DataTable();
        DataRow DRow2 = null;

        private void InsertTable(string FlagType)
        {
            if (StrAction == "Save")
            {
                CodeGen();
            }

            DataTable DtInsert = new DataTable();

            DataTable DtData1 = new DataTable();
            //DataTable DtData2 = new DataTable();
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

            DataRow DRow1 = null;
            //DataRow DRow2 = null;
            DataRow DRow3 = null;
            DataRow DRow4 = null;
            DataRow DRow5 = null;
            DataRow DRow6 = null;
            //DRow["EntryNo"] = Convert.ToString(TxtEntryNo.Text);
            DtData.Rows.Clear();
            DtData2.Rows.Clear();
            for (int i = 0; i < GrdItemsReq.Rows.Count - 1; i++)
            {

                DRow = DtData.NewRow();
                DRow["EntryNo"] = Convert.ToString(com);
                DRow["Description"] = Convert.ToString(GrdItemsReq[i + 1, 1]);
                DRow["Requirement"] = Convert.ToString(GrdItemsReq[i + 1, 2]);
                DRow["Availability"] = Convert.ToString(GrdItemsReq[i + 1, 3]);
                DRow["Remarks"] = Convert.ToString(GrdItemsReq[i + 1, 4]);
                DRow["SINo"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }


            DtData1.Columns.Add(new DataColumn("EntryNo", typeof(string)));
            DtData1.Columns.Add(new DataColumn("Description", typeof(string)));
            DtData1.Columns.Add(new DataColumn("IdentifiedSources", typeof(string)));
            DtData1.Columns.Add(new DataColumn("ApprovedList", typeof(string)));
            DtData1.Columns.Add(new DataColumn("LeadTime", typeof(string)));
            DtData1.Columns.Add(new DataColumn("Remarks", typeof(string)));
            DtData1.Columns.Add(new DataColumn("SINO", typeof(int)));

            for (int i = 0; i < GrdItemSourcing.Rows.Count - 1; i++)
            {
                DRow1 = DtData1.NewRow();
                DRow1["EntryNo"] = Convert.ToString(com);
                DRow1["Description"] = Convert.ToString(GrdItemSourcing[i + 1, 1]);
                DRow1["IdentifiedSources"] = Convert.ToString(GrdItemSourcing[i + 1, 2]);
                DRow1["ApprovedList"] = Convert.ToString(GrdItemSourcing[i + 1, 3]);
                DRow1["LeadTime"] = Convert.ToString(GrdItemSourcing[i + 1, 4]);
                DRow1["Remarks"] = Convert.ToString(GrdItemSourcing[i + 1, 5]);
                DRow1["SINo"] = Convert.ToInt32(i + 1);
                DtData1.Rows.Add(DRow1);
                DtAllocate1 = DtData1;
            }




            //{
            //    GrdEquipReq.Rows.Count = 3;
            //    GrdEquipReq.Rows.Fixed = 2;
            //    int s = 0;

            //    s = DtData2.Rows.Count * 1;
            //    GrdEquipReq.Cols.Count = s + 4;
            //    //GrdProcessPart.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
            //    GrdEquipReq.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.RestrictCols;
            //    GrdEquipReq[0, 0] = "SI.No";
            //    GrdEquipReq[1, 0] = "SI.No";
            //    GrdEquipReq.Cols[0].AllowMerging = true;
            //    GrdEquipReq.Cols[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;




            //    GrdEquipReq.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.RestrictCols;
            //    GrdEquipReq[0, 1] = "ProcessesIdentified";
            //    GrdEquipReq[1, 1] = "ProcessesIdentified";
            //    GrdEquipReq.Cols[1].AllowMerging = true;
            //    GrdEquipReq.Cols[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

            //    GrdEquipReq.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.RestrictCols;
            //    GrdEquipReq[0, 2] = "EquipmentReq";
            //    GrdEquipReq[1, 2] = "EquipmentReq";
            //    GrdEquipReq.Cols[2].AllowMerging = true;
            //    GrdEquipReq.Cols[2].StyleNew.TextAlign = TextAlignEnum.CenterCenter;


            //    for (int i = 3; i < s + 4; i++)
            //    {
            //        GrdEquipReq[0, i] = "Available";
            //    }


            //    GrdEquipReq[1, 0] = "SI.No";
            //    GrdEquipReq[1, 1] = "ProcessesIdentified";
            //    GrdEquipReq[1, 2] = "EquipmentReq";
            //    GrdEquipReq[1, 3] = "NonAvailable";


            //    GrdEquipReq.Cols.Add();
            //    //    GrdProcessPart.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.None;
            //    GrdEquipReq.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.RestrictCols;
            //    GrdEquipReq[0, GrdEquipReq.Cols.Count - 1] = "Remarks";
            //    GrdEquipReq[1, GrdEquipReq.Cols.Count - 1] = "Remarks";
            //    GrdEquipReq.Cols[GrdEquipReq.Cols.Count - 1].AllowMerging = true;
            //    GrdEquipReq.Cols[GrdEquipReq.Cols.Count - 1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

            //    for (int i = 0; i <= 2; i++)
            //    {
            //        GrdEquipReq.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.RestrictCols;
            //        GrdEquipReq.Rows[i].AllowMerging = true;

            //        //GrdProcessPart.Rows[i].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            //    }
            //    GrdEquipReq.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
            //    GrdEquipReq.Cols[GrdEquipReq.Cols.Count - 1].AllowMerging = true;



            //}
            for (int i = 0; i < GrdEquipReq.Rows.Count - 1; i++)
            {
                //DtData2.Rows.Clear();
                DRow2 = DtData2.NewRow();
                DRow2["EntryNo"] = Convert.ToString(com);
                DRow2["ProcessesIdentified"] = Convert.ToString(GrdEquipReq[i + 1, 1]);
                DRow2["EquipmentReq"] = Convert.ToString(GrdEquipReq[i + 1, 2]);
                DRow2["Available"] = Convert.ToString(GrdEquipReq[i + 1, 3]);
                DRow2["Remarks"] = Convert.ToString(GrdEquipReq[i + 1, 5]);
                DRow2["SINo"] = Convert.ToInt32(i + 1);
                DtData2.Rows.Add(DRow2);
                DtAllocate2 = DtData2;
            }



            DtData3.Columns.Add(new DataColumn("EntryNo", typeof(string)));
            DtData3.Columns.Add(new DataColumn("Description", typeof(string)));
            DtData3.Columns.Add(new DataColumn("IdentifiedSources", typeof(string)));
            DtData3.Columns.Add(new DataColumn("AvailabilityUnderApprovedTest", typeof(string)));
            DtData3.Columns.Add(new DataColumn("LeadTime", typeof(string)));
            DtData3.Columns.Add(new DataColumn("Remarks", typeof(string)));
            DtData3.Columns.Add(new DataColumn("SINO", typeof(int)));

            for (int i = 0; i < GrdOutSourcing.Rows.Count - 1; i++)
            {
                DRow3 = DtData3.NewRow();
                DRow3["EntryNo"] = Convert.ToString(com);
                DRow3["Description"] = Convert.ToString(GrdOutSourcing[i + 1, 1]);
                DRow3["IdentifiedSources"] = Convert.ToString(GrdOutSourcing[i + 1, 2]);
                DRow3["AvailabilityUnderApprovedTest"] = Convert.ToString(GrdOutSourcing[i + 1, 3]);
                DRow3["LeadTime"] = Convert.ToString(GrdOutSourcing[i + 1, 4]);
                DRow3["Remarks"] = Convert.ToString(GrdOutSourcing[i + 1, 5]);
                DRow3["SINo"] = Convert.ToInt32(i + 1);
                DtData3.Rows.Add(DRow3);
                DtAllocate3 = DtData3;
            }


            DtData4.Columns.Add(new DataColumn("EntryNo", typeof(String)));
            DtData4.Columns.Add(new DataColumn("Description", typeof(String)));
            DtData4.Columns.Add(new DataColumn("DieDetails", typeof(String)));
            DtData4.Columns.Add(new DataColumn("QtyReq", typeof(String)));
            DtData4.Columns.Add(new DataColumn("Available", typeof(String)));
            DtData4.Columns.Add(new DataColumn("Remarks", typeof(String)));
            DtData4.Columns.Add(new DataColumn("SINO", typeof(int)));


            for (int i = 0; i < GrdDiesReq.Rows.Count - 1; i++)
            {
                DRow4 = DtData4.NewRow();
                DRow4["EntryNo"] = Convert.ToString(com);
                DRow4["Description"] = Convert.ToString(GrdDiesReq[i + 1, 1]);
                DRow4["DieDetails"] = Convert.ToString(GrdDiesReq[i + 1, 2]);
                DRow4["QtyReq"] = Convert.ToString(GrdDiesReq[i + 1, 3]);
                DRow4["Available"] = Convert.ToString(GrdDiesReq[i + 1, 4]);
                DRow4["Remarks"] = Convert.ToString(GrdDiesReq[i + 1, 5]);
                DRow4["SINo"] = Convert.ToInt32(i + 1);
                DtData4.Rows.Add(DRow4);
                DtAllocate4 = DtData4;
            }

            DtData5.Columns.Add(new DataColumn("EntryNo", typeof(string)));
            DtData5.Columns.Add(new DataColumn("ProcessesDescription", typeof(string)));
            DtData5.Columns.Add(new DataColumn("MachineDescription", typeof(string)));
            DtData5.Columns.Add(new DataColumn("HrsNnos", typeof(string)));
            DtData5.Columns.Add(new DataColumn("CapacityPerMachine1", typeof(string)));
            DtData5.Columns.Add(new DataColumn("CapacityPerMachine2", typeof(string)));
            DtData5.Columns.Add(new DataColumn("CapacityPerMachine3", typeof(string)));
            DtData5.Columns.Add(new DataColumn("MachinesAvailable", typeof(string)));
            DtData5.Columns.Add(new DataColumn("NoOfQuantity", typeof(string)));
            DtData5.Columns.Add(new DataColumn("SINO", typeof(int)));

            for (int i = 1; i < GrdProdCapacity.Rows.Count - 1; i++)
            {
                DRow5 = DtData5.NewRow();
                //DRow5["EntryNo"] = Convert.ToString(com);
                //DRow5["ProcessesDescription"] = Convert.ToString(GrdProdCapacity[i + 1, 1]);
                //DRow5["HrsNnos"] = Convert.ToString(GrdProdCapacity[i + 1, 2]);
                //DRow5["CapacityPerMachine1"] = Convert.ToString(GrdProdCapacity[i + 1, 3]);
                //DRow5["CapacityPerMachine2"] = Convert.ToString(GrdProdCapacity[i + 1, 4]);
                //DRow5["CapacityPerMachine3"] = Convert.ToString(GrdProdCapacity[i + 1, 5]);
                //DRow5["MachinesAvailable"] = Convert.ToString(GrdProdCapacity[i + 1, 6]);
                //DRow5["NoOfQuantity"] = Convert.ToString(GrdProdCapacity[i + 1, 7]);

                DRow5["EntryNo"] = Convert.ToString(com);
                DRow5["ProcessesDescription"] = Convert.ToString(GrdProdCapacity[i + 1, 1]);
                DRow5["MachineDescription"] = Convert.ToString(GrdProdCapacity[i + 1, 2]);
                DRow5["HrsNnos"] = Convert.ToString(GrdProdCapacity[i + 1, 3]);
                DRow5["CapacityPerMachine1"] = Convert.ToString(GrdProdCapacity[i + 1, 4]);
                DRow5["CapacityPerMachine2"] = Convert.ToString(GrdProdCapacity[i + 1, 5]);
                DRow5["CapacityPerMachine3"] = Convert.ToString(GrdProdCapacity[i + 1, 6]);
                DRow5["MachinesAvailable"] = Convert.ToString(GrdProdCapacity[i + 1, 7]);
                DRow5["NoOfQuantity"] = Convert.ToString(GrdProdCapacity[i + 1, 8]);
                DtData5.Rows.Add(DRow5);
                DtAllocate5 = DtData5;

            }

            DtData6.Columns.Add(new DataColumn("EntryNo", typeof(String)));
            DtData6.Columns.Add(new DataColumn("Description", typeof(String)));
            DtData6.Columns.Add(new DataColumn("TestEquipment", typeof(String)));
            DtData6.Columns.Add(new DataColumn("QtyReq", typeof(String)));
            DtData6.Columns.Add(new DataColumn("Available", typeof(String)));
            DtData6.Columns.Add(new DataColumn("Remarks", typeof(String)));
            DtData6.Columns.Add(new DataColumn("SINO", typeof(int)));


            for (int i = 0; i < GrdInstReq.Rows.Count - 1; i++)
            {
                DRow6 = DtData6.NewRow();
                DRow6["EntryNo"] = Convert.ToString(com);
                DRow6["Description"] = Convert.ToString(GrdInstReq[i + 1, 1]);
                DRow6["TestEquipment"] = Convert.ToString(GrdInstReq[i + 1, 2]);
                DRow6["QtyReq"] = Convert.ToString(GrdInstReq[i + 1, 3]);
                DRow6["Available"] = Convert.ToString(GrdInstReq[i + 1, 4]);
                DRow6["Remarks"] = Convert.ToString(GrdInstReq[i + 1, 5]);
                DRow6["SINo"] = Convert.ToInt32(i + 1);
                DtData6.Rows.Add(DRow6);
                DtAllocate6 = DtData6;
            }

            DtAllocate7 = DtData7;

            DtInsert = BL.InsertNPDFeasibility(TxtLocationCode.Text, com.ToString(), TxtAccYear.Text, TxtCustomerCode.Text, TxtPartNo.Text, TxtOrder.Text, TxtMonthSch.Text, TxtOverAll.Text,
                CmbManfacturing.Text, TxtProduct.Text, TxtEnqNo.Text, TxtEnqDt.Text, TmpInc, SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), FlagType, DtAllocate,
                DtAllocate1, DtAllocate2, DtAllocate3, DtAllocate4, DtAllocate5, DtAllocate6, CboEType.Text, TxtAEnquiryNo.Text, DtAllocate7, TxtPreparedBy.Text, TxtApprovedBy.Text);

            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                DtData.Rows.Clear();
                GrdEquipReq.Rows.Count = 1;
                GrdEquipReq.Rows.Count = 2;
                GrdProdCapacity.Rows.Count = 2;
                GrdProdCapacity.Rows.Count = 3;
                GrdItemsReq.Rows.Count = 1;
                GrdItemsReq.Rows.Count = 2;
                GrdItemSourcing.Rows.Count = 1;
                GrdItemSourcing.Rows.Count = 2;
                GrdOutSourcing.Rows.Count = 1;
                GrdOutSourcing.Rows.Count = 2;
                GrdDiesReq.Rows.Count = 1;
                GrdDiesReq.Rows.Count = 2;
                GrdInstReq.Rows.Count = 1;
                GrdInstReq.Rows.Count = 2;
                SW.SetFunctionalrights("NPD", "Feasibility Review");
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                TxtLocationCode.Focus();
                FillGrid();
                CodeGen();
                TxtPreparedBy.Text = MdlAuto.StrUserName;

            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }

        private void FillGrid()
        {
            DataTable Filldt = new DataTable();
            FGrdManufacturing.Rows.Count = 1;

            Filldt = BL.selectNPDFeasibility("Fill", "", "", "", MdlAuto.StrAccYear);
            if (Filldt.Rows.Count > 0)
            {
                for (int i = 0; i < Filldt.Rows.Count; i++)
                {
                    FGrdManufacturing.Rows.Add();

                    FGrdManufacturing[i + 1, 1] = Filldt.Rows[i]["LocationCode"].ToString();
                    FGrdManufacturing[i + 1, 2] = Filldt.Rows[i]["EntryNo"].ToString();
                    FGrdManufacturing[i + 1, 3] = Convert.ToDateTime(Filldt.Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                    FGrdManufacturing[i + 1, 4] = Filldt.Rows[i]["PartNo"].ToString();
                    FGrdManufacturing[i + 1, 6] = Filldt.Rows[i]["CustCode"].ToString();
                    FGrdManufacturing[i + 1, 7] = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", Filldt.Rows[i]["CustCode"].ToString());
                    //FGrdAnalysis[i + 1, 6] = SW.SWGet_Name("Customer", "Tbl_Tbl_NPDAPQPHd", "CustomerCode", Filldt.Rows[i]["CustomerCode"].ToString());
                    //FlexGrdEAPQP[i + 1, 7] = Filldt.Rows[i]["LocationCode"].ToString();
                    //FlexGrdEAPQP[i + 1, 8] = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", Filldt.Rows[i]["LocationCode"].ToString());

                }
                SW.SWRowHeaderNoComp(FGrdManufacturing);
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
                if (CboEType.Text == "")
                {
                    MessageBox.Show("Enquiry Type Should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    CboEType.Focus();
                    return;
                }
                if (TxtAEnquiryNo.Text == "")
                {
                    MessageBox.Show("EnquiryNo Should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtAEnquiryNo.Focus();
                    return;
                }
                if (TxtOrder.Text == "")
                {
                    MessageBox.Show("Order Qty Should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtOrder.Focus();
                    return;
                }

                if (TxtPartNo.Text == "")
                {
                    MessageBox.Show("PartNo Should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtPartNo.Focus();
                    return;
                }
                if (TxtCustomerCode.Text == "")
                {
                    MessageBox.Show("CustomerCode Should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtMonthSch.Focus();
                    return;
                }
                if (TxtOverAll.Text == "")
                {
                    MessageBox.Show("OverAll Conclusion Should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtOverAll.Focus();
                    return;
                }
                else
                {
                    //if (SW.ValidateForm(this))
                    //{
                    if (SW.SWFlxGridValidate(GrdItemsReq))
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

        private void BtnShow_Click(object sender, EventArgs e)
        {
            try
            {
                TxtEEntryNo.Clear();
                FillGrid();
                TxtEEntryNo.Focus();
                TxtEPartNo.Clear();
                TxtEPartNo.Focus();
                TxtEPartName.Clear();
                TxtEPartName.Focus();
                TxtECustomerCode.Clear();
                TxtECustomerCode.Focus();
                TxtECustomerName.Clear();
                TxtECustomerName.Focus();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
            SW.SWRowHeaderNoComp(FGrdManufacturing);
        }

        public void DisplayHeaderTable(String FlagType, String EntryNo)
        {
            DataTable DS = new DataTable();
            DS = BL.selectNPDFeasibility("SelectHd", EntryNo, "", "", "");
            if (DS.Rows.Count > 0)
            {
                TxtAccYear.Text = DS.Rows[0]["Accyear"].ToString();
                if (Convert.ToString(DS.Rows[0]["EntryDate"]) == "")
                {
                    TxtEntryDate.Text = "";
                }
                else
                {
                    TxtEntryDate.Text = (Convert.ToDateTime(DS.Rows[0]["EntryDate"]).ToString("dd/MM/yyyy"));
                }
                TxtCustomerCode.Text = DS.Rows[0]["CustCode"].ToString();
                TxtCustomerName.Text = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", DS.Rows[0]["CustCode"].ToString());
                TxtPartNo.Text = DS.Rows[0]["PartNo"].ToString();
                TxtPartName.Text = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", DS.Rows[0]["PartNo"].ToString());
                TxtLocationCode.Text = DS.Rows[0]["LocationCode"].ToString();
                TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", DS.Rows[0]["LocationCode"].ToString());

                TxtOrder.Text = DS.Rows[0]["OrderQty"].ToString();
                TxtEnqNo.Text = DS.Rows[0]["EnquiryNo"].ToString();
                if (Convert.ToString(DS.Rows[0]["EnquiryDate"]) == "")
                {
                    TxtEnqDt.Text = "";
                }
                else
                {
                    TxtEnqDt.Text = (Convert.ToDateTime(DS.Rows[0]["EnquiryDate"]).ToString("dd/MM/yyyy"));
                }

                TxtProduct.Text = DS.Rows[0]["ProductDescription"].ToString();
                TxtMonthSch.Text = DS.Rows[0]["MonthlySchedule"].ToString();
                TxtOverAll.Text = DS.Rows[0]["OverAllConclusion"].ToString();
                CmbManfacturing.Text = DS.Rows[0]["ManuFeasibility"].ToString();
                CboEType.Text = DS.Rows[0]["EnquiryType"].ToString();
                TxtAEnquiryNo.Text = DS.Rows[0]["CustEnquiryNo"].ToString();
                TxtPreparedBy.Text = DS.Rows[0]["PreparedBy"].ToString();
                TxtApprovedBy.Text = DS.Rows[0]["ApprovedBy"].ToString();
            }
        }

        public void DisplayDtTable(String FlagType, String EntryNo)
        {
            GrdItemsReq.Rows.Count = 1;
            DataTable DS = new DataTable();
            DS = BL.selectNPDFeasibility("SelectDt", EntryNo, "", "", "");
            int row = DS.Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GrdItemsReq.Rows.Add();
                    GrdItemsReq[i + 1, 1] = DS.Rows[i]["Description"].ToString();
                    GrdItemsReq[i + 1, 2] = DS.Rows[i]["Requirement"].ToString();
                    GrdItemsReq[i + 1, 3] = DS.Rows[i]["Availability"].ToString();
                    GrdItemsReq[i + 1, 4] = DS.Rows[i]["Remarks"].ToString();
                }
            }
            SW.SWRowHeaderNocomp(GrdItemsReq);
        }

        public void DisplayDtTable1(String FlagType, String EntryNo)
        {
            GrdItemSourcing.Rows.Count = 1;
            DataTable DS = new DataTable();
            DS = BL.selectNPDFeasibility("Selectsourcing", EntryNo, "", "", "");
            int row = DS.Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GrdItemSourcing.Rows.Add();
                    GrdItemSourcing[i + 1, 1] = DS.Rows[i]["Description"].ToString();
                    GrdItemSourcing[i + 1, 2] = DS.Rows[i]["IdentifiedSources"].ToString();
                    GrdItemSourcing[i + 1, 3] = DS.Rows[i]["ApprovedList"].ToString();
                    GrdItemSourcing[i + 1, 4] = DS.Rows[i]["LeadTime"].ToString();
                    GrdItemSourcing[i + 1, 5] = DS.Rows[i]["Remarks"].ToString();
                }
            }
            SW.SWRowHeaderNocomp(GrdItemSourcing);
        }
        public void DisplayDtTable2(String FlagType, String EntryNo)
        {
            GrdOutSourcing.Rows.Count = 1;
            DataTable DS = new DataTable();
            DS = BL.selectNPDFeasibility("SelectOutSourcing", EntryNo, "", "", "");
            int row = DS.Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GrdOutSourcing.Rows.Add();
                    GrdOutSourcing[i + 1, 1] = DS.Rows[i]["Description"].ToString();
                    GrdOutSourcing[i + 1, 2] = DS.Rows[i]["IdentifiedSources"].ToString();
                    GrdOutSourcing[i + 1, 3] = DS.Rows[i]["AvailabilityUnderApprovedTest"].ToString();
                    GrdOutSourcing[i + 1, 4] = DS.Rows[i]["LeadTime"].ToString();
                    GrdOutSourcing[i + 1, 5] = DS.Rows[i]["Remarks"].ToString();
                }
            }
            SW.SWRowHeaderNocomp(GrdOutSourcing);
        }

        public void DisplayDtTable3(String FlagType, String EntryNo)
        {
            GrdDiesReq.Rows.Count = 1;
            DataTable DS = new DataTable();
            DS = BL.selectNPDFeasibility("SelectDiesReq", EntryNo, "", "", "");
            int row = DS.Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GrdDiesReq.Rows.Add();
                    GrdDiesReq[i + 1, 1] = DS.Rows[i]["Description"].ToString();
                    GrdDiesReq[i + 1, 2] = DS.Rows[i]["DieDetails"].ToString();
                    GrdDiesReq[i + 1, 3] = DS.Rows[i]["QtyReq"].ToString();
                    GrdDiesReq[i + 1, 4] = DS.Rows[i]["Available"].ToString();
                    GrdDiesReq[i + 1, 5] = DS.Rows[i]["Remarks"].ToString();
                }
            }
            SW.SWRowHeaderNocomp(GrdDiesReq);
        }

        public void DisplayDtTable4(String FlagType, String EntryNo)
        {
            GrdInstReq.Rows.Count = 1;
            DataTable DS = new DataTable();
            DS = BL.selectNPDFeasibility("SelectInstrument", EntryNo, "", "", "");
            int row = DS.Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GrdInstReq.Rows.Add();
                    GrdInstReq[i + 1, 1] = DS.Rows[i]["Description"].ToString();
                    GrdInstReq[i + 1, 2] = DS.Rows[i]["TestEquipment"].ToString();
                    GrdInstReq[i + 1, 3] = DS.Rows[i]["QtyReq"].ToString();
                    GrdInstReq[i + 1, 4] = DS.Rows[i]["Available"].ToString();
                    GrdInstReq[i + 1, 5] = DS.Rows[i]["Remarks"].ToString();
                }
            }
            SW.SWRowHeaderNocomp(GrdInstReq);
        }

        public void DisplayDtTable5(String FlagType, String EntryNo)
        {
            GrdProdCapacity.Rows.Count = 2;
            DataTable DS = new DataTable();
            DS = BL.selectNPDFeasibility("SelectProductionCapacity", EntryNo, "", "", "");
            int row = DS.Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    //GrdProdCapacity.Rows.Add();
                    //GrdProdCapacity[i + 2, 1] = DS.Rows[i]["ProcessesDescription"].ToString();
                    //GrdProdCapacity[i + 2, 2] = DS.Rows[i]["HrsNnos"].ToString();
                    //GrdProdCapacity[i + 2, 3] = DS.Rows[i]["CapacityPerMachine1"].ToString();
                    //GrdProdCapacity[i + 2, 4] = DS.Rows[i]["CapacityPerMachine2"].ToString();
                    //GrdProdCapacity[i + 2, 5] = DS.Rows[i]["CapacityPerMachine3"].ToString();
                    //GrdProdCapacity[i + 2, 6] = DS.Rows[i]["MachinesAvailable"].ToString();
                    //GrdProdCapacity[i + 2, 7] = DS.Rows[i]["NoOfQuantity"].ToString();

                    GrdProdCapacity.Rows.Add();
                    GrdProdCapacity[i + 2, 1] = DS.Rows[i]["ProcessesDescription"].ToString();
                    GrdProdCapacity[i + 2, 2] = DS.Rows[i]["MachineDescription"].ToString();
                    GrdProdCapacity[i + 2, 3] = DS.Rows[i]["HrsNnos"].ToString();
                    GrdProdCapacity[i + 2, 4] = DS.Rows[i]["CapacityPerMachine1"].ToString();
                    GrdProdCapacity[i + 2, 5] = DS.Rows[i]["CapacityPerMachine2"].ToString();
                    GrdProdCapacity[i + 2, 6] = DS.Rows[i]["CapacityPerMachine3"].ToString();
                    GrdProdCapacity[i + 2, 7] = DS.Rows[i]["MachinesAvailable"].ToString();
                    GrdProdCapacity[i + 2, 8] = DS.Rows[i]["NoOfQuantity"].ToString();
                }
            }
            SW.SWRowHeaderNocomp(GrdProdCapacity);
        }

        public void DisplayDtTable6(String FlagType, String EntryNo)
        {
            GrdEquipReq.Rows.Count = 1;
            DataTable DS = new DataTable();
            DS = BL.selectNPDFeasibility("SelectEquipReq", EntryNo, "", "", "");
            int row = DS.Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GrdEquipReq.Rows.Add();
                    GrdEquipReq[i + 1, 1] = DS.Rows[i]["ProcessesIdentified"].ToString();
                    GrdEquipReq[i + 1, 2] = DS.Rows[i]["EquipmentReq"].ToString();
                    GrdEquipReq[i + 1, 3] = DS.Rows[i]["Available"].ToString();
                    GrdEquipReq[i + 1, 5] = DS.Rows[i]["Remarks"].ToString();

                }
            }
            SW.SWRowHeaderNocomp(GrdEquipReq);
        }


        public void DisplayDtTable7(String FlagType, String EntryNo)
        {

            DataTable dt = new DataTable();
            GrdFeasibilityRev.RowCount = 1;
            dt = BL.selectNPDFeasibility("UpdateAll", TxtAEnquiryNo.Text, TxtCustomerCode.Text, "", "");
            int row = dt.Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i <= dt.Rows.Count - 1; i++)
                {
                    GrdFeasibilityRev.Rows.Add();
                    TxtInnEnq1.Text = dt.Rows[i]["InnEnquiryNo"].ToString();
                    TxtInnerCustCode.Text = dt.Rows[i]["InnCustomerCode"].ToString();
                    TxtInnerCustName.Text = dt.Rows[i]["InnCustomerName"].ToString();
                    TxtInnerPartCode.Text = dt.Rows[i]["InnPartCode"].ToString();
                    TxtInnerPartName.Text = dt.Rows[i]["InnPartName"].ToString();
                    GrdFeasibilityRev.Rows[i].Cells[0].Value = dt.Rows[i]["DocNo"].ToString();
                    GrdFeasibilityRev.Rows[i].Cells[1].Value = dt.Rows[i]["DocName"].ToString();
                    //GrdCustEnq.Rows[i].Cells[4].Value = dt.Rows[i]["DocUpload"].ToString();
                    //MemoryStream ms = new MemoryStream((byte[])dt.Rows[0]["DocUpload"]);
                    GrdFeasibilityRev.Rows[i].Cells[4].Value = dt.Rows[i]["DocUpload"].ToString();

                }
                BtnPreview.Enabled = true;
            }
            else
            {
                BtnPreview.Enabled = false;
            }
            SW.SWRowHeaderNo(GrdFeasibilityRev);


        }


        public void DisplayDtTable8(String FlagType, String EntryNo)
        {

            DataTable dt = new DataTable();
            GrdCustEnq.RowCount = 1;
            dt = BL.selectNPDFeasibility("UpdateAll", TxtAEnquiryNo.Text, TxtCustomerCode.Text, "", "");
            int row = dt.Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i <= dt.Rows.Count - 1; i++)
                {
                    GrdCustEnq.Rows.Add();
                    TxtInnEnq.Text = dt.Rows[i]["InnEnquiryNo"].ToString();
                    TxtInnCustCode.Text = dt.Rows[i]["InnCustomerCode"].ToString();
                    TxtInnCustName.Text = dt.Rows[i]["InnCustomerName"].ToString();
                    TxtInnPartCode.Text = dt.Rows[i]["InnPartCode"].ToString();
                    TxtInnPartName.Text = dt.Rows[i]["InnPartName"].ToString();
              //      GrdCustEnq.Rows.Clear();

                }
            }
            SW.SWRowHeaderNo(GrdCustEnq);


        }
        private void FrmFR_Activated(object sender, EventArgs e)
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
                    case "CustomerPartNo":

                        SW.SWComSearch("select CustomerPartno from tbl_itemhd where 1=1", "CustomerPartNo", "CustomerPartno", "", this, "where", "Customer PartNo", "", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    //case "Part":

                    //    SW.SWComSearch("select distinct a.PartNo,a.PartName,Quantity from Tbl_EnquiryDt a where a.EnquiryNo='" + TxtAEnquiryNo.Text + "' and a.PartNo not in (Select b.PartNo from Tbl_Feasibility b  where a.PartNo=b.PartNo and a.EnquiryNo=b.CustEnquiryNo)", "Part", "PartNo", "PartName", this, "where", "Part No", "Part Name", "Asc", "Quantity", "Quantity", "", "", "", "", "", "", "", "", "", 0, "");
                    //    break;


                    //case "Part":
                    //    SW.SWComSearch("select distinct b.ItemCode,a.ItemName,b.CustomerCode,c.CustomerName from Tbl_ItemHd a, Tbl_NpdPartMaster b, Tbl_CustomerHt c where a.ItemCode=b.ItemCode and b.CustomerCode=c.CustomerCode and b.ItemCode not in (Select distinct d.PartNo from  Tbl_NPDProcessInputHd d where b.ItemCode=d.PartNo)", "Part", "ItemCode", "ItemName", this, "", "Item Code", "Item Name", "Asc", "CustomerCode", "Customer Code", "CustomerName", "Customer Name", "", "", "", "", "", "", "", 0, "");
                    //    break;
                    case "Part":
                       //SW.SWComSearch("select distinct b.PartNo,b.PartName,c.CustomerCode,c.CustomerName from Tbl_EnquiryDt b, Tbl_EnquiryHd c where b.EnquiryNo=c.EnquiryNo and b.EnquiryNo='" + TxtAEnquiryNo.Text + "' and b.PartNo not in (Select distinct d.PartNo from  Tbl_NPDProcessInputHd d where b.PartNo=d.PartNo)", "Part", "b.PartNo", "b.PartName", this, "", "Part No", "Part Name", "Asc", "c.CustomerCode", "Customer Code", "c.CustomerName", "Customer Name", "", "", "", "", "", "", "", 0, "");
                       // SW.SWComSearch("select distinct b.ItemCode,a.ItemName,b.CustomerCode,c.CustomerName from Tbl_ItemHd a, Tbl_NpdPartMaster b, Tbl_CustomerHt c where a.ItemCode=b.ItemCode and b.CustomerCode=c.CustomerCode and b.ItemCode not in (Select distinct d.PartNo from  Tbl_NPDFeasibility d where b.ItemCode=d.PartNo) and b.InnEnquiryNo='" + TxtAEnquiryNo.Text + "' ", "Part", "ItemCode", "ItemName", this, "", "Item Code", "Item Name", "Asc", "CustomerCode", "Customer Code", "CustomerName", "Customer Name", "", "", "", "", "", "", "", 0, "");
                        SW.SWComSearch("select distinct b.ItemCode,a.ItemName,b.CustomerCode,c.CustomerName,e.Quantity from Tbl_ItemHd a, Tbl_NpdPartMaster b, Tbl_CustomerHt c ,Tbl_EnquiryDt e  where a.ItemCode=b.ItemCode and b.CustomerCode=c.CustomerCode and b.InnEnquiryNo=e.EnquiryNo and b.ItemCode=e.PartNo and b.ItemCode not in (Select distinct d.PartNo from  Tbl_NPDFeasibility d where b.ItemCode=d.PartNo) and b.InnEnquiryNo='" + TxtAEnquiryNo.Text + "' ", "Part", "ItemCode", "ItemName", this, "", "Item Code", "Item Name", "Asc", "CustomerCode", "Customer Code", "CustomerName", "Customer Name", "e.Quantity", "Quantity", "", "", "", "", "", 0, "");
                        
                       break;
                    //case "Entry":
                    //    SW.SWComSearch("select distinct EntryNo from Tbl_Feasibility ", "Entry", "EntryNo", "", this, "", "Entry No", "", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    //    break;

                    case "Customer":
                        SW.SWComSearch("select distinct CustomerCode,CustomerName from Tbl_Customer ", "Customer", "CustomerCode", "CustomerName", this, "", "Customer Code", "Customer Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Enquiry":
                        SW.SWComSearch("select distinct EnquiryNo,EnquiryDate,CustomerName from Tbl_EnquiryHD where EType='" + CboEType.Text + "' and EnquiryNo not in (select distinct b.CustEnquiryNo from Tbl_NpdFeasibility b where EnquiryNo=b.EnquiryNo)", "Enquiry", "EnquiryNo", "EnquiryDate", this, "where", "Enquiry No", "Enquiry Date", "Asc", "CustomerName", "Customer Name", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "FR":
                        //int CurrentRow = GrdItemSourcing.Row;
                        //string Description = Convert.ToString(GrdItemSourcing[CurrentRow, 1]);
                       // SW.SWComSearch("select distinct Description,Requirement from Tbl_TmpItemReqDt where Availability = 'BoughtOut' ", "FR", "Description", "Requirement", this, "where", "Description", "Requirement", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        SW.SWComSearch("select distinct PartyCode,PartyName from Tbl_VendorHd where 1=1 ", "FR", "PartyCode", "PartyName", this, "where", "Vendor Code", "Vendor Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                      
                    //and Description not in ('" + Description + "')
                        break;

                    case "Equipment":
                        SW.SWComSearch("select distinct Description,Requirement from Tbl_TmpItemReqDt", "Equipment", "Description", "Requirement", this, "", "Description", "Requirement", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Machinery":
                       // SW.SWComSearch("select distinct ProcessesIdentified,EquipmentReq from Tbl_TmpEquipReqDt where EquipmentReq='OutSource'", "Machinery", "ProcessesIdentified", "EquipmentReq", this, "where", "Processes Identified", "Equipment Req", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        SW.SWComSearch("select distinct  OperationCode,OperationName from Tbl_Operation where 1=1", "Machinery", "OperationCode", "OperationName", this, "where", "Operation Code", "Operation Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                       
                        break;


                    case "MachineDesc":
                        SW.SWComSearch("select distinct   MachineCode,MachineName from  Tbl_MachineHd where 1=1", "MachineDesc", "MachineCode", "MachineName", this, "where", "Machine Code ", "Machine Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                       
                        break;

                    case "Mould":
                        SW.SWComSearch("select distinct ProcessesIdentified,EquipmentReq from Tbl_TmpEquipReqDt", "Mould", "ProcessesIdentified", "EquipmentReq", this, "", "Description", "Requirement", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "ProductionCapacity":
                     //   SW.SWComSearch("select distinct ProcessesIdentified,EquipmentReq from Tbl_TmpEquipReqDt", "ProductionCapacity", "ProcessesIdentified", "EquipmentReq", this, "", "Description", "Requirement", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        SW.SWComSearch("select distinct  OperationCode,OperationName from Tbl_Operation where 1=1", "ProductionCapacity", "OperationCode", "OperationName", this, "where", "Operation Code", "Operation Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                       
                     break;

                    case "ApprovedBy":
                        SW.SWComSearch("select distinct EmployeeCode,EmployeeName from Tbl_EmployeeMaster ", "ApprovedBy", "EmployeeCode", "EmployeeName", this, "", "Employee Code", "Employee Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "TestReq":
                        SW.SWComSearch("select distinct ProcessesIdentified,EquipmentReq from Tbl_TmpEquipReqDt", "TestReq", "ProcessesIdentified", "EquipmentReq", this, "", "Description", "Requirement", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    //case "EditCustomer":
                    //    SW.SWComSearch("select distinct a.CustCode,b.CustomerName from Tbl_Feasibility a,Tbl_CustomerHt b where a.CustCode=b.CustomerCode", "EditCustomer", "a.CustCode", "b.CustomerName", this, "where", "Customer Code", "Customer Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    //    break;

                    case "EditCustomer":
                        string str1 = " select distinct a.CustCode,b.CustomerName from Tbl_NpdFeasibility a,Tbl_CustomerHt b where a.CustCode=b.CustomerCode and AccYear='" + SWOT_MFG.MdlAuto.StrAccYear + "'";

                        if (TxtEPartNo.Text != "")
                        {
                            str1 = str1 + "and" + " " + "a.PartNo=" + "'" + TxtEPartNo.Text + "'";
                        }
                        if (TxtEEntryNo.Text != "")
                        {
                            str1 = str1 + "and" + " " + "a.EntryNo=" + "'" + TxtEEntryNo.Text + "'";
                        }
                        if (TxtELocation.Text != "")
                        {
                            str1 = str1 + "and" + " " + "a.LocationCode=" + "'" + TxtELocation.Text + "'";
                        }
                        SW.SWComSearch(str1, "EditCustomer", "a.CustCode", "b.CustomerName", this, "where", "Customer Code", "Customer Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "EditPartNo":
                        string str2 = "select distinct a.PartNo,b.ItemName from Tbl_NpdFeasibility a,Tbl_ItemHd b where a.PartNo=b.ItemCode and AccYear='" + SWOT_MFG.MdlAuto.StrAccYear + "'";

                        if (TxtECustomerCode.Text != "")
                        {
                            str2 = str2 + " and" + " " + "a.CustCode=" + "'" + TxtECustomerCode.Text + "'";
                        }
                        if (TxtEEntryNo.Text != "")
                        {
                            str2 = str2 + " and" + " " + "a.EntryNo=" + "'" + TxtEEntryNo.Text + "'";
                        }
                        if (TxtELocation.Text != "")
                        {
                            str2 = str2 + "and" + " " + "a.LocationCode=" + "'" + TxtELocation.Text + "'";
                        }
                        SW.SWComSearch(str2, "EditPartNo", "a.PartNo", "b.ItemName", this, "where", "Part No", "Part Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "EditEntryNo":
                        string str3 = "select distinct a.EntryNo,a.EntryDate from Tbl_NpdFeasibility a where AccYear='" + SWOT_MFG.MdlAuto.StrAccYear + "'";

                        if (TxtECustomerCode.Text != "")
                        {
                            str3 = str3 + "and" + " " + "a.CustCode=" + "'" + TxtECustomerCode.Text + "'";
                        }
                        if (TxtEPartNo.Text != "")
                        {
                            str3 = str3 + "and" + " " + "a.PartNo=" + "'" + TxtEPartNo.Text + "'";
                        }
                        if (TxtELocation.Text != "")
                        {
                            str3 = str3 + "and" + " " + "a.LocationCode=" + "'" + TxtELocation.Text + "'";
                        }
                        SW.SWComSearch(str3, "EditEntryNo", "a.EntryNo", "a.EntryDate", this, "where", "Entry No", "Entry Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "EditLocation":
                        string str4 = " select distinct  a.LocationCode,b.LocationName FROM Tbl_NpdFeasibility a,Tbl_Location b where a.LocationCode=b.LocationCode and a.AccYear='" + SWOT_MFG.MdlAuto.StrAccYear + "'";

                        if (TxtEPartNo.Text != "")
                        {
                            str4 = str4 + "and" + " " + "a.PartNo=" + "'" + TxtEPartNo.Text + "'";
                        }
                        if (TxtEEntryNo.Text != "")
                        {
                            str4 = str4 + "and" + " " + "a.EntryNo=" + "'" + TxtEEntryNo.Text + "'";
                        }
                        if (TxtECustomerCode.Text != "")
                        {
                            str4 = str4 + "and" + " " + "a.CustCode=" + "'" + TxtECustomerCode.Text + "'";
                        }
                        SW.SWComSearch(str4, "EditLocation", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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

                    case "EditLocation":
                        TxtELocation.Text = FrmView.listvar;
                        TxtELocationName.Text = FrmView.ListSubVar;
                        break;

                    case "Entry":
                        TxtEEntryNo.Text = FrmView.listvar;
                        break;
                    case "Part":
                        TxtPartNo.Text = FrmView.listvar;
                        TxtPartName.Text = FrmView.ListSubVar;
                        TxtOrder.Text = FrmView.ListSubVar3;

                        break;
                    case "Customer":
                        TxtCustomerCode.Text = FrmView.listvar;
                        TxtCustomerName.Text = FrmView.ListSubVar;
                        break;

                    case "ApprovedBy":
                        TxtApprovedBy.Text = FrmView.ListSubVar;
                        //TxtCustomerName.Text = FrmView.ListSubVar;
                        break;

                    case "Enquiry":
                        TxtAEnquiryNo.Text = FrmView.listvar;
                        //DateTime Date = Convert.ToDateTime("EnquiryDate");
                        TxtCustomerCode.Text = SW.SWGet_Name("CustomerCode", "Tbl_EnquiryHD", "EnquiryNo", TxtAEnquiryNo.Text);
                        TxtEnqNo.Text = SW.SWGet_Name("CustEnquiryNo", "Tbl_EnquiryHD", "EnquiryNo", TxtAEnquiryNo.Text);
                        TxtEnqDt.Text = Convert.ToDateTime(SW.SWGet_Name("EnquiryDate", "Tbl_EnquiryHD", "EnquiryNo", TxtAEnquiryNo.Text)).ToString("dd/MM/yyyy");

                        //TxtPartNo.Text = SW.SWGet_Name("PartNo", "Tbl_EnquiryDt", "EnquiryNo", TxtAEnquiryNo.Text);
                        //TxtOrder.Text = SW.SWGet_Name("Quantity", "Tbl_EnquiryDt", "EnquiryNo", TxtAEnquiryNo.Text);
                        TxtCustomerName.Text = SW.SWGet_Name("CustomerName", "Tbl_EnquiryHD", "EnquiryNo", TxtAEnquiryNo.Text);
                        DataTable dt = BL.selectNPDFeasibility("ViewAll", TxtAEnquiryNo.Text, TxtCustomerCode.Text, "", "");
                        int row = dt.Rows.Count;
                        if (row > 0)
                        {
                            BtnPreview.Enabled = true;
                        }
                        else
                        {
                            BtnPreview.Enabled = false;
                        }
                        break;

                    case "FR":
                        //int selectedRow = GrdItemSourcing.Row;
                        //GrdItemSourcing[selectedRow, 1] = FrmView.listvar;
                        ////GrdItemSourcing[selectedRow, 2] = FrmView.ListSubVar;
                        //break;



                        int RowCount = GrdItemSourcing.RowSel;
                        if (SW.SWFlexGridCheckReapted(GrdItemSourcing, FrmView.listvar, 1))
                        {
                            RowCount = GrdItemSourcing.Rows.Count;
                            GrdItemSourcing[RowCount - 1, 1] = FrmView.listvar;
                            GrdItemSourcing[RowCount - 1, 2] = FrmView.ListSubVar;
                        }
                        else
                        {
                            MessageBox.Show("This Item Already Exists", SW.strCompanyName);
                        }
                        break;
                    case "CustomerPartNo":
                        int RowCount1 = GrdItemsReq.RowSel;
                        if (SW.SWFlexGridCheckReapted(GrdItemsReq, FrmView.listvar, 1))
                        {
                            RowCount1 = GrdItemsReq.Rows.Count;
                            GrdItemsReq[RowCount1 - 1, 1] = FrmView.listvar;
                        }
                        else
                        {
                            MessageBox.Show("This Item Already Exists", SW.strCompanyName);
                        }
                        break;

                    case "Equipment":
                        int selectedRow1 = GrdEquipReq.Row;
                        GrdEquipReq[selectedRow1, 1] = FrmView.listvar;
                        GrdEquipReq[selectedRow1, 2] = FrmView.ListSubVar;
                        break;

                    case "Machinery":

                        RowCount = GrdOutSourcing.RowSel;
                        if (SW.SWFlexGridCheckReapted(GrdOutSourcing, FrmView.listvar, 1))
                        {
                            RowCount = GrdOutSourcing.Rows.Count;
                            GrdOutSourcing[RowCount - 1, 1] = FrmView.listvar;
                            GrdOutSourcing[RowCount - 1, 2] = FrmView.ListSubVar;
                        }
                        else
                        {
                            MessageBox.Show("This Item Already Exists", SW.strCompanyName);
                        }
                        break;
                    case "MachineDesc":

                          RowCount = GrdProdCapacity.RowSel;
                        if (SW.SWFlexGridCheckReapted(GrdProdCapacity, FrmView.listvar, 1))
                        {
                            RowCount = GrdProdCapacity.Rows.Count;
                          // GrdProdCapacity[RowCount - 1, 1] = FrmView.ListSubVar;
                           GrdProdCapacity[RowCount - 1, 2] = FrmView.ListSubVar;
                        }
                        else
                        {
                            MessageBox.Show("This Item Already Exists", SW.strCompanyName);
                        }

                       

                     

//                        int rowIndex = GrdProdCapacity.RowSel;
//if (rowIndex < GrdProdCapacity.Rows.Fixed)
//    rowIndex = GrdProdCapacity.Rows.Fixed;

//if (SW.SWFlexGridCheckReapted(GrdProdCapacity, FrmView.listvar, 1))
//{
//    if (GrdProdCapacity.Rows.Count <= rowIndex)
//        GrdProdCapacity.Rows.Count = rowIndex + 1;

//    GrdProdCapacity[rowIndex, 1] = FrmView.ListSubVar; // Process Description
//    GrdProdCapacity[rowIndex, 2] = FrmView.ListSubVar; // Machines Description
//}
//else
//{
//    MessageBox.Show("This Item Already Exists", SW.strCompanyName);
//}


                        break;

                    //int selectedRow2 = GrdOutSourcing.Row;
                    ////GrdOutSourcing[selectedRow, 1] = FrmView.listvar;
                    //GrdOutSourcing[selectedRow2, 1] = FrmView.listvar;
                    //break;


                    


                    case "Mould":
                        int selectedRow3 = GrdDiesReq.Row;
                        GrdDiesReq[selectedRow3, 1] = FrmView.listvar;
                        GrdDiesReq[selectedRow3, 2] = FrmView.ListSubVar;
                        break;

                        

                    case "ProductionCapacity":
                        //int selectedRow4 = GrdProdCapacity.Row;
                        //GrdProdCapacity[selectedRow4, 1] = FrmView.listvar;
                        //GrdProdCapacity[selectedRow4, 2] = FrmView.ListSubVar;
                        //break;


                        RowCount = GrdProdCapacity.RowSel;
                        if (SW.SWFlexGridCheckReapted(GrdProdCapacity, FrmView.listvar, 1))
                        {
                            RowCount = GrdProdCapacity.Rows.Count;
                            GrdProdCapacity[RowCount - 1, 1] = FrmView.ListSubVar;
                      //  GrdProdCapacity[RowCount - 1, 2] = FrmView.ListSubVar;
                        }
                        else
                        {
                            MessageBox.Show("This Item Already Exists", SW.strCompanyName);
                        }
                        break;

                    case "TestReq":
                        int selectedRow5 = GrdInstReq.Row;
                        GrdInstReq[selectedRow5, 1] = FrmView.listvar;
                        GrdInstReq[selectedRow5, 2] = FrmView.ListSubVar;
                        break;

                    case "EditCustomer":
                        TxtECustomerCode.Text = FrmView.listvar;
                        TxtECustomerName.Text = FrmView.ListSubVar;
                        break;

                    case "EditPartNo":
                        TxtEPartNo.Text = FrmView.listvar;
                        TxtEPartName.Text = FrmView.ListSubVar;
                        break;


                    case "EditEntryNo":
                        TxtEEntryNo.Text = FrmView.listvar;
                        //TxtECustomerName.Text = FrmView.ListSubVar;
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmNPDFeasibility");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmNPDFeasibility");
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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmNPDFeasibility");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }

        }

        private void TxtCustomerCode_DoubleClick(object sender, EventArgs e)
        {
            //try
            //{
            //    if (BtnSubmit.Text == "&Submit")
            //    {
            //        Callsearch("Customer");
            //        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FeasibilityReview");
            //        FrmV.Show(this);

            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtCustomerCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            //try
            //{
            //    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
            //    {
            //        Callsearch("Customer");
            //        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FeasibilityReview");
            //        FrmV.ShowDialog(this);
            //        e.Handled = true;
            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtCustomerCode_KeyDown(object sender, KeyEventArgs e)
        {
            //int keyCode = (int)Keys.F1;
            //if ((int)e.KeyCode == keyCode)
            //{
            //    Callsearch("Customer");
            //    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FeasibilityReview");
            //    FrmV.ShowDialog(this);
            //}
            //else
            //{
            //    e.SuppressKeyPress = false;
            //}
        }

        private void TxtEEntryNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("EditEntryNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmNPDFeasibility");
                    FrmV.Show(this);

                }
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
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    Callsearch("EditEntryNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmNPDFeasibility");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEEntryNo_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("EditEntryNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmNPDFeasibility");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    SW.SetFunctionalrights("NPD", "Feasibility Review");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    GrdEquipReq.Rows.Count = 1;
                    GrdEquipReq.Rows.Count = 2;
                    GrdProdCapacity.Rows.Count = 2;
                    GrdProdCapacity.Rows.Count = 3;
                    GrdItemsReq.Rows.Count = 1;
                    GrdItemsReq.Rows.Count = 2;
                    GrdItemSourcing.Rows.Count = 1;
                    GrdItemSourcing.Rows.Count = 2;
                    GrdOutSourcing.Rows.Count = 1;
                    GrdOutSourcing.Rows.Count = 2;
                    GrdDiesReq.Rows.Count = 1;
                    GrdDiesReq.Rows.Count = 2;
                    GrdInstReq.Rows.Count = 1;
                    GrdInstReq.Rows.Count = 2;
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    CodeGen();
                    SW.SWRowHeaderNoComp(GrdItemsReq);
                    SW.SWRowHeaderNoComp(GrdItemSourcing);
                    SW.SWRowHeaderNoComp(GrdOutSourcing);
                    SW.SWRowHeaderNoComp(GrdDiesReq);
                    SW.SWRowHeaderNoComp(GrdInstReq);
                    SW.SWRowHeaderNocomp1(GrdEquipReq);
                    SW.SWRowHeaderNocomp1(GrdProdCapacity);
                    TxtPreparedBy.Text = MdlAuto.StrUserName;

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

        private void BtnGet_Click(object sender, EventArgs e)
        {
            FGrdManufacturing.Rows.Count = 1;

            DataTable DS = new DataTable();
            DS = BL.selectNPDFeasibility("Get", TxtEEntryNo.Text, TxtEPartNo.Text, TxtECustomerCode.Text, MdlAuto.StrAccYear);
            int row = DS.Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    FGrdManufacturing.Rows.Add();
                    // FlexAppotEdit[i + 1, 0] = DS.Rows[i]["RowNumber"].ToString();
                    FGrdManufacturing[i + 1, 1] = DS.Rows[i]["LocationCode"].ToString();
                    FGrdManufacturing[i + 1, 2] = DS.Rows[i]["EntryNo"].ToString();
                    FGrdManufacturing[i + 1, 3] = Convert.ToDateTime(DS.Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                    FGrdManufacturing[i + 1, 4] = DS.Rows[i]["PartNo"].ToString();

                    FGrdManufacturing[i + 1, 6] = DS.Rows[i]["CustCode"].ToString();
                    FGrdManufacturing[i + 1, 7] = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", DS.Rows[i]["CustCode"].ToString());
                }
                SW.SWRowHeaderNocomp(FGrdManufacturing);
            }
        }

        private void button1_Click(object sender, EventArgs e)
        {
            TxtEEntryNo.Clear();
            TxtEPartNo.Clear();
            TxtEPartName.Clear();
            TxtECustomerCode.Clear();
            TxtECustomerName.Clear();
            TxtELocation.Clear();
            TxtELocationName.Clear();
        }

        private void FGrdManufacturing_MouseClick(object sender, MouseEventArgs e)
        {
            try
            {
                int selectedRow = FGrdManufacturing.Row;
                if (FGrdManufacturing.MouseRow > 0)
                {
                    if (selectedRow >= 1)
                    {
                        if (Convert.ToString(FGrdManufacturing[selectedRow, 1]) != "")
                        {
                            if (FGrdManufacturing.ColSel == 8)
                            {
                                StrAction = "Update";
                                BtnSubmit.Text = "&Update";
                                BtnUpload.Enabled = false;
                                string sp = (Convert.ToString(FGrdManufacturing[selectedRow, 2]));
                                string[] sps;
                                sps = sp.Split("/".ToCharArray());
                                TxtEntryNo.Text = Convert.ToString(FGrdManufacturing[selectedRow, 2]).Substring(sps[0].Length - 5, 5);
                                DisplayHeaderTable("SelectHd", Convert.ToString(FGrdManufacturing[selectedRow, 2]));
                                DisplayDtTable("SelectDt", Convert.ToString(FGrdManufacturing[selectedRow, 2]));
                                DisplayDtTable1("Selectsourcing", Convert.ToString(FGrdManufacturing[selectedRow, 2]));
                                DisplayDtTable2("SelectOutSourcing", Convert.ToString(FGrdManufacturing[selectedRow, 2]));
                                DisplayDtTable3("SelectDiesReq", Convert.ToString(FGrdManufacturing[selectedRow, 2]));
                                DisplayDtTable4("SelectInstrument", Convert.ToString(FGrdManufacturing[selectedRow, 2]));
                                DisplayDtTable5("SelectProductionCapacity", Convert.ToString(FGrdManufacturing[selectedRow, 2]));
                                DisplayDtTable6("SelectEquipReq", Convert.ToString(FGrdManufacturing[selectedRow, 2]));
                                DisplayDtTable7("UpdateAll", Convert.ToString(FGrdManufacturing[selectedRow, 2]));
                                DisplayDtTable8("UpdateAll", Convert.ToString(FGrdManufacturing[selectedRow, 2]));
                                TbCtrlAPQP.SelectedTab = Add;

                                SW.SWFormButtonStatus(this, "Update");
                            }
                            else if (FGrdManufacturing.ColSel == 9)
                            {


                                string Entry = Convert.ToString(FGrdManufacturing[selectedRow, 1]);
                                string TblPlanNo = SW.SWGet_Name("EntryNo", "Tbl_NpdFeasibility", "EntryNo", Entry);
                                //if (Entry == TblPlanNo)
                                //{

                                if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                {
                                    String StrDeleteErrorResult;
                                    DataTable DeleteDtData = new DataTable();
                                    DeleteDtData = BL.DeleteNPDFeasibility(Convert.ToString(FGrdManufacturing[selectedRow, 2]), "Delete", "", "", "");
                                    StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);

                                    MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                    //DtData.Rows.Clear();
                                    FGrdManufacturing.Rows.Count = 1;
                                    FGrdManufacturing.Rows.Count = 2;
                                    SW.SWCntrlsClear(this);
                                    StrAction = "Save";
                                    SW.SWFormButtonStatus(this, "Save");
                                    FillGrid();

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

        private void dateTimePicker1_ValueChanged(object sender, EventArgs e)
        {
            TxtEnqDt.Text = Convert.ToDateTime(dateTimePicker1.Text).ToString("dd/MM/yyyy");
        }

        private void GrdItemsReq_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNoComp(GrdItemsReq);
        }

        private void GrdItemsReq_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            SW.SWRowHeaderNoComp(GrdItemsReq);
        }

        private void GrdFill()
        {
            GrdProdCapacity.Clear();
            GrdProdCapacity.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.Free;
            GrdProdCapacity.Rows[1].AllowMerging = true;
            GrdProdCapacity.Rows[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            GrdProdCapacity.Rows[2].AllowMerging = true;
            GrdProdCapacity.Rows[2].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

            GrdProdCapacity.Cols[0].AllowMerging = true;
            GrdProdCapacity.Cols[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            GrdProdCapacity.Cols[1].AllowMerging = true;
            GrdProdCapacity.Cols[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            GrdProdCapacity.Cols[2].AllowMerging = true;
            GrdProdCapacity.Cols[2].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            GrdProdCapacity.Rows[0].AllowMerging = true;
            GrdProdCapacity.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            //GrdProdCapacity.Cols[3].AllowMerging = true;

            GrdProdCapacity.Cols[3].AllowMerging = true;
            GrdProdCapacity.Cols[3].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            GrdProdCapacity.Cols[4].AllowMerging = true;
            GrdProdCapacity.Cols[4].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            GrdProdCapacity.Cols[5].AllowMerging = true;
            GrdProdCapacity.Cols[5].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            GrdProdCapacity.Cols[6].AllowMerging = true;
            GrdProdCapacity.Cols[6].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            GrdProdCapacity.Cols[7].AllowMerging = true;
            GrdProdCapacity.Cols[7].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            GrdProdCapacity.Cols[8].AllowMerging = true;
            GrdProdCapacity.Cols[8].StyleNew.TextAlign = TextAlignEnum.CenterCenter;



            GrdProdCapacity[0, 0] = "SINo";
            GrdProdCapacity[1, 0] = "SINo";
            GrdProdCapacity[0, 1] = "Process Description";
            GrdProdCapacity[1, 1] = "Process Description";

          /*  GrdProdCapacity[0, 2] = "Output / Hour in Nos";
            GrdProdCapacity[1, 2] = "Output / Hour in Nos";



            GrdProdCapacity[0, 3] = "Capacity Per Machine1";
            GrdProdCapacity[0, 4] = "Capacity Per Machine2";
            GrdProdCapacity[0, 5] = "Capacity Per Machine3";




            GrdProdCapacity[1, 3] = "For One Shifts";

            GrdProdCapacity[1, 4] = "For Two Shifts";

            GrdProdCapacity[1, 5] = "For Three Shifts";


            GrdProdCapacity[0, 6] = "Machines Available";
            GrdProdCapacity[1, 6] = "Machines Available";

            GrdProdCapacity[0, 7] = "No Of Quantity";
            GrdProdCapacity[1, 7] = "No Of Quantity"; 
            */

            GrdProdCapacity[0, 2] = "Machines Description";
            GrdProdCapacity[1, 2] = "Machines Description";

            GrdProdCapacity[0, 3] = "Output / Hour in Nos";
            GrdProdCapacity[1, 3] = "Output / Hour in Nos";



            GrdProdCapacity[0, 4] = "Capacity Per Machine1";
            GrdProdCapacity[0, 5] = "Capacity Per Machine2";
            GrdProdCapacity[0, 6] = "Capacity Per Machine3";




            GrdProdCapacity[1, 4] = "For One Shifts";

            GrdProdCapacity[1, 5] = "For Two Shifts";

            GrdProdCapacity[1, 6] = "For Three Shifts";


            GrdProdCapacity[0, 7] = "Machines Available";
            GrdProdCapacity[1, 7] = "Machines Available";

            GrdProdCapacity[0, 8] = "No Of Quantity";
            GrdProdCapacity[1, 8] = "No Of Quantity"; 



            SW.SWRowHeaderNocomp1(GrdProdCapacity);
        }

        ////private void GrdFill1()
        ////{
        ////    GrdEquipReq.Clear();
        ////    GrdEquipReq.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.Free;
        ////    GrdEquipReq.Rows[1].AllowMerging = true;
        ////    GrdEquipReq.Rows[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
        ////    GrdEquipReq.Rows[2].AllowMerging = true;
        ////    GrdEquipReq.Rows[2].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

        ////    GrdEquipReq.Cols[0].AllowMerging = true;
        ////    GrdEquipReq.Cols[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
        ////    GrdEquipReq.Cols[1].AllowMerging = true;
        ////    GrdEquipReq.Cols[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
        ////    GrdEquipReq.Cols[2].AllowMerging = true;
        ////    GrdEquipReq.Cols[2].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
        ////    GrdEquipReq.Rows[0].AllowMerging = true;
        ////    GrdEquipReq.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
        ////    //GrdProdCapacity.Cols[3].AllowMerging = true;

        ////    GrdEquipReq.Cols[3].AllowMerging = true;
        ////    GrdEquipReq.Cols[3].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
        ////    GrdEquipReq.Cols[4].AllowMerging = true;
        ////    GrdEquipReq.Cols[4].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
        ////    GrdEquipReq.Cols[5].AllowMerging = true;
        ////    GrdEquipReq.Cols[5].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
        ////    GrdEquipReq.Cols[6].AllowMerging = true;
        ////    GrdEquipReq.Cols[6].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
        ////    GrdEquipReq.Cols[7].AllowMerging = true;
        ////    GrdEquipReq.Cols[7].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
        ////    GrdEquipReq.Cols[8].AllowMerging = true;
        ////    GrdEquipReq.Cols[8].StyleNew.TextAlign = TextAlignEnum.CenterCenter;



        ////    GrdEquipReq[0, 0] = "SI.No";
        ////    GrdEquipReq[1, 0] = "SI.No";
        ////    GrdEquipReq[0, 1] = "ProcessesIdentified";
        ////    GrdEquipReq[1, 1] = "Processes Identified";

        ////    GrdEquipReq[0, 2] = "EquipmentReq";
        ////    GrdEquipReq[1, 2] = "EquipmentReq";



        ////    GrdEquipReq[0, 3] = "Available";
        ////    GrdEquipReq[1, 3] = "NotAvailable";


        ////}

        private void GrdItemsReq_KeyDown(object sender, KeyEventArgs e)
        {

            if (e.KeyCode == Keys.F2)
            {
                if (GrdItemsReq.Rows.Count > 1)
                {
                    SW.C1RowDelete(GrdItemsReq);
                    SW.SWRowHeaderNocomp(GrdItemsReq);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                e.SuppressKeyPress = true;
                SW.C1RowInsert(GrdItemsReq);
                SW.SWRowHeaderNocomp(GrdItemsReq);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(GrdItemsReq, GrdItemsReq.Cols.Count, 13);
                SW.SWRowHeaderNocomp(GrdItemsReq);
            }
        }

        private void GrdItemSourcing_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F2)
            {
                if (GrdItemSourcing.Rows.Count > 1)
                {
                    SW.C1RowDelete(GrdItemSourcing);
                    SW.SWRowHeaderNocomp(GrdItemSourcing);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                e.SuppressKeyPress = true;
                SW.C1RowInsert(GrdItemSourcing);
                SW.SWRowHeaderNocomp(GrdItemSourcing);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(GrdItemSourcing, GrdItemSourcing.Cols.Count, 13);
                SW.SWRowHeaderNocomp(GrdItemSourcing);
            }
        }



        private void TbCtrlAPQP_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbCtrlAPQP.SelectedTab.Text == "Edit")
                {
                    SW.SWCntrlsClear(this);
                    //FlxGrdMeasureSysAnalysis.Rows.Count = 1;

                    CodeGen();
                    StrAction = "Save";
                    FillGrid();
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    GrdEquipReq.Rows.Count = 1;
                    GrdEquipReq.Rows.Count = 2;
                    GrdProdCapacity.Rows.Count = 2;
                    GrdProdCapacity.Rows.Count = 3;
                    GrdItemsReq.Rows.Count = 1;
                    GrdItemsReq.Rows.Count = 2;
                    GrdItemSourcing.Rows.Count = 1;
                    GrdItemSourcing.Rows.Count = 2;
                    GrdOutSourcing.Rows.Count = 1;
                    GrdOutSourcing.Rows.Count = 2;
                    GrdDiesReq.Rows.Count = 1;
                    GrdDiesReq.Rows.Count = 2;
                    GrdInstReq.Rows.Count = 1;
                    GrdInstReq.Rows.Count = 2;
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
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
            SW.SWRowHeaderNoComp(FGrdManufacturing);
        }

        private void TxtPartNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Part");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmNPDFeasibility");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmNPDFeasibility");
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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmNPDFeasibility");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void CmbManfacturing_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void CmbManfacturing_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtEEntryNo_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtOrder_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (StrAction == "Update")
                {
                    if (e.KeyCode == Keys.Right || e.KeyCode == Keys.Left || e.KeyCode == Keys.RControlKey || e.KeyCode == Keys.LControlKey)
                    {
                        e.Handled = false;
                    }
                    else
                    {
                        e.Handled = true;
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

        private void TxtOrder_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(TxtOrder.Text, e);
                int ascii = Convert.ToInt16(e.KeyChar);
                if ((ascii >= 48 && ascii <= 57) || (ascii == 8) || (ascii == 32) || (ascii == 44))
                {
                    e.Handled = false;
                }
                else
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

        private void GrdProdCapacity_Click(object sender, EventArgs e)
        {

        }

        private void GrdItemSourcing_KeyDown_1(object sender, KeyEventArgs e)
        {
            int selectedRow = GrdItemSourcing.Row;

            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
            }
            if (e.KeyCode == Keys.F1)
            {
                if (GrdItemSourcing.ColSel == 1)
                {
                    //SWOT_MFG.FeasibilityRevPOP RevPop = new SWOT_MFG.FeasibilityRevPOP(DtData8);
                    //RevPop.Show(this);
                    Callsearch("FR");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmNPDFeasibility");
                    FrmV.Show(this);
                }

            }
            if (e.KeyCode == Keys.F2)
            {
                if (GrdItemSourcing.Rows.Count > 1)
                {
                    SW.C1RowDelete(GrdItemSourcing);
                    SW.SWRowHeaderNocomp(GrdItemSourcing);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                e.SuppressKeyPress = true;
                SW.C1RowInsert(GrdItemSourcing);
                SW.SWRowHeaderNocomp(GrdItemSourcing);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(GrdItemSourcing, GrdItemSourcing.Cols.Count, 13);
                SW.SWRowHeaderNocomp(GrdItemSourcing);
            }
        }

        private void GrdEquipReq_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F2)
            {
                if (GrdEquipReq.Rows.Count > 1)
                {
                    SW.C1RowDelete(GrdEquipReq);
                    SW.SWRowHeaderNocomp1(GrdEquipReq);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                e.SuppressKeyPress = true;
                SW.C1RowInsert(GrdEquipReq);
                SW.SWRowHeaderNocomp1(GrdEquipReq);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(GrdEquipReq, GrdEquipReq.Cols.Count, 13);
                SW.SWRowHeaderNocomp1(GrdEquipReq);
            }
        }

        private void GrdOutSourcing_KeyDown(object sender, KeyEventArgs e)
        {
            int selectedRow = GrdOutSourcing.Row;

            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
            }

            if (GrdOutSourcing.ColSel == 1)
            {
                //SWOT_MFG.FeasibilityRevPOP RevPop = new SWOT_MFG.FeasibilityRevPOP(DtData8);
                //RevPop.Show(this);
                Callsearch("Machinery");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmNPDFeasibility");
                FrmV.Show(this);
            }
            if (e.KeyCode == Keys.F2)
            {
                if (GrdOutSourcing.Rows.Count > 1)
                {
                    SW.C1RowDelete(GrdOutSourcing);
                    SW.SWRowHeaderNocomp(GrdOutSourcing);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                e.SuppressKeyPress = true;
                SW.C1RowInsert(GrdOutSourcing);
                SW.SWRowHeaderNocomp(GrdOutSourcing);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(GrdOutSourcing, GrdOutSourcing.Cols.Count, 13);
                SW.SWRowHeaderNocomp(GrdOutSourcing);
            }
        }

        private void GrdDiesReq_KeyDown(object sender, KeyEventArgs e)
        {
            //int selectedRow = GrdDiesReq.Row;

            //if (e.KeyCode == Keys.Enter)
            //{
            //    e.SuppressKeyPress = true;
            //}

            //if (e.KeyCode == Keys.F1)
            //{
            //    if (GrdDiesReq.ColSel == 1)
            //    {
            //        //SWOT_MFG.FeasibilityRevPOP RevPop = new SWOT_MFG.FeasibilityRevPOP(DtData8);
            //        //RevPop.Show(this);
            //        Callsearch("Mould");
            //        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FeasibilityReviewRep");
            //        FrmV.Show(this);
            //    }

            //}

            if (e.KeyCode == Keys.F2)
            {
                if (GrdDiesReq.Rows.Count > 1)
                {
                    SW.C1RowDelete(GrdDiesReq);
                    SW.SWRowHeaderNocomp(GrdDiesReq);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                e.SuppressKeyPress = true;
                SW.C1RowInsert(GrdDiesReq);
                SW.SWRowHeaderNocomp(GrdDiesReq);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(GrdDiesReq, GrdDiesReq.Cols.Count, 13);
                SW.SWRowHeaderNocomp(GrdDiesReq);
            }
        }

        private void GrdProdCapacity_KeyDown(object sender, KeyEventArgs e)
        {
            int selectedRow = GrdProdCapacity.Row;

            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
            }

            if (e.KeyCode == Keys.F1)
            {
                if (GrdProdCapacity.ColSel == 1)
                {
                    //SWOT_MFG.FeasibilityRevPOP RevPop = new SWOT_MFG.FeasibilityRevPOP(DtData8);
                    //RevPop.Show(this);
                    Callsearch("ProductionCapacity");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmNPDFeasibility");
                    FrmV.Show(this);
                }

                if (GrdProdCapacity.ColSel == 2)
                {
                    //SWOT_MFG.FeasibilityRevPOP RevPop = new SWOT_MFG.FeasibilityRevPOP(DtData8);
                    //RevPop.Show(this);
                    Callsearch("MachineDesc");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmNPDFeasibility");
                    FrmV.Show(this);
                }

            }
            if (e.KeyCode == Keys.F2)
            {
                if (GrdProdCapacity.Rows.Count > 1)
                {
                    SW.C1RowDelete(GrdProdCapacity);
                    SW.SWRowHeaderNocomp1(GrdProdCapacity);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                e.SuppressKeyPress = true;
                SW.C1RowInsert(GrdProdCapacity);
                SW.SWRowHeaderNocomp1(GrdProdCapacity);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(GrdProdCapacity, GrdProdCapacity.Cols.Count, 13);
                SW.SWRowHeaderNocomp1(GrdProdCapacity);
            }
        }

        private void GrdInstReq_KeyDown(object sender, KeyEventArgs e)
        {
            //int selectedRow = GrdInstReq.Row;

            //if (e.KeyCode == Keys.Enter)
            //{
            //    e.SuppressKeyPress = true;
            //}
            //if (e.KeyCode == Keys.F1)
            //{
            //    if (GrdInstReq.ColSel == 1)
            //    {
            //        //SWOT_MFG.FeasibilityRevPOP RevPop = new SWOT_MFG.FeasibilityRevPOP(DtData8);
            //        //RevPop.Show(this);
            //        Callsearch("TestReq");
            //        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FeasibilityReviewRep");
            //        FrmV.Show(this);
            //    }

            //}
            if (e.KeyCode == Keys.F2)
            {
                if (GrdInstReq.Rows.Count > 1)
                {
                    SW.C1RowDelete(GrdInstReq);
                    SW.SWRowHeaderNocomp(GrdInstReq);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                e.SuppressKeyPress = true;
                SW.C1RowInsert(GrdInstReq);
                SW.SWRowHeaderNocomp(GrdInstReq);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(GrdInstReq, GrdInstReq.Cols.Count, 13);
                SW.SWRowHeaderNocomp(GrdInstReq);
            }
        }

        private void GrdItemsReq_KeyDown_1(object sender, KeyEventArgs e)
        {
            int selectedRow = GrdItemsReq.Row;

            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
            }
            if (e.KeyCode == Keys.F1)
            {
                if (GrdItemsReq.ColSel == 1)
                {

                    Callsearch("CustomerPartNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmNPDFeasibility");
                    FrmV.Show(this);
                }

            }
            if (e.KeyCode == Keys.F2)
            {
                if (GrdItemsReq.Rows.Count > 1)
                {
                    SW.C1RowDelete(GrdItemsReq);
                    SW.SWRowHeaderNocomp(GrdItemsReq);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                e.SuppressKeyPress = true;
                SW.C1RowInsert(GrdItemsReq);
                SW.SWRowHeaderNocomp(GrdItemsReq);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(GrdItemsReq, GrdItemsReq.Cols.Count, 13);
                SW.SWRowHeaderNocomp(GrdItemsReq);
            }
        }

        private void TxtAEnquiryNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Enquiry");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmNPDFeasibility");
                    FrmV.Show(this);

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtAEnquiryNo_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Enquiry");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmNPDFeasibility");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtAEnquiryNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    Callsearch("Enquiry");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmNPDFeasibility");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnPreview_Click(object sender, EventArgs e)
        {
            //String InnEnquiryNo = TxtAEnquiryNo.Text;
            //CustEnquiry Enquiry = new CustEnquiry(InnEnquiryNo);
            //Enquiry.Dock = DockStyle.None;
            //Enquiry.Location = new Point(1, 0);
            //Enquiry.StartPosition = FormStartPosition.CenterParent;
            ////tabControl1.Visible = false;
            // Enquiry.Show();
            ////Enquiry.call();
            //Enquiry.BringToFront();

            //if (BtnUpload.Text == "&Attached Upload")
            //{
            //    DisplayEnquiryFeasibility();

            //}
            //else
            //{
            //    GrdCustEnq.RowCount = 1;
            //}

            GrdFeasibilityRev.Rows.Clear();
            TbCtrlAPQP.Visible = false;
            groupBox1.Visible = false;
            groupBox2.Visible = false;
            groupBox3.Visible = true;
            btnok.Enabled = true;
            button2.Enabled = true;
            TxtInnEnq.ReadOnly = true;
            TxtInnCustCode.ReadOnly = true;
            TxtInnPartCode.ReadOnly = true;
            TxtInnEnqDate.ReadOnly = true;
            TxtInnCustName.ReadOnly = true;
            TxtInnPartName.ReadOnly = true;
            if (BtnSubmit.Text == "&Submit")
            {
                GrdFeasibilityRev.ReadOnly = true;
            }
            if (BtnSubmit.Text == "&Submit")
            {
                DisplayEnquiryDetails();
            }
            else
            {
                DisplayEnquiryFeasibility();
            }
            SW.SWRowHeaderNo(GrdFeasibilityRev);

            //if (BtnSubmit.Text == "&Update")
            //{
            //    if (BtnPreview.Text == "&Attached Preview")
            //    {
            //        DisplayEnquiryFeasibility();
            //    }
            //    else
            //    {
            //        DisplayEnquiryFeasibility();
            //    }
            //}
        }

        public void call()
        {
            StrAction = "Update";
            BtnSubmit.Text = "&Update";
        }

        private void DisplayEnquiryDetails()
        {

            //DataTable dt = BL.selectNPDFR("ViewAll", TxtPartNo.Text, TxtAEnquiryNo.Text, TxtCustomerCode.Text,"");
            DataTable dt = BL.selectNPDFeasibility("ViewAll", TxtAEnquiryNo.Text, TxtCustomerCode.Text, "", "");
            int row = dt.Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i <= dt.Rows.Count - 1; i++)
                {
                    GrdFeasibilityRev.Rows.Add();
                    TxtInnEnq1.Text = dt.Rows[i]["InnEnquiryNo"].ToString();
                    TxtInnerCustCode.Text = dt.Rows[i]["InnCustomerCode"].ToString();
                    TxtInnerPartCode.Text = dt.Rows[i]["InnPartCode"].ToString();
                    TxtInnerEnqDate.Text = dt.Rows[i]["InnEnquiryDate"].ToString();
                    TxtInnerCustName.Text = dt.Rows[i]["InnCustomerName"].ToString();
                    TxtInnerPartName.Text = dt.Rows[i]["InnPartName"].ToString();
                    GrdFeasibilityRev.Rows[i].Cells[0].Value = dt.Rows[i]["DocNo"].ToString();
                    GrdFeasibilityRev.Rows[i].Cells[1].Value = dt.Rows[i]["DocName"].ToString();
                    GrdFeasibilityRev.Rows[i].Cells[4].Value = dt.Rows[i]["DocUpload"].ToString();

                }
                //BtnPreview.Enabled = true;
            }
            //else
            //{
            //    BtnPreview.Enabled = false;
            //}
            SW.SWRowHeaderNo(GrdCustEnq);
        }



        private void DisplayEnquiryFeasibility()
        {
            GrdFeasibilityRev.Rows.Clear();
            DataTable dt = BL.selectNPDFeasibility("FeasibilityReview", TxtAEnquiryNo.Text, TxtCustomerCode.Text, "", "");
            int row = dt.Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i <= dt.Rows.Count - 1; i++)
                {
                    GrdFeasibilityRev.Rows.Add();
                    TxtInnEnq.Text = dt.Rows[i]["InnEnquiryNo"].ToString();
                    TxtInnCustCode.Text = dt.Rows[i]["InnCustomerCode"].ToString();
                    TxtInnPartCode.Text = dt.Rows[i]["InnPartCode"].ToString();
                    TxtInnerEnqDate.Text = dt.Rows[i]["InnEnquiryDate"].ToString();
                    TxtInnCustName.Text = dt.Rows[i]["InnCustomerName"].ToString();
                    TxtInnPartName.Text = dt.Rows[i]["InnPartName"].ToString();

                    GrdFeasibilityRev.Rows[i].Cells[0].Value = dt.Rows[i]["DocNo"].ToString();
                    GrdFeasibilityRev.Rows[i].Cells[1].Value = dt.Rows[i]["DocName"].ToString();
                    GrdFeasibilityRev.Rows[i].Cells[4].Value = dt.Rows[i]["DocUpload"].ToString();
                }
            }
            SW.SWRowHeaderNo(GrdCustEnq);
        }

        private void btnok_Click(object sender, EventArgs e)
        {

           InnerDataDel(DtData7);
            if (BtnUpload.Text == "&AttachedUpload")
            {
                if (BtnSubmit.Text == "&Submit" || BtnSubmit.Text == "&Update")
                {
                    DisplayEnquiryUpload();
                }
                else if (BtnSubmit.Text == "&Update")
                {
                    DisplayEnquiryFeasibility();
                }
            }
            TbCtrlAPQP.Visible = true;
            groupBox1.Visible = true;
            groupBox2.Visible = false;

        }


        private void InnerDataDel(DataTable DT1)
        {
            try
            {
                //int CurrentRow = GrdItemsReq.RowSel;
                string VntGrnNo;
                VntGrnNo = TxtPartNo.Text;
                //string CategoryCode =
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        //string CategoryCode = Convert.ToString(GrdCustEnq.CurrentRow.Cells[2].Value);
                        string ItemCode = TxtInnPartCode.Text;

                        if ((DtData7.Rows[j - 1]["InnPartCode"].ToString() == TxtInnPartCode.Text))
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

        private void button2_Click(object sender, EventArgs e)
        {
            TbCtrlAPQP.Visible = true;
            groupBox1.Visible = true;
            groupBox2.Visible = false;
          //  GrdCustEnq.RowCount = 1;
        }

        private void BtnUpload_Click(object sender, EventArgs e)
        {

            TbCtrlAPQP.Visible = false;
            groupBox1.Visible = false;
            groupBox2.Visible = true;
            groupBox3.Visible = false;
            btnok.Enabled = true;
            button2.Enabled = true;
            TxtInnEnq.ReadOnly = true;
            TxtInnCustCode.ReadOnly = true;
            TxtInnPartCode.ReadOnly = true;
            TxtInnEnqDate.ReadOnly = true;
            TxtInnCustName.ReadOnly = true;
            TxtInnPartName.ReadOnly = true;
       //     GrdCustEnq.RowCount = 1;
       //     GrdCustEnq.ReadOnly = false;
        //    GrdCustEnq.Rows.Clear();

            if (BtnUpload.Text == "&AttachedUpload")
            {
                //DataTable dt = BL.selectNPDFR("DataUpload", TxtPartNo.Text, TxtAEnquiryNo.Text, TxtCustomerCode.Text);
                //int row = dt.Rows.Count;
                //if (row > 0)
                //{
                //    for (int i = 0; i <= dt.Rows.Count - 1; i++)
                //    {
                //GrdFeasibilityRev.Rows.Add();
                //TxtInnEnq.Text = dt.Rows[i]["InnEnquiryNo"].ToString();
                //TxtInnCustCode.Text = dt.Rows[i]["InnCustomerCode"].ToString();
                //TxtInnPartCode.Text = dt.Rows[i]["InnPartCode"].ToString();
                //TxtInnEnqDate.Text = dt.Rows[i]["InnEnquiryDate"].ToString();
                //TxtInnCustName.Text = dt.Rows[i]["InnCustomerName"].ToString();
                //TxtInnPartName.Text = dt.Rows[i]["InnPartName"].ToString();
                //TxtInnEnqDate.Text = dt.Rows[i]["InnEnquiryDate"].ToString();
                //GrdCustEnq.Rows.Clear();

                //GrdCustEnq.RowCount = 1;

                TxtInnEnq.Text = TxtAEnquiryNo.Text;
                TxtInnCustCode.Text = TxtCustomerCode.Text;
                TxtInnPartCode.Text = TxtPartNo.Text;
                TxtInnEnqDate.Text = TxtEnqDt.Text;
                TxtInnCustName.Text = TxtCustomerName.Text;
                TxtInnPartName.Text = TxtPartName.Text;
                //GrdCustEnq.Rows.Clear();
                //GrdCustEnq.RowCount = 1;

                //}
                //}
            }
            if (BtnSubmit.Text == "&Update")
            {
                if (BtnUpload.Text == "&AttachedUpload")
                {
                  //  GrdCustEnq.RowCount = 1;
                }
                else
                {
                    DisplayEnquiryFeasibility();
                }
            }


        }



        private void DisplayEnquiryUpload()
        {


            //DataRow DRow1 = null;
            //DtData1.Columns.Add(new DataColumn("InnEnquiryNo", typeof(String)));
            //DtData1.Columns.Add(new DataColumn("InnEnquiryDate", typeof(String)));
            //DtData1.Columns.Add(new DataColumn("InnCustomerCode", typeof(String)));
            //DtData1.Columns.Add(new DataColumn("InnCustomerName", typeof(String)));
            //DtData1.Columns.Add(new DataColumn("InnPartCode", typeof(String)));
            //DtData1.Columns.Add(new DataColumn("InnPartName", typeof(String)));
            //DtData1.Columns.Add(new DataColumn("DocNo", typeof(String)));
            //DtData1.Columns.Add(new DataColumn("DocName", typeof(String)));
            //DtData1.Columns.Add(new DataColumn("DocUpload", typeof(String)));

            for (int i = 0; i < GrdCustEnq.RowCount - 1; i++)
            {
                DRow7 = DtData7.NewRow();
                //int CurrentRow = GrdCustEnq.RowCount;
                DRow7["InnEnquiryNo"] = TxtInnEnq.Text;
                DRow7["InnEnquiryDate"] = TxtInnEnqDate.Text;
                DRow7["InnCustomerCode"] = TxtInnCustCode.Text;
                DRow7["InnCustomerName"] = TxtInnCustName.Text;
                DRow7["InnPartCode"] = TxtInnPartCode.Text;
                DRow7["InnPartName"] = TxtInnPartName.Text;

                DRow7["DocNo"] = Convert.ToString(GrdCustEnq.Rows[i].Cells[0].Value);
                DRow7["DocName"] = Convert.ToString(GrdCustEnq.Rows[i].Cells[1].Value);
                if (Convert.ToString(GrdCustEnq.Rows[i].Cells[4].Value) != "")
                {
                    String Path = Convert.ToString(GrdCustEnq.Rows[i].Cells[4].Value);
                    string item = Convert.ToString(GrdCustEnq.Rows[i].Cells[1].Value);
                    FileCopy1(Path, item);
                    //  DRow["DrawingNoPath"] = Convert.ToString(flowgrid.Rows[i].Cells[18].Value);
                    DRow7["DocUpload"] = Convert.ToString(UplodeFile);
                }
                //DRow7["DocUpload"] = Convert.ToString(GrdCustEnq.Rows[i].Cells[4].Value);

                DtData7.Rows.Add(DRow7);
                DtAllocate7 = DtData7;
            }

            SW.SWRowHeaderNo(GrdCustEnq);
        }

        private void GrdCustEnq_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            if (GrdCustEnq.CurrentCell.ColumnIndex == 2)
            {

                if (Convert.ToString(GrdCustEnq.CurrentRow.Cells[0].Value) != "")
                {
                    DialogResult result = openFileDialog1.ShowDialog(); // Show the dialog.
                    if (result == DialogResult.OK) // Test result.
                    {
                        string file = openFileDialog1.FileName;
                        String filename = DialogResult.ToString();
                        GrdCustEnq.CurrentRow.Cells[4].Value = file;
                        FileExtension = Path.GetExtension(Convert.ToString(GrdCustEnq.CurrentRow.Cells[4].Value));


                    }
                }
            }


            else if (GrdCustEnq.CurrentCell.ColumnIndex == 3)
            {

                if (Convert.ToString(GrdCustEnq.CurrentRow.Cells[0].Value) != "")
                {
                    //if (BtnSubmit.Text == "&Update")
                    //{
                    if (Convert.ToString(GrdCustEnq.CurrentRow.Cells[4].Value) != "")
                    {
                        System.Diagnostics.Process.Start(Convert.ToString(GrdCustEnq.CurrentRow.Cells[4].Value));
                    }
                    //   }
                }

            }
        }

        private void GrdCustEnq_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdCustEnq, 0, 13);
                }
                if (e.KeyCode == Keys.F2)
                {

                    SW.STRowDelete(GrdCustEnq);
                }
                if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdCustEnq.Rows.Insert(GrdCustEnq.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GrdCustEnq);
                SW.CopyAndPaste(GrdCustEnq, e);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }


        }

        /*private void FileCopy1(string filepath, string Item)
        {
            try
            {



                if (Convert.ToString(filepath) != "")
                {
                    string Loc = TxtLocationCode.Text;
                    string PartNo = TxtPartNo.Text;
                    string Part = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", TxtInnPartCode.Text);
                    string com = TxtAEnquiryNo.Text;
                    string sp = filepath;
                    string[] sps;
                    sps = sp.Split(".".ToCharArray());
                    String EnquiryNo = TxtAEnquiryNo.Text.Substring(sps[0].Length - 8, 5);


                    string fileName = Loc + TxtAEnquiryNo.Text.Substring(sps[0].Length - 8, 5) + Convert.ToString(Convert.ToString(Item)) + PartNo + Part;
                    //       +FileExtension;
                    string sourcePath = filepath;
                    string targetPath = System.IO.Path.GetDirectoryName(System.Reflection.Assembly.GetExecutingAssembly().Location) + "\\CustEnqDrawingNo";

                    string sourceFile = System.IO.Path.Combine(sourcePath);
                    UplodeFile = System.IO.Path.Combine(sourcePath);
                    string destFile = System.IO.Path.Combine(targetPath, fileName + "." + sps.Last());

                    if (!System.IO.Directory.Exists(targetPath))
                    {
                        System.IO.Directory.CreateDirectory(targetPath);
                    }
                    UplodeFile = destFile;
                    // flowgrid.Rows[i].Cells[18].Value = UplodeFile;
                    string ExsitFile = System.IO.Path.GetDirectoryName(System.Reflection.Assembly.GetExecutingAssembly().Location) + "\\CustEnqDrawingNo\\" + fileName + "." + sps.Last();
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
            catch (System.IO.IOException e)
            {
                Console.WriteLine(e.Message);
                return;
            }
        }*/

        private void FileCopy1(string filepath, string Item)
        {
            try
            {
                if (!string.IsNullOrWhiteSpace(filepath))
                {
                    string Loc = TxtLocationCode.Text;
                    string PartNo = TxtPartNo.Text;
                    string Part = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", TxtInnPartCode.Text);
                    string com = TxtAEnquiryNo.Text;
                    string sp = filepath;
                    string[] sps = sp.Split(".".ToCharArray());

                    // Defensive: check if TxtAEnquiryNo.Text is long enough before substring
                    string EnquiryNo = "";
                    if (TxtAEnquiryNo.Text.Length >= 13) // Adjust this if your logic needs a different check
                    {
                        EnquiryNo = TxtAEnquiryNo.Text.Substring(TxtAEnquiryNo.Text.Length - 8, 5);
                    }
                    else
                    {
                        Console.WriteLine("TxtAEnquiryNo.Text is too short for substring operation.");
                        return;
                    }

                    string fileName = Loc + EnquiryNo + Convert.ToString(Item) + PartNo + Part;

                    string sourcePath = filepath;
                    string targetPath = System.IO.Path.GetDirectoryName(System.Reflection.Assembly.GetExecutingAssembly().Location) + "\\CustEnqDrawingNo";

                    string sourceFile = System.IO.Path.Combine(sourcePath);
                    UplodeFile = System.IO.Path.Combine(sourcePath);

                    string fileExtension = sps.Length > 1 ? sps.Last() : "dat"; // default to "dat" if no extension
                    string destFile = System.IO.Path.Combine(targetPath, fileName + "." + fileExtension);

                    if (!System.IO.Directory.Exists(targetPath))
                    {
                        System.IO.Directory.CreateDirectory(targetPath);
                    }

                    UplodeFile = destFile;

                    string ExsitFile = System.IO.Path.Combine(targetPath, fileName + "." + fileExtension);
                    string File = Path.GetFileName(ExsitFile);

                    if (File == fileName + "." + fileExtension)
                    {
                        try
                        {
                            System.IO.File.Delete(ExsitFile);
                        }
                        catch (IOException iox)
                        {
                            Console.WriteLine("Error deleting existing file: " + iox.Message);
                        }
                    }

                    System.IO.File.Copy(sourceFile, destFile, true);
                }
            }
            catch (System.IO.IOException e)
            {
                Console.WriteLine("File operation failed: " + e.Message);
                return;
            }
        }


        private void GrdCustEnq_Leave(object sender, EventArgs e)
        {

        }

        private void GrdCustEnq_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            //if (StrAction == "AttachedUpload")
            //{
            DataTable dt = BL.selectNPDFeasibility("FR", "", Convert.ToString(GrdCustEnq.CurrentRow.Cells[0].Value), "", "");

            if (dt.Rows.Count > 0)
            {
                if (Convert.ToInt32(dt.Rows[0]["Count"]) > 0)
                {
                    MessageBox.Show("Already Exists", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }
            }
            //}


        }

        private void button4_Click(object sender, EventArgs e)
        {
            InnerDataDel(DtData7);
            if (BtnUpload.Text == "&AttachedUpload")
            {
                if (BtnSubmit.Text == "&Submit" || BtnSubmit.Text == "&Update")
                {
                    DisplayEnquiryUpload();
                }
                else if (BtnSubmit.Text == "&Update")
                {
                    DisplayEnquiryFeasibility();
                }
            }
            TbCtrlAPQP.Visible = true;
            groupBox1.Visible = true;
            groupBox2.Visible = false;
        }

        private void button3_Click(object sender, EventArgs e)
        {
            TbCtrlAPQP.Visible = true;
            groupBox1.Visible = true;
            groupBox2.Visible = false;
           // GrdCustEnq.Rows.Clear();
        }

        private void GrdFeasibilityRev_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            if (GrdFeasibilityRev.CurrentCell.ColumnIndex == 2)
            {

                if (Convert.ToString(GrdFeasibilityRev.CurrentRow.Cells[0].Value) != "")
                {
                    DialogResult result = openFileDialog1.ShowDialog(); // Show the dialog.
                    if (result == DialogResult.OK) // Test result.
                    {
                        string file = openFileDialog1.FileName;
                        String filename = DialogResult.ToString();
                        GrdFeasibilityRev.CurrentRow.Cells[4].Value = file;
                        FileExtension = Path.GetExtension(Convert.ToString(GrdFeasibilityRev.CurrentRow.Cells[4].Value));


                    }
                }
            }


            else if (GrdFeasibilityRev.CurrentCell.ColumnIndex == 3)
            {

                if (Convert.ToString(GrdFeasibilityRev.CurrentRow.Cells[0].Value) != "")
                {
                    //if (BtnSubmit.Text == "&Update")
                    //{
                    if (Convert.ToString(GrdFeasibilityRev.CurrentRow.Cells[4].Value) != "")
                    {
                        System.Diagnostics.Process.Start(Convert.ToString(GrdFeasibilityRev.CurrentRow.Cells[4].Value));
                    }
                    //   }
                }

            }
        }

        private void GrdFeasibilityRev_KeyDown(object sender, KeyEventArgs e)
        {

            try
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdFeasibilityRev, 0, 13);
                }
                if (e.KeyCode == Keys.F2)
                {

                    SW.STRowDelete(GrdFeasibilityRev);
                }
                if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdCustEnq.Rows.Insert(GrdFeasibilityRev.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GrdFeasibilityRev);
                SW.CopyAndPaste(GrdFeasibilityRev, e);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdEquipReq_KeyDown_1(object sender, KeyEventArgs e)
        {
            //int selectedRow = GrdEquipReq.Row;

            //if (e.KeyCode == Keys.Enter)
            //{
            //    e.SuppressKeyPress = true;
            //}
            //if (e.KeyCode == Keys.F1)
            //{
            //    if (GrdEquipReq.ColSel == 1)
            //    {
            //        //SWOT_MFG.FeasibilityRevPOP RevPop = new SWOT_MFG.FeasibilityRevPOP(DtData8);
            //        //RevPop.Show(this);
            //        Callsearch("Equipment");
            //        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FeasibilityReviewRep");
            //        FrmV.Show(this);
            //    }

            //}
            if (e.KeyCode == Keys.F2)
            {
                if (GrdEquipReq.Rows.Count > 1)
                {
                    SW.C1RowDelete(GrdEquipReq);
                    SW.SWRowHeaderNocomp(GrdEquipReq);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                e.SuppressKeyPress = true;
                SW.C1RowInsert(GrdEquipReq);
                SW.SWRowHeaderNocomp(GrdEquipReq);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(GrdEquipReq, GrdEquipReq.Cols.Count, 13);
                SW.SWRowHeaderNocomp(GrdEquipReq);
            }
        }



        private void GrdItemsReq_Leave(object sender, EventArgs e)
        {
            //DataTable GrdData = GrdItemsReq.DataSource as DataTable;

            //DtData8.Rows.Clear();




            //for (int i = 0; i < GrdItemsReq.Rows.Count - 1; i++)
            //{
            //    if (Convert.ToString(GrdItemsReq[i + 1, 3]) == "BoughtOut")
            //    {
            //        DRow = DtData.NewRow();
            //        DRow["Description"] = Convert.ToString(GrdItemsReq[i + 1, 1]);
            //        DRow["Requirement"] = Convert.ToString(GrdItemsReq[i + 1, 2]);

            //        DtData.Rows.Add(DRow);
            //        DtAllocate = DtData;
            //    }
            //}

        }

        private void GrdItemSourcing_Click(object sender, EventArgs e)
        {

        }

        private void GrdItemSourcing_DoubleClick(object sender, EventArgs e)
        {
            //int selectedRow = GrdItemSourcing.Row;
            //int CurrentRow = FlexGrdAAPQP.Row;

            if (GrdItemSourcing.ColSel == 1)
            {

                Callsearch("FR");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmNPDFeasibility");
                FrmV.Show(this);
                //FeasibilityRevPOP RevPop = new FeasibilityRevPOP(DtData8);
                // RevPop.Show(this);
            }
        }

        private void tabControl1_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (tabControl1.SelectedTab.Text == "Item Sourcing" || tabControl1.SelectedTab.Text == "Machinery / Equipment Requirement")
            {
                String com = TxtLocationCode.Text + TxtEntryNo.Text + '/' + TxtAccYear.Text;
                DtData.Rows.Clear();
                for (int i = 0; i < GrdItemsReq.Rows.Count - 1; i++)
                {
                    //DtData.Rows.Clear();
                    DRow = DtData.NewRow();
                    DRow["EntryNo"] = Convert.ToString(com);
                    DRow["Description"] = Convert.ToString(GrdItemsReq[i + 1, 1]);
                    DRow["Requirement"] = Convert.ToString(GrdItemsReq[i + 1, 2]);
                    DRow["Availability"] = Convert.ToString(GrdItemsReq[i + 1, 3]);
                    DRow["Remarks"] = Convert.ToString(GrdItemsReq[i + 1, 4]);
                    DRow["SINo"] = Convert.ToInt32(i + 1);
                    DtData.Rows.Add(DRow);
                    TxtPreparedBy.Text = MdlAuto.StrUserName;
                    //DtData.Rows.Clear();
                }

                DataTable dt = BL.selectNPDFeasibility("FR", DtData, DtData2);

            }


              //else if (tabControl1.SelectedTab.Text == "Machinery / Equipment Requirement")
            //{
            //    String com = TxtLocationCode.Text + TxtEntryNo.Text + '/' + TxtAccYear.Text;
            //    for (int i = 0; i < GrdItemsReq.Rows.Count - 1; i++)
            //    {
            //        DRow = DtData.NewRow();
            //        DRow["EntryNo"] = Convert.ToString(com);
            //        DRow["Description"] = Convert.ToString(GrdItemsReq[i + 1, 1]);
            //        DRow["Requirement"] = Convert.ToString(GrdItemsReq[i + 1, 2]);
            //        DRow["Availability"] = Convert.ToString(GrdItemsReq[i + 1, 3]);
            //        DRow["Remarks"] = Convert.ToString(GrdItemsReq[i + 1, 4]);
            //        DRow["SINo"] = Convert.ToInt32(i + 1);
            //        DtData.Rows.Add(DRow);
            //    }

              //    DataTable dt = BL.selectNPDFR("FR", DtData);

              //}

            else if (tabControl1.SelectedTab.Text == "OutSourcing Process" || tabControl1.SelectedTab.Text == "Mould / Dies Requirement" || tabControl1.SelectedTab.Text == "Production Capacity" || tabControl1.SelectedTab.Text == "TestEquipment / Instrument Required")
            {
                String com = TxtLocationCode.Text + TxtEntryNo.Text + '/' + TxtAccYear.Text;
                DtData2.Rows.Clear();
                for (int i = 0; i < GrdEquipReq.Rows.Count - 1; i++)
                {
                    //DtData2.Rows.Clear();
                    DRow2 = DtData2.NewRow();
                    DRow2["EntryNo"] = Convert.ToString(com);
                    DRow2["ProcessesIdentified"] = Convert.ToString(GrdEquipReq[i + 1, 1]);
                    DRow2["EquipmentReq"] = Convert.ToString(GrdEquipReq[i + 1, 2]);
                    DRow2["Available"] = Convert.ToString(GrdEquipReq[i + 1, 3]);
                    DRow2["Remarks"] = Convert.ToString(GrdEquipReq[i + 1, 5]);
                    DRow2["SINo"] = Convert.ToInt32(i + 1);
                    DtData2.Rows.Add(DRow2);
                    //DtData2.Rows.Clear();

                }

                DataTable dt = BL.selectNPDFeasibility("Machinery", DtData, DtData2);

            }
       

        }

        
           

        private void GrdEquipReq_DoubleClick(object sender, EventArgs e)
        {
            //if (GrdEquipReq.ColSel == 1)
            //{
            //    //SWOT_MFG.FeasibilityRevPOP RevPop = new SWOT_MFG.FeasibilityRevPOP(DtData8);
            //    //RevPop.Show(this);
            //    Callsearch("Equipment");
            //    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FeasibilityReviewRep");
            //    FrmV.Show(this);
            //}
        }

        private void GrdOutSourcing_DoubleClick(object sender, EventArgs e)
        {
            if (GrdOutSourcing.ColSel == 1)
            {
                //SWOT_MFG.FeasibilityRevPOP RevPop = new SWOT_MFG.FeasibilityRevPOP(DtData8);
                //RevPop.Show(this);
                Callsearch("Machinery");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmNPDFeasibility");
                FrmV.Show(this);
            }
        }

        private void GrdDiesReq_DoubleClick(object sender, EventArgs e)
        {
            //if (GrdDiesReq.ColSel == 1)
            //{
            //    //SWOT_MFG.FeasibilityRevPOP RevPop = new SWOT_MFG.FeasibilityRevPOP(DtData8);
            //    //RevPop.Show(this);
            //    Callsearch("Mould");
            //    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FeasibilityReviewRep");
            //    FrmV.Show(this);
            //}
        }

        private void GrdProdCapacity_DoubleClick(object sender, EventArgs e)
        {
            if (GrdProdCapacity.ColSel == 1)
            {
                //SWOT_MFG.FeasibilityRevPOP RevPop = new SWOT_MFG.FeasibilityRevPOP(DtData8);
                //RevPop.Show(this);
                Callsearch("ProductionCapacity");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmNPDFeasibility");
                FrmV.Show(this);
            }

            if (GrdProdCapacity.ColSel == 2)
            {
                //SWOT_MFG.FeasibilityRevPOP RevPop = new SWOT_MFG.FeasibilityRevPOP(DtData8);
                //RevPop.Show(this);
                Callsearch("MachineDesc");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmNPDFeasibility");
                FrmV.Show(this);
            }

        }

        private void GrdInstReq_DoubleClick(object sender, EventArgs e)
        {
            //if (GrdInstReq.ColSel == 1)
            //{
            //    //SWOT_MFG.FeasibilityRevPOP RevPop = new SWOT_MFG.FeasibilityRevPOP(DtData8);
            //    //RevPop.Show(this);
            //    Callsearch("TestReq");
            //    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FeasibilityReviewRep");
            //    FrmV.Show(this);
            //}
        }

        private void CmbProduction_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtELocation_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("EditLocation");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmNPDFeasibility");
                    FrmV.Show(this);

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtELocation_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    Callsearch("EditLocation");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmNPDFeasibility");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtELocation_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("EditLocation");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmNPDFeasibility");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtEPartNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                Callsearch("EditPartNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmNPDFeasibility");
                FrmV.Show(this);


            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEPartNo_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("EditPartNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmNPDFeasibility");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtEPartNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    Callsearch("EditPartNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmNPDFeasibility");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtECustomerCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                Callsearch("EditCustomer");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmNPDFeasibility");
                FrmV.Show(this);


            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtECustomerCode_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("EditCustomer");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmNPDFeasibility");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtECustomerCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    Callsearch("EditCustomer");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmNPDFeasibility");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtApprovedBy_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("ApprovedBy");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmNPDFeasibility");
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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmNPDFeasibility");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtEnqDt_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtEnqDt);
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
                MessageBox.Show(ex.Message.ToString());
            }


        }

        private void TxtApprovedBy_KeyPress(object sender, KeyPressEventArgs e)
        {

            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("ApprovedBy");
                    FrmView fv = new FrmView(this, "FrmNPDFeasibility");
                    fv.Show(this);
                }
                e.Handled = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtOrder_Validated(object sender, EventArgs e)
        {
       
            string QtyCheck = SW.SWGet_Name("Quantity", "Tbl_EnquiryDt", "PartNo", TxtPartNo.Text);

            double Qty = Convert.ToDouble(QtyCheck);

            if (Convert.ToDouble(TxtOrder.Text) >= Qty)
            {
                MessageBox.Show("Order Qty should not be greater than CustEnquiry Qty.",
                                SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                TxtOrder.Focus();
                return;
            }
        }

        private void GrdItemsReq_DoubleClick(object sender, EventArgs e)
        {

            if (GrdItemsReq.ColSel == 1)
            {
                Callsearch("CustomerPartNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmNPDFeasibility");
                FrmV.Show(this);
              
            }
        }
    }
}
       
        



    
        

    