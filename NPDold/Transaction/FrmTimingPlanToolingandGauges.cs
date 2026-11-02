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
    public partial class FrmTimingPlanToolingandGauges : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult, StrTmpInc, ErrorResult;
        int IncNo;
        int _intIncNo;
        DataTable dt = new DataTable();
        DataSet dt1 = new DataSet();
        SqlConnection con;
        SqlCommand cmd;
        SqlDataReader TheReader;
        String FilePath = "";
        //int _intIncNo;
        
        String TmpInc;

        public FrmTimingPlanToolingandGauges()
        {
            InitializeComponent();
            TxtPreparedBy.Text = MdlAuto.StrUserName;
        }
        private void GrdFill()
        {
            //GrdFailMode.Clear();
            FlxMouldSupp.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.Free;
            FlxMouldSupp.Rows[1].AllowMerging = true;
            FlxMouldSupp.Rows[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FlxMouldSupp.Rows[2].AllowMerging = true;
            FlxMouldSupp.Rows[2].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

             

            FlxMouldSupp.Rows[15].AllowMerging = true;
            FlxMouldSupp.Rows[15].StyleNew.TextAlign = TextAlignEnum.LeftCenter;

            FlxMouldSupp.Rows[3].AllowMerging = true;
            FlxMouldSupp.Rows[3].StyleNew.TextAlign = TextAlignEnum.LeftCenter;

            FlxMouldSupp.Rows[4].AllowMerging = true;
            FlxMouldSupp.Rows[4].StyleNew.TextAlign = TextAlignEnum.LeftCenter;

            FlxMouldSupp.Rows[5].AllowMerging = true;
            FlxMouldSupp.Rows[5].StyleNew.TextAlign = TextAlignEnum.LeftCenter;

            FlxMouldSupp.Rows[6].AllowMerging = true;
            FlxMouldSupp.Rows[6].StyleNew.TextAlign = TextAlignEnum.LeftCenter;

            FlxMouldSupp.Rows[24].AllowMerging = true;
            FlxMouldSupp.Rows[24].StyleNew.TextAlign = TextAlignEnum.LeftCenter;


            FlxMouldSupp.Rows[9].AllowMerging = true;
            FlxMouldSupp.Rows[9].StyleNew.TextAlign = TextAlignEnum.LeftCenter;


            FlxMouldSupp.Rows[10].AllowMerging = true;
            FlxMouldSupp.Rows[10].StyleNew.TextAlign = TextAlignEnum.LeftCenter;


            FlxMouldSupp.Rows[11].AllowMerging = true;
            FlxMouldSupp.Rows[11].StyleNew.TextAlign = TextAlignEnum.LeftCenter;


            FlxMouldSupp.Rows[13].AllowMerging = true;
            FlxMouldSupp.Rows[13].StyleNew.TextAlign = TextAlignEnum.LeftCenter;
            FlxMouldSupp.Rows[14].AllowMerging = true;
            FlxMouldSupp.Rows[14].StyleNew.TextAlign = TextAlignEnum.LeftCenter;
            FlxMouldSupp.Rows[15].AllowMerging = true;
            FlxMouldSupp.Rows[15].StyleNew.TextAlign = TextAlignEnum.LeftCenter;


            //FlxMouldSupp.Rows[33].AllowMerging = true;
            //FlxMouldSupp.Rows[33].StyleNew.TextAlign = TextAlignEnum.LeftCenter;
            //FlxMouldSupp.Rows[34].AllowMerging = true;
            //FlxMouldSupp.Rows[34].StyleNew.TextAlign = TextAlignEnum.LeftCenter;
            //FlxMouldSupp.Rows[35].AllowMerging = true;
            //FlxMouldSupp.Rows[35].StyleNew.TextAlign = TextAlignEnum.LeftCenter;
            //FlxMouldSupp.Rows[36].AllowMerging = true;
            //FlxMouldSupp.Rows[36].StyleNew.TextAlign = TextAlignEnum.LeftCenter;



           
            FlxMouldSupp[2, 1] = "Mould/Mandrel,Supplier";
            FlxMouldSupp[2, 2] = "Mould/Mandrel,Supplier";


            FlxMouldSupp[15, 1] = "";
            FlxMouldSupp[15, 2] = "";
            FlxMouldSupp[15, 4] = "";
            FlxMouldSupp[15, 5] = "";
            FlxMouldSupp[15, 6] = "";
            FlxMouldSupp[15, 7] = "";
            FlxMouldSupp[15, 8] = "";
            FlxMouldSupp[15, 9] = "";
            FlxMouldSupp[15, 10] = "";
            FlxMouldSupp[15, 11] = "";
            FlxMouldSupp[15, 12] = "";
            FlxMouldSupp[15, 13] = "";
            FlxMouldSupp[15, 14] = "";
            FlxMouldSupp[15, 15] = "";

            //FlxMouldSupp[15, 1] = "Gauge/Equipment,Supplier";
            //FlxMouldSupp[15, 2] = "Gauge/Equipment,Supplier";
            //FlxMouldSupp[15, 3] = "Gauge/Equipment,Supplier";
            //FlxMouldSupp[15, 4] = "Gauge/Equipment,Supplier";
            //FlxMouldSupp[15, 5] = "Gauge/Equipment,Supplier";
            //FlxMouldSupp[15, 6] = "Gauge/Equipment,Supplier";
            //FlxMouldSupp[15, 7] = "Gauge/Equipment,Supplier";
            //FlxMouldSupp[15, 8] = "Gauge/Equipment,Supplier";
            //FlxMouldSupp[15, 9] = "Gauge/Equipment,Supplier";
            //FlxMouldSupp[15, 10] = "Gauge/Equipment,Supplier";
            //FlxMouldSupp[15, 11] = "Gauge/Equipment,Supplier";
            //FlxMouldSupp[15, 12] = "Gauge/Equipment,Supplier";
            //FlxMouldSupp[15, 13] = "Gauge/Equipment,Supplier";
            //FlxMouldSupp[15, 14] = "Gauge/Equipment,Supplier";
            //FlxMouldSupp[15, 15] = "Gauge/Equipment,Supplier";

            FlxMouldSupp[24, 1] = "";
            FlxMouldSupp[24, 2] = "";
            FlxMouldSupp[24, 3] = "";
            FlxMouldSupp[24, 4] = "";
            FlxMouldSupp[24, 5] = "";
            FlxMouldSupp[24, 6] = "";
            FlxMouldSupp[24, 7] = "";
            FlxMouldSupp[24, 8] = "";
            FlxMouldSupp[24, 9] = "";
            FlxMouldSupp[24, 10] = "";
            FlxMouldSupp[24, 11] = "";
            FlxMouldSupp[24, 12] = "";
            FlxMouldSupp[24, 13] = "";
            FlxMouldSupp[24, 14] = "";
            FlxMouldSupp[24, 15] = "";



            //FlxMouldSupp[24, 1] = "Fixture Supplier";
            //FlxMouldSupp[24, 2] = "Fixture Supplier";
            //FlxMouldSupp[24, 3] = "Fixture Supplier";
            //FlxMouldSupp[24, 4] = "Fixture Supplier";
            //FlxMouldSupp[24, 5] = "Fixture Supplier";
            //FlxMouldSupp[24, 6] = "Fixture Supplier";
            //FlxMouldSupp[24, 7] = "Fixture Supplier";
            //FlxMouldSupp[24, 8] = "Fixture Supplier";
            //FlxMouldSupp[24, 9] = "Fixture Supplier";
            //FlxMouldSupp[24, 10] = "Fixture Supplier";
            //FlxMouldSupp[24, 11] = "Fixture Supplier";
            //FlxMouldSupp[24, 12] = "Fixture Supplier";
            //FlxMouldSupp[24, 13] = "Fixture Supplier";
            //FlxMouldSupp[24, 14] = "Fixture Supplier";
            //FlxMouldSupp[24, 15] = "Fixture Supplier";


            //FlxMouldSupp[33, 1] = "Sign";
            //FlxMouldSupp[33, 2] = "Sign";
            //FlxMouldSupp[33, 3] = "Sign";
            //FlxMouldSupp[33, 4] = "Sign";
            //FlxMouldSupp[33, 5] = "Sign";
            //FlxMouldSupp[33, 6] = "Sign";
            //FlxMouldSupp[33, 7] = "Sign";
            //FlxMouldSupp[33, 8] = "Sign";
            //FlxMouldSupp[33, 9] = "Sign";
            //FlxMouldSupp[33, 10] = "Sign";
            //FlxMouldSupp[33, 11] = "Sign";
            //FlxMouldSupp[33, 12] = "Sign";
            //FlxMouldSupp[33, 13] = "Sign";
            //FlxMouldSupp[33, 14] = "Sign";
            //FlxMouldSupp[33, 15] = "Sign";

            //FlxMouldSupp[34, 1] = "Prepared By";
            //FlxMouldSupp[34, 2] = "Prepared By";
            //FlxMouldSupp[34, 3] = "Prepared By";
            //FlxMouldSupp[34, 4] = "Prepared By";
            //FlxMouldSupp[34, 5] = "Prepared By";
            //FlxMouldSupp[34, 6] = "Prepared By";
            //FlxMouldSupp[34, 7] = "Prepared By";
            //FlxMouldSupp[34, 8] = "Prepared By";

            //FlxMouldSupp[34, 9] = "Approved By";
            //FlxMouldSupp[34, 10] = "Approved By";
            //FlxMouldSupp[34, 11] = "Approved By";
            //FlxMouldSupp[34, 12] = "Approved By";
            //FlxMouldSupp[34, 13] = "Approved By";
            //FlxMouldSupp[34, 14] = "Approved By";
            //FlxMouldSupp[34, 15] = "Approved By";


            //FlxMouldSupp[35, 1] = "Signature";
            //FlxMouldSupp[35, 2] = "Signature";
            //FlxMouldSupp[35, 3] = "Signature";
            //FlxMouldSupp[35, 4] = "Signature";
            //FlxMouldSupp[35, 5] = "Signature";
            //FlxMouldSupp[35, 6] = "Signature";
            //FlxMouldSupp[35, 7] = "Signature";
            //FlxMouldSupp[35, 8] = "Signature";
            ////FlxMouldSupp[35, 9] = "Signature";

            //FlxMouldSupp[35, 10] = "Signature";
            //FlxMouldSupp[35, 11] = "Signature";
            //FlxMouldSupp[35, 12] = "Signature";
            //FlxMouldSupp[35, 13] = "Signature";
            //FlxMouldSupp[35, 14] = "Signature";
            //FlxMouldSupp[35, 15] = "Signature";

            //FlxMouldSupp[3, 15] = "Review";
            //FlxMouldSupp[4, 15] = "Review";
            //FlxMouldSupp[5, 15] = "Review";
            //FlxMouldSupp[6, 15] = "Review";
            //FlxMouldSupp[7, 15] = "Review";
            //FlxMouldSupp[8, 15] = "Review";
            //FlxMouldSupp[9, 15] = "Review";
            //FlxMouldSupp[10, 15] = "Review";
            //FlxMouldSupp[11, 15] = "Review";
            //FlxMouldSupp[12, 15] = "Review";
            //FlxMouldSupp[13, 15] = "Review";
            //FlxMouldSupp[14, 15] = "Review";


            //FlxMouldSupp[3, 14] = "Reason For Delay";
            //FlxMouldSupp[4, 14] = "Reason For Delay";
            //FlxMouldSupp[5, 14] = "Reason For Delay";
            //FlxMouldSupp[6, 14] = "Reason For Delay";
            //FlxMouldSupp[7, 14] = "Reason For Delay";
            //FlxMouldSupp[8, 14] = "Reason For Delay";
            //FlxMouldSupp[9, 14] = "Reason For Delay";
            //FlxMouldSupp[10, 14] = "Reason For Delay";
            //FlxMouldSupp[11, 14] = "Reason For Delay";
            //FlxMouldSupp[12, 14] = "Reason For Delay";
            //FlxMouldSupp[13, 14] = "Reason For Delay";
            //FlxMouldSupp[14, 14] = "Reason For Delay";




            //FlxMouldSupp[3, 0] = "1";
            //FlxMouldSupp[4, 0] = "1";
            FlxMouldSupp[3, 1] = "Mandrel PO release";
            FlxMouldSupp[4, 1] = "Mandrel PO release";

        


            FlxMouldSupp[5, 1] = "Mandrel design & Concept approval";
            FlxMouldSupp[6, 1] = "Mandrel design & Concept approval";

       

            FlxMouldSupp[7, 1] = "Mandrel Receipt";
            FlxMouldSupp[8, 1] = "Mandrel Receipt";
            FlxMouldSupp[9, 1] = "Mandrel Inspection";
            FlxMouldSupp[10, 1] = "Mandrel Inspection";
            FlxMouldSupp[11, 1] = "Sample Production";
            FlxMouldSupp[12, 1] = "Sample Production";
            FlxMouldSupp[13, 1] = "Sample Despatch";
            FlxMouldSupp[14, 1] = "Sample Despatch";

            //FlxMouldSupp[3, 14] = "Review Dt:";
            //FlxMouldSupp[4, 14] = "Review Dt:";
            //FlxMouldSupp[5, 14] = "Review Dt:";
            //FlxMouldSupp[6, 14] = "Review Dt:";
            //FlxMouldSupp[7, 14] = "Review Dt:";
            //FlxMouldSupp[8, 14] = "Review Dt:";
            //FlxMouldSupp[9, 14] = "Review Dt:";
            //FlxMouldSupp[10, 14] = "Review Dt:";
            //FlxMouldSupp[11, 14] = "Review Dt:";
            //FlxMouldSupp[12, 14] = "Review Dt:";
            //FlxMouldSupp[13, 14] = "Review Dt:";
            //FlxMouldSupp[14, 14] = "Review Dt:";


            FlxMouldSupp[16, 1] = "Po Release";
            FlxMouldSupp[17, 1] = "Po Release";
            FlxMouldSupp[18, 1] = "Gauge/Equipment Receipt";
            FlxMouldSupp[19, 1] = "Gauge/Equipment Receipt";
            FlxMouldSupp[20, 1] = "Gauge/Equipment Calibration";
            FlxMouldSupp[21, 1] = "Gauge/Equipment Calibration";
            FlxMouldSupp[22, 1] = "";
            FlxMouldSupp[23, 1] = "";

            FlxMouldSupp[25, 1] = "Po Release";
            FlxMouldSupp[26, 1] = "Po Release";

            FlxMouldSupp[27, 1] = "Fixture Receipt";
            FlxMouldSupp[28, 1] = "Fixture Receipt";

            FlxMouldSupp[29, 1] = "Fixture Inspection";
            FlxMouldSupp[30, 1] = "Fixture Inspection";

            FlxMouldSupp[31, 1] = "Fixture";
            FlxMouldSupp[32, 1] = "Fixture";

          

            FlxMouldSupp.Cols[0].AllowMerging = true;
            FlxMouldSupp.Cols[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FlxMouldSupp.Cols[1].AllowMerging = true;
            FlxMouldSupp.Cols[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FlxMouldSupp.Cols[2].AllowMerging = true;
            FlxMouldSupp.Cols[2].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
         
            FlxMouldSupp.Cols[3].AllowMerging = true;


            FlxMouldSupp.Cols[4].AllowMerging = true;
            FlxMouldSupp.Cols[4].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

            //FlxMouldSupp.Cols[5].AllowMerging = true;
            //FlxMouldSupp.Cols[5].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

            //FlxMouldSupp.Cols[6].AllowMerging = true;
            //FlxMouldSupp.Cols[6].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

            FlxMouldSupp.Cols[7].AllowMerging = true;
            FlxMouldSupp.Cols[7].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FlxMouldSupp.Cols[8].AllowMerging = true;
            FlxMouldSupp.Cols[8].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            //FlxMouldSupp.Cols[9].AllowMerging = true;
            //FlxMouldSupp.Cols[9].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            //FlxMouldSupp.Cols[10].AllowMerging = true;
            //FlxMouldSupp.Cols[10].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FlxMouldSupp.Cols[11].AllowMerging = true;
            FlxMouldSupp.Cols[11].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FlxMouldSupp.Cols[12].AllowMerging = true;
            FlxMouldSupp.Cols[12].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FlxMouldSupp.Cols[13].AllowMerging = true;
            FlxMouldSupp.Cols[13].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FlxMouldSupp.Cols[14].AllowMerging = true;
            FlxMouldSupp.Cols[14].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FlxMouldSupp.Cols[15].AllowMerging = true;
            FlxMouldSupp.Cols[15].StyleNew.TextAlign = TextAlignEnum.LeftTop;


  
            FlxMouldSupp[0, 0] = "SI.No";
            FlxMouldSupp[1, 0] = "SI.No";
            FlxMouldSupp[0, 1] = "Activity";
            FlxMouldSupp[1, 1] = "Activity";
            FlxMouldSupp[0, 2] = "Plan";
            FlxMouldSupp[1, 2] = "Plan";
            FlxMouldSupp[0, 3] = "Month";
            FlxMouldSupp[1, 3] = "Week";
            FlxMouldSupp[3, 2] = "Plan";
            FlxMouldSupp[4, 2] = "Actual";
            FlxMouldSupp[5, 2] = "Plan";
            FlxMouldSupp[6, 2] = "Actual";
            FlxMouldSupp[7, 2] = "Plan";
            FlxMouldSupp[8, 2] = "Actual";
            FlxMouldSupp[9, 2] = "Plan";
            FlxMouldSupp[10, 2] = "Actual";
            FlxMouldSupp[11, 2] = "Plan";
            FlxMouldSupp[12, 2] = "Actual";
            FlxMouldSupp[13, 2] = "Plan";
            FlxMouldSupp[14, 2] = "Actual";

            FlxMouldSupp[16, 2] = "Plan";
            FlxMouldSupp[17, 2] = "Actual";
            FlxMouldSupp[18, 2] = "Plan";
            FlxMouldSupp[19, 2] = "Actual";
            FlxMouldSupp[20, 2] = "Plan";
            FlxMouldSupp[21, 2] = "Actual";
            FlxMouldSupp[22, 2] = "Plan";
            FlxMouldSupp[23, 2] = "Actual";

            FlxMouldSupp[25, 2] = "Plan";
            FlxMouldSupp[26, 2] = "Actual";
            FlxMouldSupp[27, 2] = "Plan";
            FlxMouldSupp[28, 2] = "Actual";
            FlxMouldSupp[29, 2] = "Plan";
            FlxMouldSupp[30, 2] = "Actual";
            FlxMouldSupp[31, 2] = "Plan";
            FlxMouldSupp[32, 2] = "Actual";
            
            

            FlxMouldSupp[0, 3] = "Month";
            FlxMouldSupp[1, 3] = "Week";
            FlxMouldSupp[0, 7] = "Month";
            FlxMouldSupp[1, 7] = "Week";
             FlxMouldSupp[0, 11] = "Month";
            FlxMouldSupp[1, 11] = "Week";

            FlxMouldSupp[2, 3] = "I";
            FlxMouldSupp[2, 4] = "II";
            FlxMouldSupp[2, 5] = "III";
            FlxMouldSupp[2, 6] = "IV";

            FlxMouldSupp[2, 7] = "I";
            FlxMouldSupp[2, 8] = "II";
            FlxMouldSupp[2, 9] = "III";
            FlxMouldSupp[2, 10] = "IV";

            FlxMouldSupp[2, 11] = "I";
            FlxMouldSupp[2, 12] = "II";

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
                        SW.SWComSearch("select distinct b.ItemCode,a.ItemName,b.CustomerCode,c.CustomerName from Tbl_ItemHd a, Tbl_NpdPartMaster b, Tbl_CustomerHt c where a.ItemCode=b.ItemCode and b.CustomerCode=c.CustomerCode and b.ItemCode not in (Select distinct d.PartNo from  Tbl_TimingPlanningHd d where b.ItemCode=d.PartNo)", "Part", "b.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Asc", "b.CustomerCode", "Customer Code", "c.CustomerName", "Customer Name", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Entry":
                        SW.SWComSearch("select distinct EntryNo,EntryDate from [Tbl_TimingPlanningHd] ", "Entry", "EntryNo", "EntryDate", this, "", "Entry No", "Entry Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Customer":
                        SW.SWComSearch("select distinct CustomerName from Tbl_Customer", "Customer", "CustomerName", "", this, "", "Customer Name", "", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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
                        TxtCustCode.Text = FrmView.ListSubVar1;
                        TxtCustName.Text = FrmView.ListSubVar2;
                        break;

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
        private void FrmTimingPlanToolingandGauges_Load(object sender, EventArgs e)
        {
            try
            {
                GrdFill();
                SW.SWFormColor(this);
                //FillGrid();
                CodeGen();

        
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FlxMouldSupp[0, 0] = "SI.No";
                FlxMouldSupp[1, 0] = "SI.No";
                SW.SWRowHeaderNocomp1(FlxMouldSupp);

                TxtPreparedBy.Text = MdlAuto.StrUserName;
               
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayHeaderTable(String EntryNo, String FlagType)
        {
            DataSet DS = new DataSet();
            DS = BL.SelectToolPlan(EntryNo, "SelectHd");
            if (DS.Tables[0].Rows.Count > 0)
            {
                TxtEntryDate.Text = Convert.ToDateTime(DS.Tables[0].Rows[0]["EntryDate"]).ToString("dd/MM/yyyy");
                TxtPartNo.Text = DS.Tables[0].Rows[0]["PartNo"].ToString();
                TxtPartName.Text = DS.Tables[0].Rows[0]["PartName"].ToString();
                TxtPreparedBy.Text = DS.Tables[0].Rows[0]["PreparedBy"].ToString();
                TxtAccYear.Text = DS.Tables[0].Rows[0]["AccYear"].ToString();
                TxtLocationCode.Text = DS.Tables[0].Rows[0]["LocationCode"].ToString();
                TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                TxtPreparedBy.Text = DS.Tables[0].Rows[0]["PreparedBy"].ToString();
                TxtApprovedBy.Text = DS.Tables[0].Rows[0]["ApprovedBy"].ToString();
                TxtSignature.Text = DS.Tables[0].Rows[0]["Signature"].ToString();
                TxtCustCode.Text = DS.Tables[0].Rows[0]["CustCode"].ToString();
                TxtCustName.Text = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", DS.Tables[0].Rows[0]["CustCode"].ToString());
       

            }
        }
        public void DisplayDtTable(String EntryNo, String FlagType)
        {
            FlxMouldSupp.Rows.Count = 2;
            DataSet DS = new DataSet();
            DS = BL.SelectToolPlan(EntryNo, "SelectDt");
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {

                for (int i = 0; i < row; i++)
                {
                    FlxMouldSupp.Rows.Add();
                    FlxMouldSupp[i + 2, 1] = DS.Tables[0].Rows[i]["Activity"].ToString();
                    FlxMouldSupp[i + 2, 2] = DS.Tables[0].Rows[i]["Plan1"].ToString();
                    FlxMouldSupp[i + 2, 3] = DS.Tables[0].Rows[i]["Month1"].ToString();
                    FlxMouldSupp[i + 2, 4] = DS.Tables[0].Rows[i]["Month2"].ToString();
                    FlxMouldSupp[i + 2, 5] = DS.Tables[0].Rows[i]["Month3"].ToString();
                    FlxMouldSupp[i + 2, 6] = DS.Tables[0].Rows[i]["Month4"].ToString();
                    FlxMouldSupp[i + 2, 7] = DS.Tables[0].Rows[i]["Month5"].ToString();
                    FlxMouldSupp[i + 2, 8] = DS.Tables[0].Rows[i]["Month6"].ToString();
                    FlxMouldSupp[i + 2, 9] = DS.Tables[0].Rows[i]["Month7"].ToString();
                    FlxMouldSupp[i + 2, 10] = DS.Tables[0].Rows[i]["Month8"].ToString();
                    FlxMouldSupp[i + 2, 11] = DS.Tables[0].Rows[i]["Month9"].ToString();
                    FlxMouldSupp[i + 2, 12] = DS.Tables[0].Rows[i]["Month10"].ToString();
                    FlxMouldSupp[i + 2, 13] = DS.Tables[0].Rows[i]["Resp"].ToString();
                    FlxMouldSupp[i + 2, 14] = DS.Tables[0].Rows[i]["ReasonForDelay"].ToString();
                    FlxMouldSupp[i + 2, 15] = DS.Tables[0].Rows[i]["Resp"].ToString();
                    //FlxMouldSupp[i + 1, 17] = DS.Tables[0].Rows[i]["Review"].ToString();
                   
                    

                }
            }
            SW.SWRowHeaderNoComp1(FlxMouldSupp);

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
            String com = TxtLocationCode.Text + TxtEntryNo.Text + '/' + TxtAccYear.Text;
            DataRow DRow = null;

            DtData.Columns.Add(new DataColumn("EntryNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("Activity", typeof(String)));
            DtData.Columns.Add(new DataColumn("Plan1", typeof(String)));
            DtData.Columns.Add(new DataColumn("Month1", typeof(String)));
            DtData.Columns.Add(new DataColumn("Month2", typeof(String)));
            DtData.Columns.Add(new DataColumn("Month3", typeof(String)));
            DtData.Columns.Add(new DataColumn("Month4", typeof(String)));
            DtData.Columns.Add(new DataColumn("Month5", typeof(String)));
            DtData.Columns.Add(new DataColumn("Month6", typeof(String)));
            DtData.Columns.Add(new DataColumn("Month7", typeof(String)));
            DtData.Columns.Add(new DataColumn("Month8", typeof(String)));
            DtData.Columns.Add(new DataColumn("Month9", typeof(String)));
            DtData.Columns.Add(new DataColumn("Month10", typeof(String)));
            DtData.Columns.Add(new DataColumn("Resp", typeof(String)));
            DtData.Columns.Add(new DataColumn("ReasonForDelay", typeof(String)));
            DtData.Columns.Add(new DataColumn("Review", typeof(String)));


            for (int i = 2; i < FlxMouldSupp.Rows.Count - 2; i++)
            {
                DRow = DtData.NewRow();
                DRow["EntryNo"] = Convert.ToString(com);
                DRow["Activity"] = Convert.ToString(FlxMouldSupp[i + 1, 1]);
                DRow["Plan1"] = Convert.ToString(FlxMouldSupp[i + 1, 2]);
                DRow["Month1"] = Convert.ToString(FlxMouldSupp[i + 1, 3]);
                DRow["Month2"] = Convert.ToString(FlxMouldSupp[i + 1, 4]);
                DRow["Month3"] = Convert.ToString(FlxMouldSupp[i + 1, 5]);
                DRow["Month4"] = Convert.ToString(FlxMouldSupp[i + 1, 6]);
                DRow["Month5"] = Convert.ToString(FlxMouldSupp[i + 1, 7]);
                DRow["Month6"] = Convert.ToString(FlxMouldSupp[i + 1, 8]);
                DRow["Month7"] = Convert.ToString(FlxMouldSupp[i + 1, 8]);
                DRow["Month8"] = Convert.ToString(FlxMouldSupp[i + 1, 9]);
                DRow["Month9"] = Convert.ToString(FlxMouldSupp[i + 1, 10]);
                DRow["Month10"] = Convert.ToString(FlxMouldSupp[i + 1, 11]);
                DRow["Resp"] = Convert.ToString(FlxMouldSupp[i + 1, 13]);
                DRow["ReasonForDelay"] = Convert.ToString(FlxMouldSupp[i + 1, 14]);
                DRow["Review"] = Convert.ToString(FlxMouldSupp[i + 1, 15]);
             
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }

            DtInsert = BL.InsertTimingPlanTool(com.ToString(), TmpInc, TxtAccYear.Text, TxtEntryDate.Text, TxtPartNo.Text,TxtPartName.Text, DtAllocate,FlagType,
                TxtLocationCode.Text, SWOT_MFG.MdlAuto.StrUserName,TxtPreparedBy.Text,TxtApprovedBy.Text,TxtSignature.Text,TxtCustCode.Text);

                    
            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                DtData.Rows.Clear();
                //GrdFailMode.Rows.Count = 1;
                //GrdFailMode.Rows.Count = 2;
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                TxtLocationCode.Focus();
                FillGrid();
                CodeGen();
                FlxMouldSupp.Rows.Count = 1;
                FlxMouldSupp.Rows.Count = 2;
                TxtPreparedBy.Text = MdlAuto.StrUserName;
                //GrdFill();
                //GrdFailMode.Clear();

            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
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


        private void CodeGen()
        {
            if (BtnSubmit.Text == "&Submit")
            {
                _intIncNo = SW.SWGetMaxCode("Tbl_TimingPlanningHd", "IncNo", "LocationCode", "Accyear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
                TxtEntryNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo));
                TmpInc = Convert.ToString(String.Format("{0:D5}", _intIncNo));
                TxtEntryNo.Text = TmpInc.ToString();
                TxtEntryDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
            }
        }
        private void FillGrid()
        {
            GrdEditTool.Rows.Count = 1;
            DataSet DS = new DataSet();
            DS = BL.SelectToolPlan("", "EditFill");
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GrdEditTool.Rows.Add();
                    GrdEditTool[i + 1, 1] = DS.Tables[0].Rows[i]["EntryNo"].ToString();
                    GrdEditTool[i + 1, 2] = DS.Tables[0].Rows[i]["PartNo"].ToString();
                    GrdEditTool[i + 1, 3] = DS.Tables[0].Rows[i]["PartName"].ToString();
                }
            }
            SW.SWRowHeaderNoComp(GrdEditTool);
        }
       

      

        private void GrdEditPotential_MouseClick(object sender, MouseEventArgs e)
        {

            try
            {
                if (GrdEditTool.MouseRow > 0)
                {
                    int CurrentRow = GrdEditTool.Row;
                    if (CurrentRow >= 1)
                    {
                        if (Convert.ToString(GrdEditTool[CurrentRow, 1]) != "" || Convert.ToString(GrdEditTool[CurrentRow, 1]) != null)
                        {
                            if (GrdEditTool.ColSel == 5)
                            {
                                SW.SetFunctionalrights("Marketing", "Customer Schedule");
                                //  MonthlySchedule_Activated("", e);
                                StrAction = "Update";
                                BtnSubmit.Text = "&Update";
                                string sp = Convert.ToString(GrdEditTool[CurrentRow, 1]);
                                string[] sps;
                                sps = sp.Split("/".ToCharArray());
                                TxtEntryNo.Text = Convert.ToString(GrdEditTool[CurrentRow, 1]).Substring(sps[0].Length - 5, 5);
                                //TxtSchAcc.Text = sps[1];
                                DisplayHeaderTable(sp, "SelectHd");
                                DisplayDtTable(sp, "SelectDt");

                                TabTool.SelectedTab = Add;

                                SW.SWFormButtonStatus(this, "Update");

                                FlxMouldSupp.Col = 1;
                            }
                            else if (GrdEditTool.ColSel == 6)
                            {

                                StrAction = "Delete";
                                GrdEditTool.Col = 1;
                                string SchNo = Convert.ToString(GrdEditTool[CurrentRow, 1]);
                                    if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                    {
                                        String StrDeleteErrorResult;
                                        DataTable DeleteDtData = new DataTable();
                                        DeleteDtData = BL.DeleteProcessFMEA(Convert.ToString(GrdEditTool[CurrentRow, 1]), "Delete");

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
                                            FlxMouldSupp.Rows.Count = 1;
                                            SW.SWCntrlsClear(this);
                                            StrAction = "Save";
                                            SW.SWFormButtonStatus(this, "Save");
                                            FlxMouldSupp.Rows.Count = 2;
                                            int Row = FlxMouldSupp.Row;
                                          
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
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

       

        private void TxtSEntryNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Entry");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TimingPlanTool");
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
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    TxtLocationCode.ReadOnly = true;
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("Entry");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TimingPlanTool");
                        FrmV.Show(this);
                    }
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
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Entry");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TimingPlanTool");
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

        private void button1_Click(object sender, EventArgs e)
        {
            FillGrid();
        }

        private void General_Click(object sender, EventArgs e)
        {

        }

        private void TabTool_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TabTool.SelectedTab.Text == "Edit")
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
        }

        private void TxtSEntryNo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSEntryNo.Text != "")
                {
                    GrdEditTool.Rows.Count = 1;
                    DataSet DS = new DataSet();
                    DS = BL.SelectToolPlan(TxtSEntryNo.Text, "SelectHd");
                    int row = DS.Tables[0].Rows.Count;
                    if (row > 0)
                    {
                        for (int i = 0; i < row; i++)
                        {
                            GrdEditTool.Rows.Add();
                            GrdEditTool[i + 1, 1] = DS.Tables[0].Rows[i]["EntryNo"].ToString();
                            GrdEditTool[i + 1, 2] = DS.Tables[0].Rows[i]["PartNo"].ToString();
                            GrdEditTool[i + 1, 3] = DS.Tables[0].Rows[i]["PartName"].ToString();

                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void tabControl2_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (tabControl2.SelectedTab.Text == "Edit")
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
            SW.SWRowHeaderNoComp(GrdEditTool);
        }

        private void TabTool_SelectedIndexChanged_1(object sender, EventArgs e)
        {
            try
            {
                if (TabTool.SelectedTab.Text == "Edit")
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
        }

        private void GrdEditTool_MouseClick(object sender, MouseEventArgs e)
        {
            try
            {
                if (GrdEditTool.MouseRow > 0)
                {
                    int CurrentRow = GrdEditTool.Row;
                    if (CurrentRow >= 1)
                    {
                        if (Convert.ToString(GrdEditTool[CurrentRow, 1]) != "" || Convert.ToString(GrdEditTool[CurrentRow, 1]) != null)
                        {
                            if (GrdEditTool.ColSel == 4)
                            {
                                SW.SetFunctionalrights("Marketing", "Customer Schedule");
                                //  MonthlySchedule_Activated("", e);
                                StrAction = "Update";
                                BtnSubmit.Text = "&Update";
                                string sp = Convert.ToString(GrdEditTool[CurrentRow, 1]);
                                string[] sps;
                                sps = sp.Split("/".ToCharArray());
                                TxtEntryNo.Text = Convert.ToString(GrdEditTool[CurrentRow, 1]).Substring(sps[0].Length - 5, 5);
                                //TxtSchAcc.Text = sps[1];
                                DisplayHeaderTable(sp, "SelectHd");
                                DisplayDtTable(sp, "SelectDt");
                                //GrdFill();

                                TabTool.SelectedTab = Add;

                                SW.SWFormButtonStatus(this, "Update");

                                FlxMouldSupp.Col = 1;
                                TxtPreparedBy.Text = MdlAuto.StrUserName;
               
                            }
                            else if (GrdEditTool.ColSel == 5)
                            {

                                StrAction = "Delete";
                                GrdEditTool.Col = 1;
                                string SchNo = Convert.ToString(GrdEditTool[CurrentRow, 1]);
                                if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                {
                                    String StrDeleteErrorResult;
                                    DataTable DeleteDtData = new DataTable();
                                    DeleteDtData = BL.DeleteToolPlan(Convert.ToString(GrdEditTool[CurrentRow, 1]), "Delete");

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
                                        FlxMouldSupp.Rows.Count = 1;
                                        SW.SWCntrlsClear(this);
                                        StrAction = "Save";
                                        SW.SWFormButtonStatus(this, "Save");
                                        FlxMouldSupp.Rows.Count = 2;
                                        int Row = FlxMouldSupp.Row;
                                        TxtPreparedBy.Text = MdlAuto.StrUserName;
               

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
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEntryNo_DoubleClick_1(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Entry");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TimingPlanTool");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEntryNo_KeyPress_1(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Entry");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TimingPlanTool");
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

        private void TxtSEntryNo_KeyDown_1(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    TxtLocationCode.ReadOnly = true;
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("Entry");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TimingPlanTool");
                        FrmV.Show(this);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEntryNo_TextChanged_1(object sender, EventArgs e)
        {
            try
            {
                if (TxtSEntryNo.Text != "")
                {
                    GrdEditTool.Rows.Count = 1;
                    DataSet DS = new DataSet();
                    DS = BL.SelectToolPlan(TxtSEntryNo.Text, "SelectHd");
                    int row = DS.Tables[0].Rows.Count;
                    if (row > 0)
                    {
                        for (int i = 0; i < row; i++)
                        {
                            GrdEditTool.Rows.Add();
                            GrdEditTool[i + 1, 1] = DS.Tables[0].Rows[i]["EntryNo"].ToString();
                            GrdEditTool[i + 1, 2] = DS.Tables[0].Rows[i]["PartNo"].ToString();
                            GrdEditTool[i + 1, 3] = DS.Tables[0].Rows[i]["PartName"].ToString();

                        }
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
            FillGrid();
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                SW.SWCntrlsClear(this);
                FillGrid();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
            SW.SWRowHeaderNoComp(GrdEditTool);
        }

        private void TxtLocationCode_DoubleClick_1(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TimingPlanTool");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_KeyPress_1(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TimingPlanTool");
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
                    TxtLocationCode.ReadOnly = true;
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TimingPlanTool");
                        FrmV.Show(this);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPartNo_DoubleClick_1(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Part");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TimingPlanTool");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPartNo_KeyPress_1(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Part");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TimingPlanTool");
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

        private void TxtPartNo_KeyDown_1(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    TxtLocationCode.ReadOnly = true;
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("Part");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TimingPlanTool");
                        FrmV.Show(this);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void button5_Click(object sender, EventArgs e)
        {

        }

        private void BtnSubmit_Click_1(object sender, EventArgs e)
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
                else
                {

                    if (SW.SWFlxGridValidate(FlxMouldSupp))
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnCancel_Click_1(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    FlxMouldSupp.Rows.Fixed = 2;
                    FlxMouldSupp.Rows.Count = 2;
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                    FillGrid();
                    CodeGen();
                    //AutoGen();
                    TxtLocationCode.Focus();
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

        private void TxtApprovedBy_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                Callsearch("ApprovedBy");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TimingPlanTool");
                FrmV.Show(this);


            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtApprovedBy_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    TxtLocationCode.ReadOnly = true;

                    Callsearch("ApprovedBy");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TimingPlanTool");
                    FrmV.Show(this);

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
    }
}
