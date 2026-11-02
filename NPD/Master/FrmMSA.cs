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
    public partial class FrmMSA : Form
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
        DataTable DtData = new DataTable();
        DataRow DRow1;
        SqlDataAdapter sda;
        SqlDataReader dr;

        public FrmMSA()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
            TxtPreparedBy.Text = MdlAuto.StrUserName;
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

        private void FrmMSA_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                TxtLocationCode.Focus();
                CodeGen();
                SW.SWRowHeaderNocomp(FGrdMSAVariation);
                SW.SWRowHeaderNocomp(FGrdMSA);
              

                //SW.SetFunctionalrights("NPD", "APQP");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                // FillGrid();
                TxtLocationCode.Focus();
                GrdDetails();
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

        private void GrdDetails()
        {
            //FlexGrdRiskana.Rows.Count = 1;
            //for (int i = 0; i < FlexGrdRiskana.Rows.Count - 1 ; i++)
            //{
            FGrdMSA.Rows.Add(15);
            (FGrdMSA[1, 1]) = "A 1";
            (FGrdMSA[2, 1]) = "2";
            (FGrdMSA[3, 1]) = "3";
            (FGrdMSA[4, 1]) = "AVERAGE";
            (FGrdMSA[5, 1]) = "RANGE";
            (FGrdMSA[6, 1]) = "B 1";
            (FGrdMSA[7, 1]) = "2";
            (FGrdMSA[8, 1]) = "3";
            (FGrdMSA[9, 1]) = "AVERAGE";
            (FGrdMSA[10, 1]) = "RANGE";
            (FGrdMSA[11, 1]) = "C 1";
            (FGrdMSA[12, 1]) = "2";
            (FGrdMSA[13, 1]) = "3";
            (FGrdMSA[14, 1]) = "AVERAGE";
            (FGrdMSA[15, 1]) = "RANGE";

            SW.SWRowHeaderNoComp(FGrdMSA);
        }

        private void CodeGen()
        {
            if (BtnSubmit.Text == "&Submit")
            {
                _intIncNo = SW.SWGetMaxCode("Tbl_NpdMSAHd", "IncNo", "LocationCode", "Accyear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
                TxtMSANo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo));
                TmpInc = Convert.ToString(String.Format("{0:D5}", _intIncNo));
                TxtMSANo.Text = TmpInc.ToString();
                TxtPoDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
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
        


            DataTable DtAllocate = new DataTable();
            DataTable DtAllocate1 = new DataTable();
           

            String com = TxtLocationCode.Text + TxtMSANo.Text + '/' + TxtAccYear.Text;
            DataRow DRow = null;
            DataRow DRow1 = null;
            DataRow DRow2 = null;
            DataRow DRow3 = null;

            DtData.Columns.Add(new DataColumn("MSANo", typeof(string)));
            //DtData.Columns.Add(new DataColumn("PartNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("VaraiationDes", typeof(string)));
            DtData.Columns.Add(new DataColumn("EV", typeof(string)));
            DtData.Columns.Add(new DataColumn("AV", typeof(string)));
            DtData.Columns.Add(new DataColumn("RR", typeof(string)));
            DtData.Columns.Add(new DataColumn("PV", typeof(string)));
            DtData.Columns.Add(new DataColumn("Judgement", typeof(string)));
            DtData.Columns.Add(new DataColumn("Remarks", typeof(string)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));

            for (int i = 0; i < FGrdMSAVariation.Rows.Count - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["MSANo"] = Convert.ToString(com);
                //DRow["PartNo"] = Convert.ToString(FGrdMSAVariation[i + 1, 1]);
                DRow["VaraiationDes"] = Convert.ToString(FGrdMSAVariation[i + 1, 1]);
                DRow["EV"] = Convert.ToString(FGrdMSAVariation[i + 1, 2]);
                DRow["AV"] = Convert.ToString(FGrdMSAVariation[i + 1, 3]);
                DRow["RR"] = Convert.ToString(FGrdMSAVariation[i + 1, 4]);
                DRow["PV"] = Convert.ToString(FGrdMSAVariation[i + 1, 5]);
                DRow["Judgement"] = Convert.ToString(FGrdMSAVariation[i + 1, 6]);
                DRow["Remarks"] = Convert.ToString(FGrdMSAVariation[i + 1, 7]);
                DRow["SINO"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }


            DtData1.Columns.Add(new DataColumn("MSANo", typeof(string)));
            //DtData1.Columns.Add(new DataColumn("PartNo", typeof(string)));
            DtData1.Columns.Add(new DataColumn("Inspector", typeof(string)));
            DtData1.Columns.Add(new DataColumn("Inspector1", typeof(string)));
            DtData1.Columns.Add(new DataColumn("Inspector2", typeof(string)));
            DtData1.Columns.Add(new DataColumn("Inspector3", typeof(string)));
            DtData1.Columns.Add(new DataColumn("Inspector4", typeof(string)));
            DtData1.Columns.Add(new DataColumn("Inspector5", typeof(string)));
            DtData1.Columns.Add(new DataColumn("Inspector6", typeof(string)));
            DtData1.Columns.Add(new DataColumn("Inspector7", typeof(string)));
            DtData1.Columns.Add(new DataColumn("Inspector8", typeof(string)));
            DtData1.Columns.Add(new DataColumn("Inspector9", typeof(string)));
            DtData1.Columns.Add(new DataColumn("Inspector10", typeof(string)));
            DtData1.Columns.Add(new DataColumn("Average", typeof(string)));
            DtData1.Columns.Add(new DataColumn("SINO", typeof(int)));

            for (int i = 0; i < FGrdMSA.Rows.Count - 1; i++)
            {
                DRow1 = DtData1.NewRow();
                DRow1["MSANo"] = Convert.ToString(com);
                //DRow1["PartNo"] = Convert.ToString(FGrdMSA[i + 1, 1]);
                DRow1["Inspector"] = Convert.ToString(FGrdMSA[i + 1, 1]);
                DRow1["Inspector1"] = Convert.ToString(FGrdMSA[i + 1, 2]);
                DRow1["Inspector2"] = Convert.ToString(FGrdMSA[i + 1, 3]);
                DRow1["Inspector3"] = Convert.ToString(FGrdMSA[i + 1, 4]);
                DRow1["Inspector4"] = Convert.ToString(FGrdMSA[i + 1, 5]);
                DRow1["Inspector5"] = Convert.ToString(FGrdMSA[i + 1, 6]);
                DRow1["Inspector6"] = Convert.ToString(FGrdMSA[i + 1, 7]);
                DRow1["Inspector7"] = Convert.ToString(FGrdMSA[i + 1, 8]);
                DRow1["Inspector8"] = Convert.ToString(FGrdMSA[i + 1, 9]);
                DRow1["Inspector9"] = Convert.ToString(FGrdMSA[i + 1, 10]);
                DRow1["Inspector10"] = Convert.ToString(FGrdMSA[i + 1, 11]);
                DRow1["Average"] = Convert.ToString(FGrdMSA[i + 1, 12]);
                DRow1["SINo"] = Convert.ToInt32(i + 1);
                DtData1.Rows.Add(DRow1);
                DtAllocate1 = DtData1;
            }



            DtInsert = BL.InsertNPDMSA(TxtLocationCode.Text, com.ToString(), TxtAccYear.Text, TxtEquipment.Text, TxtMasterUse.Text, TxtIDNumber.Text,
                TxtSpec.Text,
                TxtPerformedBy.Text, TmpInc, SWOT_MFG.MdlAuto.StrUserName,
                (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), FlagType, DtAllocate,
                DtAllocate1,TxtELocationName.Text,TxtPreparedBy.Text,TxtApprovedBy.Text);

            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                DtData.Rows.Clear();
                DtData1.Rows.Clear();
                FGrdMSAVariation.Rows.Count = 1;
                FGrdMSAVariation.Rows.Count = 1;
                //FGrdMSAVariation.Rows.Count = 2;
                FGrdMSA.Rows.Count = 16;
                //FGrdMSA.Rows.Count = 1;
                FGrdMSA.Clear();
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
            FGrdEditMSA.Rows.Count = 1;
            DataSet DS = new DataSet();
            DS = BL.selectNPDMSA("Fill", "", "", "", DTP4.Text, DTP5.Text);

            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    FGrdEditMSA.Rows.Add();
                    //GrdSProcessInput.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["EntryNo"].ToString();
                    FGrdEditMSA[i + 1, 1] = DS.Tables[0].Rows[i]["MSANo"].ToString();
                    FGrdEditMSA[i + 1, 2] = DS.Tables[0].Rows[i]["MSADate"].ToString();
                    FGrdEditMSA[i + 1, 3] = DS.Tables[0].Rows[i]["Spec"].ToString();
                    FGrdEditMSA[i + 1, 4] = DS.Tables[0].Rows[i]["IDno"].ToString();

                }
            }
            SW.SWRowHeaderNoComp(FGrdEditMSA);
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
                if (TxtEquipment.Text == "")
                {
                    MessageBox.Show("Equipment Should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtLocationCode.Focus();
                    return;
                }
                if (TxtIDNumber.Text == "")
                {
                    MessageBox.Show("IDNumber Should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtLocationCode.Focus();
                    return;
                }
                if (TxtPerformedBy.Text == "")
                {
                    MessageBox.Show("PerformedBy Should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtLocationCode.Focus();
                    return;
                }
                else
                {
                    //if (SW.ValidateForm(this))
                    //{
                    if (SW.SWFlxGridValidate(FGrdMSA))
                    {
                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            ChangeRecord(StrAction);
                        }
                    }
                    ////}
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
                TxtCustomerCode.Clear();
                TxtSEnquiryNo.Clear();
               
                TxtELocationCode.Focus();
                TxtCustomerCode.Focus();
                TxtSEnquiryNo.Focus();
                
                FillGrid();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
            SW.SWRowHeaderNoComp(FGrdEditMSA);
        }

        public void DisplayHeaderTable(String EntryNo)
        {
            DataSet DS = new DataSet();
            DS = BL.selectNPDMSA("SelectHd", EntryNo, "", "","","");
            if (DS.Tables[0].Rows.Count > 0)
            {
                if (Convert.ToString(DS.Tables[0].Rows[0]["MSADate"]) == "")
                {
                    TxtPoDate.Text = "";
                }
                else
                {
                    TxtPoDate.Text = Convert.ToDateTime(DS.Tables[0].Rows[0]["MSADate"]).ToString("dd/MM/yyyy");
                }
                TxtLocationCode.Text = DS.Tables[0].Rows[0]["LocationCode"].ToString();
                TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                TxtAccYear.Text = DS.Tables[0].Rows[0]["AccYear"].ToString();
                TxtEquipment.Text = DS.Tables[0].Rows[0]["Equipment"].ToString();
                TxtMasterUse.Text = DS.Tables[0].Rows[0]["MasterUse"].ToString();
                TxtIDNumber.Text = DS.Tables[0].Rows[0]["IDno"].ToString();
                TxtSpec.Text = DS.Tables[0].Rows[0]["Spec"].ToString();
                TxtPerformedBy.Text = DS.Tables[0].Rows[0]["Performby"].ToString();
                TxtPreparedBy.Text = DS.Tables[0].Rows[0]["PreparedBy"].ToString();
                TxtApprovedBy.Text = DS.Tables[0].Rows[0]["ApprovedBy"].ToString();
            } 
             //SubTotal();
        }

        public void DisplayDtTable(String EntryNo)
        {
            FGrdMSAVariation.Rows.Count = 1;
            DataSet DS = new DataSet();
            DS = BL.selectNPDMSA("SelectDt", EntryNo, "", "","","");

            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    FGrdMSAVariation.Rows.Add();
                    //FGrdMSAVariation[i + 1, 1] = DS.Tables[0].Rows[i]["MSANo"].ToString();
                    //FGrdMSAVariation[i + 1, 2] = DS.Tables[0].Rows[i]["PartNo"].ToString();
                    FGrdMSAVariation[i + 1, 1] = DS.Tables[0].Rows[i]["VaraiationDes"].ToString();
                    FGrdMSAVariation[i + 1, 2] = DS.Tables[0].Rows[i]["EV"].ToString();
                    FGrdMSAVariation[i + 1, 3] = DS.Tables[0].Rows[i]["AV"].ToString();
                    FGrdMSAVariation[i + 1, 4] = DS.Tables[0].Rows[i]["RR"].ToString();
                    FGrdMSAVariation[i + 1, 5] = DS.Tables[0].Rows[i]["PV"].ToString();
                    FGrdMSAVariation[i + 1, 6] = DS.Tables[0].Rows[i]["Judgement"].ToString();
                    FGrdMSAVariation[i + 1, 7] = DS.Tables[0].Rows[i]["Remarks"].ToString();
                }
            }
        }

        public void DisplayDtTable1(String EntryNo)
        {
            FGrdMSA.Rows.Count = 16;
            DataSet DS = new DataSet();
            DS = BL.selectNPDMSA("SelectMSADt1", EntryNo, "", "","","");

            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                   // FGrdMSA.Rows.Add();
                    //FGrdMSA[i + 1, 1] = DS.Tables[0].Rows[i]["MSANo"].ToString();
                    //FGrdMSA[i + 1, 2] = DS.Tables[0].Rows[i]["PartNo"].ToString();
                    FGrdMSA[i + 1, 1] = DS.Tables[0].Rows[i]["Inspector"].ToString();
                    FGrdMSA[i + 1, 2] = DS.Tables[0].Rows[i]["Inspector1"].ToString();
                    FGrdMSA[i + 1, 3] = DS.Tables[0].Rows[i]["Inspector2"].ToString();
                    FGrdMSA[i + 1, 4] = DS.Tables[0].Rows[i]["Inspector3"].ToString();
                    FGrdMSA[i + 1, 5] = DS.Tables[0].Rows[i]["Inspector4"].ToString();
                    FGrdMSA[i + 1, 6] = DS.Tables[0].Rows[i]["Inspector5"].ToString();
                    FGrdMSA[i + 1, 7] = DS.Tables[0].Rows[i]["Inspector6"].ToString();
                    FGrdMSA[i + 1, 8] = DS.Tables[0].Rows[i]["Inspector7"].ToString();
                    FGrdMSA[i + 1, 9] = DS.Tables[0].Rows[i]["Inspector8"].ToString();
                    FGrdMSA[i + 1, 10] = DS.Tables[0].Rows[i]["Inspector9"].ToString();
                    FGrdMSA[i + 1, 11] = DS.Tables[0].Rows[i]["Inspector10"].ToString();
                    FGrdMSA[i + 1, 12] = DS.Tables[0].Rows[i]["Average"].ToString();

                }

            }
        }

        private void FrmMSA_Activated(object sender, EventArgs e)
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
                        //string str1 = "select distinct LocationCode,Locationname from Tbl_Location where  MSADate between convert(datetime, '" + (DTP4.Text) + "',103) and convert(datetime,'" + (DTP5.Text) + "',103) ";


                        //if (TxtCustomerCode.Text != "")
                        //{
                        //    str1 = str1 + "and" + " " + "IDno=" + "'" + TxtCustomerCode.Text + "'";
                        //}
                        //if (TxtELocationCode.Text != "")
                        //{
                        //    str1 = str1 + "and" + " " + "MSANo=" + "'" + TxtELocationCode.Text + "'";
                        //}

                        //SW.SWComSearch(str1, "Location", "LocationCode", "Locationname", this, "where", "LocationCode", "Locationname", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");








                        SW.SWComSearch("select distinct LocationCode,Locationname from Tbl_Location", "Location", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    //case "Part":
                    //    SW.SWComSearch("select distinct ItemCode,ItemName from Tbl_ItemHd ", "Part", "ItemCode", "ItemName", this, "", "Part No", "Part Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    //    break;

                    case "Entry":

                        string str2 = "select distinct MSANo from Tbl_NpdMSAHd where  MSADate between convert(datetime, '" + (DTP4.Text) + "',103) and convert(datetime,'" + (DTP5.Text) + "',103) ";


                        if (TxtCustomerCode.Text != "")
                        {
                            str2 = str2 + "and" + " " + "IDno=" + "'" + TxtCustomerCode.Text + "'";
                        }
                        if (TxtSEnquiryNo.Text != "")
                        {
                            str2 = str2 + "and" + " " + "LocationCode=" + "'" + TxtSEnquiryNo.Text + "'";
                        }

                        SW.SWComSearch(str2, "Entry", "MSANo", "", this, "where", "MSANo", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");









                        //SW.SWComSearch("select distinct MSANo from Tbl_MSAHd ", "Entry", "MSANo", "", this, "", "MSANo", "", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    //case "Customer":
                    //    SW.SWComSearch("select distinct CustomerCode,CustomerName from Tbl_CustomerHt ", "Customer", "CustomerCode", "CustomerName", this, "", "Customer Code", "Customer Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    //    break;

                    case "ID":
                        string str3 = "select distinct IDno from Tbl_NpdMSAHd where  MSADate between convert(datetime, '" + (DTP4.Text) + "',103) and convert(datetime,'" + (DTP5.Text) + "',103) ";


                        if (TxtCustomerCode.Text != "")
                        {
                            str3 = str3 + "and" + " " + "IDno=" + "'" + TxtCustomerCode.Text + "'";
                        }
                        if (TxtSEnquiryNo.Text != "")
                        {
                            str3 = str3 + "and" + " " + "MSANo=" + "'" + TxtSEnquiryNo.Text + "'";
                        }

                        SW.SWComSearch(str3, "ID", "IDno", "", this, "where", "IDno", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");






                        //SW.SWComSearch("select distinct IDno from Tbl_MSAHd ", "ID", "IDno", "", this, "", "IDno", "", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    

                    case "SLocation":

                        string str1 = "select distinct LocationCode,Locationname from Tbl_NpdMSAHd where  MSADate between convert(datetime, '" + (DTP4.Text) + "',103) and convert(datetime,'" + (DTP5.Text) + "',103) ";


                        if (TxtCustomerCode.Text != "")
                        {
                            str1 = str1 + "and" + " " + "IDno=" + "'" + TxtCustomerCode.Text + "'";
                        }
                        if (TxtELocationCode.Text != "")
                        {
                            str1 = str1 + "and" + " " + "MSANo=" + "'" + TxtELocationCode.Text + "'";
                        }

                        SW.SWComSearch(str1, "SLocation", "LocationCode", "Locationname", this, "where", "LocationCode", "Locationname", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");



                        //SW.SWComSearch("select distinct LocationCode,LocationName from Tbl_MSAHd ", "SLocation", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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
                        TxtSEnquiryNo.Text = FrmView.listvar;
                        break;

                    case "ID":
                        TxtCustomerCode.Text = FrmView.listvar;
                        break;
                 
                    case "SLocation":
                        TxtELocationCode.Text = FrmView.listvar;
                        TxtELocationName.Text = FrmView.ListSubVar;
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

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MSA");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MSA");
                    FrmV.Show(this);

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustomerCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("ID");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MSA");
                    FrmV.Show(this);

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEnquiryNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Entry");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MSA");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MSA");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MSA");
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

        private void TxtCustomerCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("ID");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MSA");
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

        private void TxtSEnquiryNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Entry");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MSA");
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

        private void FGrdMSAVariation_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F2)
            {
                if (FGrdMSAVariation.Rows.Count > 1)
                {
                    SW.C1RowDelete(FGrdMSAVariation);
                    SW.SWRowHeaderNocomp(FGrdMSAVariation);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                e.SuppressKeyPress = true;
                SW.C1RowInsert(FGrdMSAVariation);
                SW.SWRowHeaderNocomp(FGrdMSAVariation);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FGrdMSAVariation, FGrdMSAVariation.Cols.Count, 13);
                SW.SWRowHeaderNocomp(FGrdMSAVariation);
            }
        }

        private void FGrdMSA_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F2)
            {
                if (FGrdMSA.Rows.Count > 1)
                {
                    SW.C1RowDelete(FGrdMSA);
                    SW.SWRowHeaderNocomp(FGrdMSA);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                e.SuppressKeyPress = true;
                SW.C1RowInsert(FGrdMSA);
                SW.SWRowHeaderNocomp(FGrdMSA);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FGrdMSA, FGrdMSA.Cols.Count, 13);
                SW.SWRowHeaderNocomp(FGrdMSA);
            }
        }

        private void FGrdEditMSA_MouseClick(object sender, MouseEventArgs e)
        {
            try
            {
                if (FGrdEditMSA.MouseRow > 0)
                {
                    int CurrentRow = FGrdEditMSA.Row;
                    if (CurrentRow >= 1)
                    {
                        if (Convert.ToString(FGrdEditMSA[CurrentRow, 1]) != "" || Convert.ToString(FGrdEditMSA[CurrentRow, 1]) != null)
                        {
                            if (FGrdEditMSA.ColSel == 5)
                            {
                                SW.SetFunctionalrights("Marketing", "Customer Schedule");
                                //  MonthlySchedule_Activated("", e);
                                StrAction = "Update";
                                BtnSubmit.Text = "&Update";
                                string sp = Convert.ToString(FGrdEditMSA[CurrentRow, 1]);
                                string[] sps;
                                sps = sp.Split("/".ToCharArray());
                                TxtMSANo.Text = Convert.ToString(FGrdEditMSA[CurrentRow, 1]).Substring(sps[0].Length - 5, 5);
                                //TxtSchAcc.Text = sps[1];
                                DisplayHeaderTable(sp);
                                DisplayDtTable(sp);
                                DisplayDtTable1(sp);
                               
                                tabControl1.SelectedTab = Add;

                                SW.SWFormButtonStatus(this, "Update");

                                FGrdEditMSA.Col = 1;
                                TxtPreparedBy.Text = MdlAuto.StrUserName;
                            }
                            else if (FGrdEditMSA.ColSel == 6)
                            {

                                StrAction = "Delete";
                                FGrdEditMSA.Col = 1;
                                string SchNo = Convert.ToString(FGrdEditMSA[CurrentRow, 1]);
                                //string TblSchNo = SW.SWGet_Name("MonthSchNo", "Tbl_SchMonthHd", "MonthSchNo", SchNo);
                                //if (SchNo == TblSchNo)
                                //{
                                if (SW.ChkReverseData("This Schedule No", "Tbl_SchAmdHd", "MonthSchNo", Convert.ToString(FGrdEditMSA[CurrentRow, 1]), "", "", "Schedule Amendment"))
                                {
                                    if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                    {
                                        String StrDeleteErrorResult;
                                        DataTable DeleteDtData = new DataTable();
                                        DeleteDtData = BL.DeleteNPDMSA(Convert.ToString(FGrdEditMSA[CurrentRow, 1]), "Delete","","","","");

                                       
                                        
                                            MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                            TxtMSANo.Clear();
                                            ChangeRecord(StrAction);
                                            FillGrid();
                                            FGrdEditMSA.Rows.Count = 1;
                                            SW.SWCntrlsClear(this);
                                            StrAction = "Save";
                                            SW.SWFormButtonStatus(this, "Save");
                                            FGrdEditMSA.Rows.Count = 2;
                                            int Row = FGrdEditMSA.Row;
                                            TxtPreparedBy.Text = MdlAuto.StrUserName;
                                            //SW.AccyearValidation(TxtFrom, TxtTo, DTP4, DTP5);
                                            //DTP4.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));


                                      
                                    }

                                    //}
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
                    FGrdMSAVariation.Rows.Count = 1;
                    FGrdMSAVariation.Rows.Count = 2;
                    FGrdMSA.Rows.Count = 1;
                    FGrdMSA.Rows.Count = 2;
                    CodeGen();
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                    //AutoGen();
                    TxtLocationCode.Focus();
                    FillGrid();
                    TxtPreparedBy.Text = MdlAuto.StrUserName;
                    //GrdDetails();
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

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            FGrdEditMSA.Rows.Count = 1;

            DataSet DS = new DataSet();
            DS = BL.selectNPDMSA("Get", TxtSEnquiryNo.Text, TxtELocationCode.Text, TxtCustomerCode.Text, DTP4.Text, DTP5.Text);

            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    FGrdEditMSA.Rows.Add();
                    // FlexAppotEdit[i + 1, 0] = DS.Rows[i]["RowNumber"].ToString();

                    FGrdEditMSA[i + 1, 1] = DS.Tables[0].Rows[i]["MSANo"].ToString();
                    FGrdEditMSA[i + 1, 2] = Convert.ToDateTime(DS.Tables[0].Rows[i]["MSADate"]).ToString("dd/MM/yyyy");


                    FGrdEditMSA[i + 1, 3] = DS.Tables[0].Rows[i]["Spec"].ToString();
                    FGrdEditMSA[i + 1, 4] = DS.Tables[0].Rows[i]["IDno"].ToString();
                }
            }
            SW.SWRowHeaderNocomp(FGrdEditMSA);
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
            SW.SWRowHeaderNoComp(FGrdEditMSA);
        }

        private void SubTotal()
        {
            Double Inspector, Inspector1, Inspector2, Inspector3, Inspector4, Inspector5, Inspector6, Inspector7, Inspector8, Inspector9, Inspector10, Average=0.00;




            for (int i = 0; i < FGrdMSA.Rows.Count - 1; i++)
            {
                Inspector1 = Convert.ToDouble(FGrdMSA[i + 1, 2]);
                Inspector2 = Convert.ToDouble(FGrdMSA[i + 1, 3]);
                Inspector3 = Convert.ToDouble(FGrdMSA[i + 1, 4]);
                Inspector4 = Convert.ToDouble(FGrdMSA[i + 1, 5]);
                Inspector5 = Convert.ToDouble(FGrdMSA[i + 1, 6]);
                Inspector6 = Convert.ToDouble(FGrdMSA[i + 1, 7]);
                Inspector7 = Convert.ToDouble(FGrdMSA[i + 1, 8]);
                Inspector8 = Convert.ToDouble(FGrdMSA[i + 1, 9]);
                Inspector9 = Convert.ToDouble(FGrdMSA[i + 1, 10]);
                Inspector10 = Convert.ToDouble(FGrdMSA[i + 1, 11]);
                //Average = Convert.ToDouble(FGrdMSA[i + 1, 12]);
                

                Average = ((Inspector1 + Inspector2 + Inspector3 + Inspector4 + Inspector5 + Inspector6 + Inspector7 + Inspector8 + Inspector9 + Inspector10)/10);
                FGrdMSA[i + 1, 12] = Average;


               
                //Inspector3 = (Convert.ToDouble(FGrdMSA[1, 2]) + Convert.ToDouble(FGrdMSA[2, 2]) + Convert.ToDouble(FGrdMSA[3, 2]));
                //Inspector4 = (Convert.ToDouble(FGrdMSA[1, 2]) + Convert.ToDouble(FGrdMSA[2, 2]) + Convert.ToDouble(FGrdMSA[3, 2]));
                //Inspector5 = (Convert.ToDouble(FGrdMSA[1, 2]) + Convert.ToDouble(FGrdMSA[2, 2]) + Convert.ToDouble(FGrdMSA[3, 2]));
                //Inspector6 = (Convert.ToDouble(FGrdMSA[1, 2]) + Convert.ToDouble(FGrdMSA[2, 2]) + Convert.ToDouble(FGrdMSA[3, 2]));
                //Inspector7 = (Convert.ToDouble(FGrdMSA[1, 2]) + Convert.ToDouble(FGrdMSA[2, 2]) + Convert.ToDouble(FGrdMSA[3, 2]));
                //Inspector8 = (Convert.ToDouble(FGrdMSA[1, 2]) + Convert.ToDouble(FGrdMSA[2, 2]) + Convert.ToDouble(FGrdMSA[3, 2]));
                //Inspector9 = (Convert.ToDouble(FGrdMSA[1, 2]) + Convert.ToDouble(FGrdMSA[2, 2]) + Convert.ToDouble(FGrdMSA[3, 2]));
                //Inspector10 = (Convert.ToDouble(FGrdMSA[1, 2]) + Convert.ToDouble(FGrdMSA[2, 2]) + Convert.ToDouble(FGrdMSA[3, 2]));
            }




            CalculateTotal();
        }

        private void FGrdMSA_Validated(object sender, EventArgs e)
        {

            try
            {
                SubTotal();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FGrdMSA_LeaveCell(object sender, EventArgs e)
        {
            SubTotal();
        }
        private void CalculateTotal()
        {
            
            double Avg, Avg1, Avg2, Avg3 = 0;

            Avg = Convert.ToDouble(FGrdMSA[1, 2]);
            Avg1 = Convert.ToDouble(FGrdMSA[2, 2]);
            Avg2 = Convert.ToDouble(FGrdMSA[3, 2]);
            Avg3 = (Avg + Avg1 + Avg2) / 3;
            FGrdMSA[4, 2] = Avg3;
            double f = Math.Max(Avg1, Avg2);
            double g = Math.Max(f, Avg3);
            double h = Math.Min(Avg1, Avg2);
            double i = Math.Min(h, Avg3);
            double j = (g - i);
            FGrdMSA[5, 2] = j.ToString("F2");
            double Avg4, Avg5, Avg6, Avg7, Avg8, Avg9, Avg10, Avg11, Avg12, Avg13, Avg14, Avg15, Avg16, Avg17,
                Avg18, Avg19, Avg20, Avg21, Avg22, Avg23, Avg24, Avg25, Avg26, Avg27, Avg28, Avg29, Avg30, Avg31, Avg32, Avg33, Avg34, Avg35, Avg36, Avg37, Avg38, Avg39,
               Avg40, Avg41, Avg42, Avg43, Avg44, Avg45, Avg46, Avg47, Avg48, Avg49, Avg50, Avg51, Avg52, Avg53, Avg54, Avg55, Avg56, Avg57,
                Avg58, Avg59, Avg60, Avg61, Avg62, Avg63, Avg64, Avg65, Avg66, Avg67, Avg68, Avg69, Avg70, Avg71, Avg72, Avg73, Avg74, Avg75, Avg76, Avg77, Avg78, Avg79,
               Avg80, Avg81, Avg82, Avg83, Avg84, Avg85, Avg86, Avg87, Avg88, Avg89, Avg90, Avg91, Avg92, Avg93, Avg94, Avg95, Avg96, Avg97, Avg98, Avg99, Avg100, Avg101,
                Avg102, Avg103, Avg104, Avg105, Avg106, Avg107, Avg108, Avg109, Avg110, Avg111, Avg112, Avg113, Avg114, Avg115, Avg116, Avg117, Avg118, Avg119 = 0;

            Avg4 = Convert.ToDouble(FGrdMSA[1, 3]);
            Avg5 = Convert.ToDouble(FGrdMSA[2, 3]);
            Avg6 = Convert.ToDouble(FGrdMSA[3, 3]);
            Avg7 = (Avg4 + Avg5 + Avg6) / 3;
            FGrdMSA[4, 3] = Avg7.ToString("F2");
            double a = Math.Max(Avg4, Avg5);
            double b = Math.Max(a, Avg6);
            double c = Math.Min(Avg4, Avg5);
            double d = Math.Min(c, Avg6);
            double e = (b - d);
            FGrdMSA[5, 3] = e.ToString("F2");

            Avg8 = Convert.ToDouble(FGrdMSA[1, 4]);
            Avg9 = Convert.ToDouble(FGrdMSA[2, 4]);
            Avg10 = Convert.ToDouble(FGrdMSA[3, 4]);
            Avg11 = (Avg8 + Avg9 + Avg10) / 3;
            FGrdMSA[4, 4] = Avg11.ToString("F2");
            double a1 = Math.Max(Avg8, Avg9);
            double b1 = Math.Max(a1, Avg10);
            double c1 = Math.Min(Avg8, Avg9);
            double d1 = Math.Min(c1, Avg10);
            double e1 = (b1 - d1);
            FGrdMSA[5, 4] = e1.ToString("F2");

            Avg12 = Convert.ToDouble(FGrdMSA[1, 5]);
            Avg13 = Convert.ToDouble(FGrdMSA[2, 5]);
            Avg14 = Convert.ToDouble(FGrdMSA[3, 5]);
            Avg15 = (Avg12 + Avg13 + Avg14) / 3;
            FGrdMSA[4, 5] = Avg15.ToString("F2");
            double a2 = Math.Max(Avg12, Avg13);
            double b2 = Math.Max(a2, Avg14);
            double c2 = Math.Min(Avg12, Avg13);
            double d2 = Math.Min(c2, Avg14);
            double e2 = (b2 - d2);
            FGrdMSA[5, 5] = e2.ToString("F2");

            Avg16 = Convert.ToDouble(FGrdMSA[1, 6]);
            Avg17 = Convert.ToDouble(FGrdMSA[2, 6]);
            Avg18 = Convert.ToDouble(FGrdMSA[3, 6]);
            Avg19 = (Avg16 + Avg17 + Avg18) / 3;
            FGrdMSA[4, 6] = Avg19.ToString("F2");
            double a3 = Math.Max(Avg16, Avg17);
            double b3 = Math.Max(a3, Avg18);
            double c3 = Math.Min(Avg16, Avg17);
            double d3 = Math.Min(c3, Avg18);
            double e3 = (b3 - d3);
            FGrdMSA[5, 6] = e3.ToString("F2");

            Avg20 = Convert.ToDouble(FGrdMSA[1, 7]);
            Avg21 = Convert.ToDouble(FGrdMSA[2, 7]);
            Avg22 = Convert.ToDouble(FGrdMSA[3, 7]);
            Avg23 = (Avg20 + Avg21 + Avg22) / 3;
            FGrdMSA[4, 7] = Avg23.ToString("F2");
            double a4 = Math.Max(Avg20, Avg21);
            double b4 = Math.Max(a4, Avg22);
            double c4 = Math.Min(Avg20, Avg21);
            double d4 = Math.Min(c4, Avg22);
            double e4 = (b4 - d4);
            FGrdMSA[5, 7] = e4.ToString("F2");

            Avg24 = Convert.ToDouble(FGrdMSA[1, 8]);
            Avg25 = Convert.ToDouble(FGrdMSA[2, 8]);
            Avg26 = Convert.ToDouble(FGrdMSA[3, 8]);
            Avg27 = (Avg24 + Avg25 + Avg26) / 3;
            FGrdMSA[4, 8] = Avg27.ToString("F2");
            double a5 = Math.Max(Avg24, Avg25);
            double b5 = Math.Max(a5, Avg26);
            double c5 = Math.Min(Avg24, Avg25);
            double d5 = Math.Min(c5, Avg26);
            double e5 = (b5 - d5);
            FGrdMSA[5, 8] = e5.ToString("F2");

            Avg28 = Convert.ToDouble(FGrdMSA[1, 9]);
            Avg29 = Convert.ToDouble(FGrdMSA[2, 9]);
            Avg30 = Convert.ToDouble(FGrdMSA[3, 9]);
            Avg31 = (Avg28 + Avg29 + Avg30) / 3;
            FGrdMSA[4, 9] = Avg31.ToString("F2");
            double a6 = Math.Max(Avg28, Avg29);
            double b6 = Math.Max(a6, Avg30);
            double c6 = Math.Min(Avg28, Avg29);
            double d6 = Math.Min(c6, Avg30);
            double e6 = (b6 - d6);
            FGrdMSA[5, 9] = e5.ToString("F2");

            Avg32 = Convert.ToDouble(FGrdMSA[1, 10]);
            Avg33 = Convert.ToDouble(FGrdMSA[2, 10]);
            Avg34 = Convert.ToDouble(FGrdMSA[3, 10]);
            Avg35 = (Avg32 + Avg33 + Avg34) / 3;
            FGrdMSA[4, 10] = Avg35.ToString("F2");
            double a7 = Math.Max(Avg32, Avg33);
            double b7 = Math.Max(a7, Avg34);
            double c7 = Math.Min(Avg32, Avg33);
            double d7 = Math.Min(c7, Avg34);
            double e7 = (b7 - d7);
            FGrdMSA[5, 10] = e7.ToString("F2");

            Avg36 = Convert.ToDouble(FGrdMSA[1, 11]);
            Avg37 = Convert.ToDouble(FGrdMSA[2, 11]);
            Avg38 = Convert.ToDouble(FGrdMSA[3, 11]);
            Avg39 = (Avg36 + Avg37 + Avg38) / 3;
            FGrdMSA[4, 11] = Avg39.ToString("F2");
            double a8 = Math.Max(Avg36, Avg37);
            double b8 = Math.Max(a8, Avg38);
            double c8 = Math.Min(Avg36, Avg37);
            double d8 = Math.Min(c8, Avg38);
            double e8 = (b8 - d8);
            FGrdMSA[5, 11] = e8.ToString("F2");

            Avg40 = Convert.ToDouble(FGrdMSA[6, 2]);
            Avg41 = Convert.ToDouble(FGrdMSA[7, 2]);
            Avg42 = Convert.ToDouble(FGrdMSA[8, 2]);
            Avg43 = (Avg40 + Avg41 + Avg42) / 3;
            FGrdMSA[9, 2] = Avg43.ToString("F2");
            double a9 = Math.Max(Avg40, Avg41);
            double b9 = Math.Max(a9, Avg42);
            double c9 = Math.Min(Avg40, Avg41);
            double d9 = Math.Min(c9, Avg42);
            double e9 = (b9 - d9);
            FGrdMSA[10, 2] = e9.ToString("F2");

            Avg44 = Convert.ToDouble(FGrdMSA[6, 3]);
            Avg45 = Convert.ToDouble(FGrdMSA[7, 3]);
            Avg46 = Convert.ToDouble(FGrdMSA[8, 3]);
            Avg47 = (Avg44 + Avg45 + Avg46) / 3;
            FGrdMSA[9, 3] = Avg47.ToString("F2");
            double a10 = Math.Max(Avg44, Avg45);
            double b10 = Math.Max(a10, Avg46);
            double c10 = Math.Min(Avg44, Avg45);
            double d10 = Math.Min(c10, Avg46);
            double e10 = (b10 - d10);
            FGrdMSA[10, 3] = e10.ToString("F2");

            Avg48 = Convert.ToDouble(FGrdMSA[6, 4]);
            Avg49 = Convert.ToDouble(FGrdMSA[7, 4]);
            Avg50 = Convert.ToDouble(FGrdMSA[8, 4]);
            Avg51 = (Avg48 + Avg49 + Avg50) / 3;
            FGrdMSA[9, 4] = Avg51.ToString("F2");
            double a11 = Math.Max(Avg48, Avg49);
            double b11 = Math.Max(a11, Avg50);
            double c11 = Math.Min(Avg48, Avg49);
            double d11 = Math.Min(c11, Avg50);
            double e11 = (b11 - d11);
            FGrdMSA[10, 4] = e11.ToString("F2");

            Avg52 = Convert.ToDouble(FGrdMSA[6, 5]);
            Avg53 = Convert.ToDouble(FGrdMSA[7, 5]);
            Avg54 = Convert.ToDouble(FGrdMSA[8, 5]);
            Avg55 = (Avg52 + Avg53 + Avg54) / 3;
            FGrdMSA[9, 5] = Avg55.ToString("F2");
            double a12 = Math.Max(Avg52, Avg53);
            double b12 = Math.Max(a12, Avg54);
            double c12 = Math.Min(Avg52, Avg53);
            double d12 = Math.Min(c12, Avg54);
            double e12 = (b12 - d12);
            FGrdMSA[10, 5] = e12.ToString("F2");

            Avg56 = Convert.ToDouble(FGrdMSA[6, 6]);
            Avg57 = Convert.ToDouble(FGrdMSA[7, 6]);
            Avg58 = Convert.ToDouble(FGrdMSA[8, 6]);
            Avg59 = (Avg56 + Avg57 + Avg58) / 3;
            FGrdMSA[9, 6] = Avg59.ToString("F2");
            double a13 = Math.Max(Avg56, Avg57);
            double b13 = Math.Max(a13, Avg58);
            double c13 = Math.Min(Avg56, Avg57);
            double d13 = Math.Min(c13, Avg58);
            double e13 = (b13 - d13);
            FGrdMSA[10, 6] = e13.ToString("F2");

            Avg60 = Convert.ToDouble(FGrdMSA[6, 7]);
            Avg61 = Convert.ToDouble(FGrdMSA[7, 7]);
            Avg62 = Convert.ToDouble(FGrdMSA[8, 7]);
            Avg63 = (Avg60 + Avg61 + Avg62) / 3;
            FGrdMSA[9, 7] = Avg63.ToString("F2");
            double a14 = Math.Max(Avg60, Avg61);
            double b14 = Math.Max(a14, Avg62);
            double c14 = Math.Min(Avg60, Avg61);
            double d14 = Math.Min(c14, Avg62);
            double e14 = (b14 - d14);
            FGrdMSA[10, 7] = e14.ToString("F2");

            Avg64 = Convert.ToDouble(FGrdMSA[6, 8]);
            Avg65 = Convert.ToDouble(FGrdMSA[7, 8]);
            Avg66 = Convert.ToDouble(FGrdMSA[8, 8]);
            Avg67 = (Avg64 + Avg65 + Avg66) / 3;
            FGrdMSA[9, 8] = Avg67.ToString("F2");
            double a15 = Math.Max(Avg64, Avg65);
            double b15 = Math.Max(a15, Avg66);
            double c15 = Math.Min(Avg64, Avg65);
            double d15 = Math.Min(c15, Avg66);
            double e15 = (b14 - d14);
            FGrdMSA[10, 8] = e15.ToString("F2");

            Avg68 = Convert.ToDouble(FGrdMSA[6, 9]);
            Avg69 = Convert.ToDouble(FGrdMSA[7, 9]);
            Avg70 = Convert.ToDouble(FGrdMSA[8, 9]);
            Avg71 = (Avg68 + Avg69 + Avg70) / 3;
            FGrdMSA[9, 9] = Avg71.ToString("F2");
            double a16 = Math.Max(Avg68, Avg69);
            double b16 = Math.Max(a16, Avg70);
            double c16 = Math.Min(Avg68, Avg69);
            double d16 = Math.Min(c16, Avg70);
            double e16 = (b16 - d16);
            FGrdMSA[10, 9] = e16.ToString("F2");

            Avg72 = Convert.ToDouble(FGrdMSA[6, 10]);
            Avg73 = Convert.ToDouble(FGrdMSA[7, 10]);
            Avg74 = Convert.ToDouble(FGrdMSA[8, 10]);
            Avg75 = (Avg72 + Avg73 + Avg74) / 3;
            FGrdMSA[9, 10] = Avg75.ToString("F2");
            double a17 = Math.Max(Avg72, Avg73);
            double b17 = Math.Max(a17, Avg74);
            double c17 = Math.Min(Avg72, Avg73);
            double d17 = Math.Min(c17, Avg74);
            double e17 = (b17 - d17);
            FGrdMSA[10, 10] = e17.ToString("F2");

            Avg76 = Convert.ToDouble(FGrdMSA[6, 11]);
            Avg77 = Convert.ToDouble(FGrdMSA[7, 11]);
            Avg78 = Convert.ToDouble(FGrdMSA[8, 11]);
            Avg79 = (Avg76 + Avg77 + Avg78) / 3;
            FGrdMSA[9, 11] = Avg79.ToString("F2");
            double a18 = Math.Max(Avg76, Avg77);
            double b18 = Math.Max(a18, Avg78);
            double c18 = Math.Min(Avg76, Avg77);
            double d18 = Math.Min(c18, Avg78);
            double e18 = (b18 - d18);
            FGrdMSA[10, 11] = e18.ToString("F2");

            Avg80 = Convert.ToDouble(FGrdMSA[11, 2]);
            Avg81 = Convert.ToDouble(FGrdMSA[12, 2]);
            Avg82 = Convert.ToDouble(FGrdMSA[13, 2]);
            Avg83 = (Avg80 + Avg81 + Avg82) / 3;
            FGrdMSA[14, 2] = Avg83.ToString("F2");
            double a19 = Math.Max(Avg80, Avg81);
            double b19 = Math.Max(a19, Avg82);
            double c19 = Math.Min(Avg80, Avg81);
            double d19 = Math.Min(c19, Avg82);
            double e19 = (b19 - d19);
            FGrdMSA[15, 2] = e19.ToString("F2");

            Avg84 = Convert.ToDouble(FGrdMSA[11, 3]);
            Avg85 = Convert.ToDouble(FGrdMSA[12, 3]);
            Avg86 = Convert.ToDouble(FGrdMSA[13, 3]);
            Avg87 = (Avg84 + Avg85 + Avg86) / 3;
            FGrdMSA[14, 3] = Avg87.ToString("F2");
            double a20 = Math.Max(Avg84, Avg85);
            double b20 = Math.Max(a20, Avg86);
            double c20 = Math.Min(Avg84, Avg85);
            double d20 = Math.Min(c20, Avg86);
            double e20 = (b20 - d20);
            FGrdMSA[15, 3] = e20.ToString("F2");

            Avg88 = Convert.ToDouble(FGrdMSA[11, 4]);
            Avg89 = Convert.ToDouble(FGrdMSA[12, 4]);
            Avg90 = Convert.ToDouble(FGrdMSA[13, 4]);
            Avg91 = (Avg88 + Avg89 + Avg90) / 3;
            FGrdMSA[14, 4] = Avg91.ToString("F2");
            double a21 = Math.Max(Avg88, Avg89);
            double b21 = Math.Max(a21, Avg90);
            double c21 = Math.Min(Avg88, Avg89);
            double d21 = Math.Min(c21, Avg90);
            double e21 = (b21 - d21);
            FGrdMSA[15, 4] = e21.ToString("F2");

            Avg92 = Convert.ToDouble(FGrdMSA[11, 5]);
            Avg93 = Convert.ToDouble(FGrdMSA[12, 5]);
            Avg94 = Convert.ToDouble(FGrdMSA[13, 5]);
            Avg95 = (Avg92 + Avg93 + Avg94) / 3;
            FGrdMSA[14, 5] = Avg95.ToString("F2");
            double a22 = Math.Max(Avg92, Avg93);
            double b22 = Math.Max(a22, Avg94);
            double c22 = Math.Min(Avg92, Avg93);
            double d22 = Math.Min(c22, Avg94);
            double e22 = (b22 - d22);
            FGrdMSA[15, 5] = e22.ToString("F2");

            Avg96 = Convert.ToDouble(FGrdMSA[11, 6]);
            Avg97 = Convert.ToDouble(FGrdMSA[12, 6]);
            Avg98 = Convert.ToDouble(FGrdMSA[13, 6]);
            Avg99 = (Avg96 + Avg97 + Avg98) / 3;
            FGrdMSA[14, 6] = Avg99.ToString("F2");
            double a23 = Math.Max(Avg96, Avg97);
            double b23 = Math.Max(a23, Avg98);
            double c23 = Math.Min(Avg96, Avg97);
            double d23 = Math.Min(c23, Avg98);
            double e23 = (b23 - d23);
            FGrdMSA[15, 6] = e23.ToString("F2");

            Avg100 = Convert.ToDouble(FGrdMSA[11, 7]);
            Avg101 = Convert.ToDouble(FGrdMSA[12, 7]);
            Avg102 = Convert.ToDouble(FGrdMSA[13, 7]);
            Avg103 = (Avg100 + Avg101 + Avg102) / 3;
            FGrdMSA[14, 7] = Avg103.ToString("F2");
            double a24 = Math.Max(Avg100, Avg101);
            double b24 = Math.Max(a24, Avg102);
            double c24 = Math.Min(Avg100, Avg101);
            double d24 = Math.Min(c24, Avg102);
            double e24 = (b24 - d24);
            FGrdMSA[15, 7] = e24.ToString("F2");

            Avg104= Convert.ToDouble(FGrdMSA[11, 8]);
            Avg105 = Convert.ToDouble(FGrdMSA[12, 8]);
            Avg106 = Convert.ToDouble(FGrdMSA[13, 8]);
            Avg107 = (Avg104 + Avg105 + Avg106) / 3;
            FGrdMSA[14, 8] = Avg107.ToString("F2");
            double a25 = Math.Max(Avg100, Avg101);
            double b25 = Math.Max(a25, Avg102);
            double c25 = Math.Min(Avg100, Avg101);
            double d25 = Math.Min(c25, Avg102);
            double e25 = (b25 - d25);
            FGrdMSA[15, 8] = e25.ToString("F2");

            Avg108 = Convert.ToDouble(FGrdMSA[11, 9]);
            Avg109 = Convert.ToDouble(FGrdMSA[12, 9]);
            Avg110 = Convert.ToDouble(FGrdMSA[13, 9]);
            Avg111 = (Avg108 + Avg109 + Avg110) / 3;
            FGrdMSA[14, 9] = Avg111.ToString("F2");
            double a26 = Math.Max(Avg108, Avg109);
            double b26 = Math.Max(a26, Avg110);
            double c26 = Math.Min(Avg108, Avg109);
            double d26 = Math.Min(c26, Avg110);
            double e26 = (b26 - d26);
            FGrdMSA[15, 9] = e26.ToString("F2");

            Avg112 = Convert.ToDouble(FGrdMSA[11, 10]);
            Avg113 = Convert.ToDouble(FGrdMSA[12, 10]);
            Avg114 = Convert.ToDouble(FGrdMSA[13, 10]);
            Avg115 = (Avg112 + Avg113 + Avg114) / 3;
            FGrdMSA[14, 10] = Avg115.ToString("F2");
            double a27 = Math.Max(Avg112, Avg113);
            double b27 = Math.Max(a27, Avg114);
            double c27 = Math.Min(Avg112, Avg113);
            double d27 = Math.Min(c27, Avg114);
            double e27 = (b27 - d27);
            FGrdMSA[15, 10] = e27.ToString("F2");

            Avg116 = Convert.ToDouble(FGrdMSA[11, 11]);
            Avg117 = Convert.ToDouble(FGrdMSA[12, 11]);
            Avg118 = Convert.ToDouble(FGrdMSA[13, 11]);
            Avg119 = (Avg116 + Avg117 + Avg118) / 3;
            FGrdMSA[14, 11] = Avg119.ToString("F2");
            double a28 = Math.Max(Avg116, Avg117);
            double b28 = Math.Max(a28, Avg118);
            double c28 = Math.Min(Avg116, Avg117);
            double d28 = Math.Min(c28, Avg118);
            double e28 = (b28 - d28);
            FGrdMSA[15, 11] = e28.ToString("F2");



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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MSA");
                        FrmV.Show(this);
                    }
                }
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
                    TxtLocationCode.ReadOnly = true;
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("SLocation");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MSA");
                        FrmV.Show(this);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustomerCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    TxtLocationCode.ReadOnly = true;
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("ID");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MSA");
                        FrmV.Show(this);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEnquiryNo_KeyDown(object sender, KeyEventArgs e)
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MSA");
                        FrmV.Show(this);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FGrdEditMSA_Click(object sender, EventArgs e)
        {

        }

        private void TxtApprovedBy_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                Callsearch("ApprovedBy");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MSA");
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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MSA");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }
       

    }
}
