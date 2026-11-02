using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;
using System.IO;

namespace SWOT_MFG
{
    public partial class FrmAPQP : Form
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


        public FrmAPQP()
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

        protected void CodeGen()
        {
            if (BtnSubmit.Text == "&Submit")
            {
                _intIncNo = SW.SWGetMaxCode("Tbl_NPDAPQPHd", "IncNo", "", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, "");
                TxtAEntryNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo));
                TxtAEntryDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                TxtAAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
                SqlConnection con;
                con = SW.SwotConnection();
                DataSet DS = new DataSet();
                SqlDataAdapter SDA = new SqlDataAdapter("select Max(IncNo) IncNo from Tbl_NPDAPQPHd where  AccYear='" + SWOT_MFG.MdlAuto.StrAccYear + "' ", con);
                SDA.Fill(DS, "Tbl_NPDAPQPHd");
                if (DS.Tables[0].Rows.Count > 0)
                {
                    if (DS.Tables[0].Rows[0]["IncNo"] == DBNull.Value)
                    {
                        IncNo = 1;
                    }
                    else
                    {
                        IncNo = Convert.ToInt32(DS.Tables[0].Rows[0]["IncNo"].ToString()) + 1;
                    }
                }
                TxtAEntryNo.Text = Convert.ToString(string.Format("{0:D5}", IncNo));
            }
        }

        public void Callsearch(string _strOpt)
        {
           // String StrSql, Where = "Where";
            switch (_strOpt)
            {
                case "Location":
                    SW.SWComSearch(" Select distinct LocationCode,LocationName from Tbl_Location", "Location", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    //SW.SWComSearch("APQP", "APQPLOCATION", "Location", MdlAuto.StrUserName, "", "", "", "", "", "", "", "");
                    break;
                case "Location1":
                    string str4 = " Select distinct b.LocationCode,a.LocationName from Tbl_Location a,Tbl_NPDAPQPHd b where a.LocationCode=b.LocationCode and AccYear='" + SWOT_MFG.MdlAuto.StrAccYear + "'";


                    if (TxtECustomerCode.Text != "")
                        {
                            str4 = str4 + "and" + " " + "CustomerCode=" + "'" + TxtECustomerCode.Text + "'";
                        }
                        if (TxtEPartNo.Text != "")
                        {
                            str4 = str4 + "and" + " " + "PartNo=" + "'" + TxtEPartNo.Text + "'";
                        }
                        if (TxtAPQP.Text != "")
                        {
                            str4 = str4 + "and" + " " + "APQPNo=" + "'" + TxtAPQP.Text + "'";
                        }

                        SW.SWComSearch(str4, "Location1", "b.LocationCode", "a.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");




                    //SW.SWComSearch(" Select distinct b.LocationCode,a.LocationName from Tbl_Location a,Tbl_NPDAPQPHd b where a.LocationCode=b.LocationCode", "Location", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    //SW.SWComSearch("APQP", "APQPLOCATION", "Location", MdlAuto.StrUserName, "", "", "", "", "", "", "", "");
                    break;

                case "APQPNo":
                    string str1 = " Select distinct APQPNo,APQPDate from  Tbl_NPDAPQPHd where  AccYear='" + SWOT_MFG.MdlAuto.StrAccYear + "' ";


                    if (TxtECustomerCode.Text != "")
                        {
                            str1 = str1 + "and" + " " + "CustomerCode=" + "'" + TxtECustomerCode.Text + "'";
                        }
                        if (TxtEPartNo.Text != "")
                        {
                            str1 = str1 + "and" + " " + "PartNo=" + "'" + TxtEPartNo.Text + "'";
                        }
                        if (TxtELocation.Text != "")
                        {
                            str1 = str1 + "and" + " " + "LocationCode=" + "'" + TxtELocation.Text + "'";
                        }

                        SW.SWComSearch(str1, "APQPNo", "APQPNo", "", this, "where", "APQP No", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");


                    //SW.SWComSearch(" Select distinct APQPNo from  Tbl_NPDAPQPHd ", "APQPNo", "APQPNo", "", this, "", "APQP No", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    //SW.SWComSearch("APQP", "APQPLOCATION", "Location", MdlAuto.StrUserName, "", "", "", "", "", "", "", "");
                    break;

                case "Part":
                    string str2 = " select Distinct PartNo,PartName  From Tbl_NPDAPQPHd where  AccYear='" + SWOT_MFG.MdlAuto.StrAccYear + "'";


                    if (TxtECustomerCode.Text != "")
                        {
                            str2 = str2 + "and" + " " + "CustomerCode=" + "'" + TxtECustomerCode.Text + "'";
                        }
                    if (TxtAPQP.Text != "")
                        {
                            str2 = str2 + "and" + " " + "APQPNo=" + "'" + TxtAPQP.Text + "'";
                        }
                        if (TxtELocation.Text != "")
                        {
                            str2 = str2 + "and" + " " + "LocationCode=" + "'" + TxtELocation.Text + "'";
                        }

                        SW.SWComSearch(str2, "Part", "PartNo", "PartName", this, "where", "Part No", "Part Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");





                    //SW.SWComSearch("select Distinct PartNo,PartName  From Tbl_NPDAPQPHd", "Part", "PartNo", "PartName", this, "", "Part No", "Part Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    //SW.SWComSearch("select Distinct PartNo,PartName  From Tbl_NPDAPQPHd Union all select Distinct ItemCode,ItemName  From Tbl_ItemHd where Category ='Finished Goods'", "Part", "PartNo", "PartName", this, "", "Part No", "Part Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                //case "Part1":
                //    SW.SWComSearch("select distinct PartNo,PartName from Tbl_PartMaster  where PartType='Part'", "Part1", "PartNo", "PartName", this, "where", "Part No", "Part Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                //    //SW.SWComSearch("select Distinct PartNo,PartName  From Tbl_NPDAPQPHd Union all select Distinct ItemCode,ItemName  From Tbl_ItemHd where Category ='Finished Goods'", "Part", "PartNo", "PartName", this, "", "Part No", "Part Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                //    break;
                case "Part1":
                    SW.SWComSearch("select distinct PartNo,PartName from Tbl_NPDCFTHd where PartNo not in (select distinct a.PartNo from Tbl_NPDAPQPHd a where PartNo=a.PartNo)", "Part1", "PartNo", "PartName", this, "where", "Part No", "Part Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    //SW.SWComSearch("select Distinct PartNo,PartName  From Tbl_NPDAPQPHd Union all select Distinct ItemCode,ItemName  From Tbl_ItemHd where Category ='Finished Goods'", "Part", "PartNo", "PartName", this, "", "Part No", "Part Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                case "Customer":
                    string str3 = " select Distinct CustomerCode,CustomerName  From Tbl_NPDAPQPHd where  AccYear='" + SWOT_MFG.MdlAuto.StrAccYear + "' ";


                    if (TxtEPartNo.Text != "")
                    {
                        str3 = str3 + "and" + " " + "PartNo=" + "'" + TxtEPartNo.Text + "'";
                    }
                    if (TxtAPQP.Text != "")
                        {
                            str3 = str3 + "and" + " " + "APQPNo=" + "'" + TxtAPQP.Text + "'";
                        }
                        if (TxtELocation.Text != "")
                        {
                            str3 = str3 + "and" + " " + "LocationCode=" + "'" + TxtELocation.Text + "'";
                        }

                        SW.SWComSearch(str3, "Customer", "CustomerCode", "CustomerName", this, "where", "Customer Code", "Customer Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");




                    //SW.SWComSearch("select Distinct CustomerCode,CustomerName  From Tbl_NPDAPQPHd", "Customer", "CustomerCode", "CustomerName", this, "", "Customer Code", "Customer Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "Responsibility":
                    SW.SWComSearch("select Distinct EmployeeCode,EmployeeName  From Tbl_EmployeeMaster", "Responsibility", "EmployeeCode", "EmployeeName", this, "", "Employee Code", "Employee Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "Activity":
                    SW.SWComSearch("select Distinct ActivityCode,ActivityName  From Tbl_NPDActivity", "Activity", "ActivityCode", "ActivityName", this, "", "Activity Code", "Activity Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "Customer1":
                    SW.SWComSearch("select Distinct CustomerCode,CustomerName From Tbl_NPDCFTHd where PartNo='" + TxtAPartNo.Text + "'", "Customer1", "CustomerCode", "CustomerName", this, "where", "Customer Code", "Customer Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "Activities":
                    //SW.SWComSearch("select Distinct APQPCode,APQPName  From Tbl_APQPMaster", "Activities", "APQPCode", "APQPName", this, "", "APQP Code", "APQP Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    SW.SWComSearch("select Distinct Activities  From Tbl_NPDAPQPdt", "Activities", "Activities", "", this, "", "Activities", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                 
                    break;

                case "Responsibilities":
                    SW.SWComSearch("select Distinct Responsibilities From Tbl_NPDCFTDt a,Tbl_NPDCFTHd b WHERE a.CFTNo=b.CFTNo and b.PartNo='" + TxtAPartNo.Text + "'", "Responsibilities", "Responsibilities", "", this, "WHERE", "Responsibilities", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "ApprovedBy":
                    SW.SWComSearch("select distinct EmployeeCode,EmployeeName from Tbl_EmployeeMaster ", "ApprovedBy", "EmployeeCode", "EmployeeName", this, "", "Employee Code", "Employee Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            int selectedRow = FlexGrdAAPQP.Row;
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "Location":
                    TxtALocationCode.Text = FrmView.listvar;
                    TxtALocationName.Text = FrmView.ListSubVar;
                    
                    break;

                case "APQPNo":
                    TxtAPQP.Text = FrmView.listvar;
                   break;

                case "Part":
                    TxtEPartNo.Text = FrmView.listvar;
                    TxtEPartName.Text = FrmView.ListSubVar;
                    break;
                case "Part1":
                    TxtAPartNo.Text = FrmView.listvar;
                    TxtAPartName.Text = FrmView.ListSubVar;
                    break;

                case "Customer":
                    TxtECustomerCode.Text = FrmView.listvar;
                    TxtECustomerName.Text = FrmView.ListSubVar;
                    break;
                case "Customer1":
                    TxtACustomerCode.Text = FrmView.listvar;
                    TxtACustomerName.Text = FrmView.ListSubVar;
                    break;
                case "Location1":
                    TxtELocation.Text = FrmView.listvar;
                    TxtELocationName.Text = FrmView.ListSubVar;
                    break;

                case "Activities":
                    FlexGrdAAPQP[selectedRow, 3] = FrmView.ListSubVar;
                    break;

                case "ApprovedBy":
                    TxtApprovedBy.Text = FrmView.ListSubVar;
                    //TxtCustomerName.Text = FrmView.ListSubVar;
                    break;


                case "Responsibilities":
                    FlexGrdAAPQP[selectedRow, 6] = FrmView.listvar;
                    break;

                //case "Responsibility":
                    
                //    //if (SW.SWFlexGridCheckReapted(FlexGrdAAPQP, FrmView.listvar,1))
                //        //{
                //            FlexGrdAAPQP[selectedRow, 8] = FrmView.listvar;
                //            FlexGrdAAPQP[selectedRow, 9] = FrmView.ListSubVar;
                //        //}
                //        //else
                //        //{
                //        //    MessageBox.Show("This Activity are Already Exist", SW.strCompanyName);    
                //        //}
                //    break;

                //case "Activity":
                //    if (SW.SWFlexGridCheckReapted(FlexGrdAAPQP, FrmView.listvar, 2))
                //    {

                //            FlexGrdAAPQP[ 1, 1] = FrmView.listvar;
                //            //FlexGrdAAPQP[selectedRow, 2] = FrmView.ListSubVar;
                        
                //    }
                //    else
                //    {
                //        MessageBox.Show("This Activity are Already Exist", SW.strCompanyName);
                //    }
                //    break;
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

        private void InsertTable(String FlagType)
        {
            if (StrAction == "Save")
            {
                CodeGen();
            }
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();

            string com = TxtAEntryNo.Text + "/" + TxtAAccYear.Text;
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("APQPNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("Activities", typeof(string)));
            DtData.Columns.Add(new DataColumn("PlanStartDt", typeof(string)));
            DtData.Columns.Add(new DataColumn("PlanEndDt", typeof(string)));
            DtData.Columns.Add(new DataColumn("ActualStartDt", typeof(string)));
            DtData.Columns.Add(new DataColumn("ActualEndDt", typeof(string)));
            DtData.Columns.Add(new DataColumn("Status", typeof(string)));
            DtData.Columns.Add(new DataColumn("Responsibility", typeof(string)));
            DtData.Columns.Add(new DataColumn("Remarks", typeof(string)));
            DtData.Columns.Add(new DataColumn("Type", typeof(string)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));

            for (int i = 0; i < FlexGrdAAPQP.Rows.Count - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["APQPNo"] = Convert.ToString(com);
                DRow["Type"] = Convert.ToString(FlexGrdAAPQP[i + 1, 2]);
                DRow["Activities"] = Convert.ToString(FlexGrdAAPQP[i + 1, 3]);
                DRow["PlanStartDt"] = Convert.ToString(FlexGrdAAPQP[i + 1, 4]);
                DRow["PlanEndDt"] = Convert.ToString(FlexGrdAAPQP[i + 1, 5]);
                DRow["Responsibility"] = Convert.ToString(FlexGrdAAPQP[i + 1, 6]);
                DRow["ActualStartDt"] = Convert.ToString(FlexGrdAAPQP[i + 1, 7]);
                DRow["ActualEndDt"] = Convert.ToString(FlexGrdAAPQP[i + 1, 8]);
                DRow["Status"] = Convert.ToString(FlexGrdAAPQP[i + 1, 9]);
               DRow["Remarks"] = Convert.ToString(FlexGrdAAPQP[i + 1, 12]);
               
              DRow["SINO"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }

            String IncNo1;

            IncNo1 = TxtAEntryNo.Text.Substring(0, 5);

            DtInsert = BL.InsertNPDAPQPNew(com.ToString(), (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), TxtALocationCode.Text, TxtAAccYear.Text, IncNo1, TxtACustomerCode.Text, TxtACustomerName.Text,
            TxtAPartNo.Text, TxtAPartName.Text, SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), FlagType, DtAllocate,
            TxtApprovedBy.Text,TxtPreparedBy.Text);

            StrErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                DtData.Rows.Clear();
                FlexGrdAAPQP.Rows.Count = 1;
                FlexGrdAAPQP.Rows.Count = 2;
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("NPD", "APQP");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
             // FillGrid();
                SW.AccyearValidation(TxtFromDt, TxtToDt, DTPFromDt, DTPToDt);
                TxtToDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                CodeGen();
                TxtPreparedBy.Text = MdlAuto.StrUserName;
                
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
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
            finally
            {
                //TheReader.Close();
                //con.Close();
                //TxtSEmployeeCode.Focus();
            }
        }


        private void FillGrid()
        {
            DataTable Filldt = new DataTable();
            FlexGrdAAPQP.Rows.Count = 1;

            sShow();
            Filldt = BL.selectNPDAPQP("", "", MdlAuto.StrAccYear, "", "", "", "", "FillGrid");


            //FlexGrdAAPQP.Rows.Count = 1;
            if (Filldt.Rows.Count > 0)
            {
                for (int i = 0; i < Filldt.Rows.Count; i++)
                {
                    FGrdEAPQP.Rows.Add();
                    FGrdEAPQP[i + 1, 0] = Filldt.Rows[i]["RowNumber"].ToString();
                    FGrdEAPQP[i + 1, 1] = Filldt.Rows[i]["LocationCode"].ToString();
                    FGrdEAPQP[i + 1, 2] = Filldt.Rows[i]["APQPNo"].ToString();
                    FGrdEAPQP[i + 1, 3] = Convert.ToDateTime(Filldt.Rows[i]["APQPDate"]).ToString("dd/MM/yyyy");
                   FGrdEAPQP[i + 1, 4] = Filldt.Rows[i]["PartNo"].ToString();
                   FGrdEAPQP[i + 1, 5] = Filldt.Rows[i]["PartName"].ToString();
                   // FGrdEAPQP[i + 1, 5] = SW.SWGet_Name("PartName", "Tbl_PartMaster", "PartNo", Filldt.Rows[i]["PartNo"].ToString());
                    FGrdEAPQP[i + 1, 6] = Filldt.Rows[i]["CustomerCode"].ToString();
                    //FGrdEAPQP[i + 1, 7] = SW.SWGet_Name("CustomerName", "Tbl_NPDAPQPHd", "CustomerCode", Filldt.Rows[i]["CustomerCode"].ToString());
                    FGrdEAPQP[i + 1, 7] = Filldt.Rows[i]["CustomerName"].ToString();
                    //FlexGrdEAPQP[i + 1, 7] = Filldt.Rows[i]["LocationCode"].ToString();
                    //FlexGrdEAPQP[i + 1, 8] = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", Filldt.Rows[i]["LocationCode"].ToString());

                }
                SW.SWRowHeaderNoComp(FGrdEAPQP);
            }
        }

        private void TxtAAccYear_KeyDown(object sender, KeyEventArgs e)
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

        private void TxtAAccYear_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtAEntryDate_KeyDown(object sender, KeyEventArgs e)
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

        private void TxtAEntryDate_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtALocationName_KeyDown(object sender, KeyEventArgs e)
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

        private void TxtALocationName_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtALocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "APQP");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtAEntryDate_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(label41, LblDate, 0);
                LblDate.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtAEntryDate_Leave(object sender, EventArgs e)
        {
            try
            {
                LblDate.Visible = false;
                if (TxtAEntryDate.Text != "")
                {
                    if (TxtAEntryDate.Text.Length < 10)
                    {
                        SW.IsDate(TxtAEntryDate.Text);
                        TxtAEntryDate.Clear();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }


        private void GrdType_MouseClick(object sender, MouseEventArgs e)
        {
            try
            {
                int selectedRow = FGrdEAPQP.Row;
                if (FGrdEAPQP.MouseRow > 0)
                {
                    if (selectedRow >= 1)
                    {
                        if (Convert.ToString(FGrdEAPQP[selectedRow, 1]) != "")
                        {
                            if (FGrdEAPQP.ColSel == 8)
                            {
                                StrAction = "Update";
                                BtnSubmit.Text = "&Update";
                                string sp = (Convert.ToString(FGrdEAPQP[selectedRow, 1]));
                                string[] sps;
                                sps = sp.Split("/".ToCharArray());
                                TxtAEntryNo.Text = sps[0];
                                TxtAAccYear.Text = sps[1];
                                DisplayHeaderTable(Convert.ToString(FGrdEAPQP[selectedRow, 1]));
                                DisplayDtTable(Convert.ToString(FGrdEAPQP[selectedRow, 1]));
                                TbCtrlAPQP.SelectedTab = Add;
                                TxtAPartNo.Focus();
                                SW.SWFormButtonStatus(this, "Update");
                                TxtPreparedBy.Text = MdlAuto.StrUserName;
                            }
                            else if (FGrdEAPQP.ColSel == 6)
                            {
                                StrAction = "Delete";
                                string APQPNo = Convert.ToString(FGrdEAPQP[selectedRow, 1]);
                                string TblAPQPNo = SW.SWGet_Name("APQPNo", "Tbl_NPDAPQPHd", "APQPNo", APQPNo);
                                if (APQPNo == TblAPQPNo)
                                {
                                    //if (SW.ChkReverseData("This DC No", "Tbl_InvoiceDt1", "DCNo", Convert.ToString(FlexGrdEAPQP[selectedRow, 1]), "", "", "Invoice"))
                                    // {
                                    if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                    {
                                        DataTable DeleteDtData = new DataTable();
                                        string sp = (Convert.ToString(FGrdEAPQP[selectedRow, 1]));
                                        string[] sps;
                                        sps = sp.Split("/".ToCharArray());
                                        TxtAEntryNo.Text = sps[0];
                                        TxtAAccYear.Text = sps[1];
                                        DisplayHeaderTable(Convert.ToString(FGrdEAPQP[selectedRow, 1]));
                                        DisplayDtTable(Convert.ToString(FGrdEAPQP[selectedRow, 1]));
                                        ChangeRecord(StrAction);
                                        ClearControl();
                                        FillGrid();
                                        StrAction = "Save";
                                        SW.SWFormButtonStatus(this, "Save");
                                        FillGrid();
                                        TxtPreparedBy.Text = MdlAuto.StrUserName;
                                    }
                                    //}
                                }
                                else
                                {
                                    MessageBox.Show("This Entry Already Deleted", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                    FillGrid();
                                    StrAction = "Save";
                                    SW.SWFormButtonStatus(this, "Save");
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

        public void DisplayDtTable(string EntryNo)
        {

            DataTable DT = new DataTable();
            FlexGrdAAPQP.Rows.Count = 1;
            DT = BL.selectNPDAPQP("", EntryNo,"", "", "", "", "", "SelectDt");
            for (int i = 0; i < DT.Rows.Count; i++)
            {
                FlexGrdAAPQP.Rows.Add();
                FlexGrdAAPQP[i + 1, 2] = DT.Rows[i]["Type"].ToString();
                FlexGrdAAPQP[i + 1, 3] = DT.Rows[i]["Activities"].ToString();
                FlexGrdAAPQP[i + 1, 4] = DT.Rows[i]["PlanStartDt"].ToString();
                FlexGrdAAPQP[i + 1, 5] = DT.Rows[i]["PlanEndDt"].ToString();
                FlexGrdAAPQP[i + 1, 6] = DT.Rows[i]["Responsibility"].ToString();
                FlexGrdAAPQP[i + 1, 7] = DT.Rows[i]["ActualStartDt"].ToString();
                FlexGrdAAPQP[i + 1, 8] = DT.Rows[i]["ActualEndDt"].ToString();
                FlexGrdAAPQP[i + 1, 9] = DT.Rows[i]["Status"].ToString();
                FlexGrdAAPQP[i + 1, 12] = DT.Rows[i]["Remarks"].ToString();
               
                SW.SWRowHeaderNocomp(FlexGrdAAPQP);
            }


        }

        public void DisplayHeaderTable(String EntryNo)
        {
            try
            {
                DataTable DS = new DataTable();
                DS = BL.selectNPDAPQP("", EntryNo, "", "", "", "", "", "SelectHd");
                if (DS.Rows.Count > 0)
                {
                    //TxtAEntryNo.Text = DS.Rows[0]["APQPNo"].ToString();
                    TxtAAccYear.Text = DS.Rows[0]["AccYear"].ToString();
                    if (Convert.ToString(DS.Rows[0]["APQPDate"]) == "")
                    {
                        TxtAEntryDate.Text = "";
                    }
                    else
                    {
                        TxtAEntryDate.Text = (Convert.ToDateTime(DS.Rows[0]["APQPDate"]).ToString("dd/MM/yyyy"));
                    }
                    TxtACustomerCode.Text = DS.Rows[0]["CustomerCode"].ToString();
                    TxtACustomerName.Text = DS.Rows[0]["CustomerName"].ToString();
                    TxtAPartNo.Text = DS.Rows[0]["PartNo"].ToString();
                    TxtAPartName.Text = DS.Rows[0]["PartName"].ToString();
                    TxtALocationCode.Text = DS.Rows[0]["LocationCode"].ToString();
                    TxtALocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", DS.Rows[0]["LocationCode"].ToString());
                    TxtPreparedBy.Text = DS.Rows[0]["PreparedBy"].ToString();
                    TxtApprovedBy.Text = DS.Rows[0]["ApprovedBy"].ToString();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void ClearControl()
        {
            TxtALocationCode.Clear();
            TxtALocationName.Clear();
            TxtAEntryNo.Clear();
            TxtAEntryDate.Clear();
            TxtAPartNo.Clear();
            TxtAPartName.Clear();
            TxtACustomerCode.Clear();
            TxtACustomerName.Clear();
            TxtAAccYear.Clear();
            TxtFromDt.Clear();
            TxtToDt.Clear();
        }

        private void sShow()
        {
            //if (TxtELocation.Text == "")
            //{
            //    TxtELocation.ForeColor = Color.Gray;
            //    TxtELocation.Text = "Press F1 For Choose";
            //    this.TxtELocation.Leave += new System.EventHandler(this.TxtELocation_Leave);
            //    this.TxtELocation.Enter += new System.EventHandler(this.TxtELocation_Enter);
            //}
            //if (TxtEPartNo.Text == "")
            //{
            //    TxtEPartNo.ForeColor = Color.Gray;
            //    TxtEPartNo.Text = "Press F1 For Choose";
            //    this.TxtEPartNo.Leave += new System.EventHandler(this.TxtEPartNo_Leave);
            //    this.TxtEPartNo.Enter += new System.EventHandler(this.TxtEPartNo_Enter);
            //}
            //if (TxtECustomerCode.Text == "")
            //{
            //    TxtECustomerCode.ForeColor = Color.Gray;
            //    TxtECustomerCode.Text = "Press F1 For Choose";
            //    this.TxtECustomerCode.Leave += new System.EventHandler(this.TxtECustomerCode_Leave);
            //    this.TxtECustomerCode.Enter += new System.EventHandler(this.TxtECustomerCode_Enter);
            //}
        }

        private void FrmAPQP_Activated(object sender, EventArgs e)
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

        private void FrmAPQP_FormClosing(object sender, FormClosingEventArgs e)
        {
            e.Cancel = true;
            SW.SetFunctionalrights("NPD", "APQP");
            SW.SWCallSave(this, "EXIT");
            SW.SWFormButtonStatus(this, "Exit");
        }

        private void FrmAPQP_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar == 13)
            {
                SW.SWFormKeyPress(this, e.KeyChar);
            }
            SW.EscapeEvent(this, e);
        }


        private void TxtELocation_Leave(object sender, EventArgs e)
        {
            //if (TxtELocation.Text.Length == 0)
            //{
            //    TxtELocation.Text = "Press F1 For Choose";
            //    TxtELocation.ForeColor = Color.Gray;
            //}

        }

        private void TxtELocation_Enter(object sender, EventArgs e)
        {
            //if (TxtELocation.Text.Length == 0)
            //{
            //    TxtELocation.Text = "Press F1 For Choose";
            //    TxtELocation.ForeColor = Color.Gray;
            //}

        }

        private void TxtEPartNo_Leave(object sender, EventArgs e)
        {
            //if (TxtEPartNo.Text.Length == 0)
            //{
            //    TxtEPartNo.Text = "Press F1 For Choose";
            //    TxtEPartNo.ForeColor = Color.Gray;
            //}

        }

        private void TxtEPartNo_Enter(object sender, EventArgs e)
        {
            //if (TxtEPartNo.Text.Length == 0)
            //{
            //    TxtEPartNo.Text = "Press F1 For Choose";
            //    TxtEPartNo.ForeColor = Color.Gray;
            //}

        }

        private void TxtECustomerCode_Enter(object sender, EventArgs e)
        {
            //if (TxtECustomerCode.Text.Length == 0)
            //{
            //    TxtECustomerCode.Text = "Press F1 For Choose";
            //    TxtECustomerCode.ForeColor = Color.Gray;
            //}
        }

        private void TxtECustomerCode_Leave(object sender, EventArgs e)
        {
        //    if (TxtECustomerCode.Text.Length == 0)
        //    {
        //        TxtECustomerCode.Text = "Press F1 For Choose";
        //        TxtECustomerCode.ForeColor = Color.Gray;
        //    }
        }

        private void BtnGet_Click(object sender, EventArgs e)
        {
            SFill("Process");
            ClearControl();
            sShow();
        }

        private void SFill(String Event)
        {
            DataTable Filldt = new DataTable();
            FGrdEAPQP.Rows.Count = 1;

            Filldt = BL.selectNPDAPQP(TxtELocation.Text, TxtAPQP.Text, MdlAuto.StrAccYear, TxtEPartNo.Text, TxtECustomerCode.Text, TxtFromDt.Text, TxtToDt.Text, "Get");
            if (Filldt.Rows.Count > 0)
            {
                for (int i = 0; i < Filldt.Rows.Count; i++)
                {
                    FGrdEAPQP.Rows.Add();
                    FGrdEAPQP[i + 1, 1] = Filldt.Rows[i]["LocationCode"].ToString();
                    FGrdEAPQP[i + 1, 2] = Filldt.Rows[i]["APQPNo"].ToString();
                    FGrdEAPQP[i + 1, 3] = Convert.ToDateTime(Filldt.Rows[i]["APQPDate"]).ToString("dd/MM/yyyy");
                    FGrdEAPQP[i + 1, 4] = Filldt.Rows[i]["PartNo"].ToString();
                    FGrdEAPQP[i + 1, 5] = Filldt.Rows[i]["PartName"].ToString();
                    FGrdEAPQP[i + 1, 6] = Filldt.Rows[i]["CustomerCode"].ToString();
                    FGrdEAPQP[i + 1, 7] = Filldt.Rows[i]["CustomerName"].ToString();
                 

                }
                SW.SWRowHeaderNocomp(FGrdEAPQP);

            }
        }

        private void DTPFromDt_ValueChanged(object sender, EventArgs e)
        {
            if (DTPFromDt.Text != "")
            {
                TxtFromDt.Text = Convert.ToDateTime(DTPFromDt.Text).ToString("dd/MM/yyyy");
            }
        }

        private void DTPToDt_ValueChanged(object sender, EventArgs e)
        {
            if (DTPToDt.Text != "")
            {
                TxtToDt.Text = Convert.ToDateTime(DTPToDt.Text).ToString("dd/MM/yyyy");
            }
        }

        private void BtnShow_Click(object sender, EventArgs e)
        {
            sShow();
            SFill("Show");
            SW.AccyearValidation(TxtFromDt, TxtToDt, DTPFromDt, DTPToDt);
            DTPFromDt.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));

        }

        private void button1_Click(object sender, EventArgs e)
        {
            ClearControl();
        }
        

        private void TxtELocation_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Location1");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "APQP");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtELocation_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
            {
                Callsearch("Location1");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "APQP");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

        private void TxtEPartNo_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Part");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "APQP");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtEPartNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
            {
                Callsearch("Part");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "APQP");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

        private void TxtECustomerCode_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Customer");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "APQP");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtECustomerCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            //if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
            //{
            //    Callsearch("Customer");
            //    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "APQP");
            //    FrmV.ShowDialog(this);
            //    e.Handled = true;
            //}
        }

        private void TbCtrlAPQP_Click(object sender, EventArgs e)
        {

        }

        private void TbCtrlAPQP_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (TbCtrlAPQP.SelectedTab.Text == "Edit")
            {

                if (Convert.ToDouble(FGrdEAPQP.Rows.Count) > 1)
                {
                    SW.AccyearValidation(TxtFromDt, TxtToDt, DTPFromDt, DTPToDt);
                    DTPFromDt.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
                    sShow();
                    FillGrid();
                    TxtPreparedBy.Text = MdlAuto.StrUserName;
                }

                //else
                //{
                //    FillGrid();
                //    TxtPageNo.ReadOnly = true;
                //    CmbPageSize.SelectedIndex = 0;
                //    this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                //    Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                //    TxtPageNo.Text = "1";
                //    BtnFirst.Visible = false;
                //    BtnLast.Visible = false;
                //    BtnPrevious.Visible = false;
                //    BtnNext.Visible = false;
                //    SW.AccyearValidation(TxtFrom, TxtTo, DTP3, DTP4);
                //    DTP3.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
                //    filter();
                //    CmbIndentType.Enabled = true;
                //}
            }
            else
            {

                if (StrAction == "Cancel")
                {
                    int Currentrow = FlexGrdAAPQP.Row;

                    //StrAction = "Save";
                    // BtnSubmit.Text = "&Submit";

                    // txtPrepare.Text = MdlAuto.StrUserName;

                    if (BtnSubmit.Text == "&Submit")
                    {
                        textreadonly(TxtALocationCode, TxtAPartNo, "add");
                    }
                }
            }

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

        private void TxtALocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "APQP");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }

        }

        private void TxtALocationCode_Enter(object sender, EventArgs e)
        {
            ////if (TxtALocationCode.Text.Length == 0)
            ////{
            ////    TxtALocationCode.Text = "Press F1 For Choose";
            ////    TxtALocationCode.ForeColor = Color.Gray;
            ////}

        }

        private void TxtALocationCode_Leave(object sender, EventArgs e)
        {
            //if (TxtALocationCode.Text.Length == 0)
            //{
            //    TxtALocationCode.Text = "Press F1 For Choose";
            //    TxtALocationCode.ForeColor = Color.Gray;
            //}

        }

        private void TxtAPartNo_Leave(object sender, EventArgs e)
        {
            LblHelp.Visible = false;
        }

        private void TxtAPartNo_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Part1");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "APQP");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtAPartNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            //if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
            //{
            //    Callsearch("Customer");
            //    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "APQP");
            //    FrmV.ShowDialog(this);
            //    e.Handled = true;
            //}
        }

        private void TxtAPartNo_Enter(object sender, EventArgs e)
        {
            SW.VisibleF1Hlp(label2, LblHelp, 0);
            label2.Visible = true;
        }

        private void TxtACustomerCode_Enter(object sender, EventArgs e)
        {
            SW.VisibleF1Hlp(TxtACustomerCode, label4, 0);
            label4.Visible = true;
        }

        private void TxtACustomerCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            //if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
            //{
            //    Callsearch("Customer");
            //    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "APQP");
            //    FrmV.ShowDialog(this);
            //    e.Handled = true;
            //}
        }

        private void TxtACustomerCode_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Customer1");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "APQP");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtACustomerCode_Leave(object sender, EventArgs e)
        {
            LblHelp.Visible = true;
        }

        private void TxtALocationCode_TextChanged(object sender, EventArgs e)
        {

        }

        private void FrmAPQP_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                TxtALocationCode.Focus();
                CodeGen();
                SW.SWRowHeaderNocomp(FlexGrdAAPQP);
                SW.SWRowHeaderNocomp(FGrdEAPQP);
                SW.SetFunctionalrights("NPD", "APQP");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                int CurrentRow = FlexGrdAAPQP.Row;
                FlexGrdAAPQP[CurrentRow, 9] = "Pending";
                // FillGrid();
                TxtALocationCode.Focus();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtAPartNo_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtALocationCode_MouseDoubleClick(object sender, MouseEventArgs e)
        {
        //    Callsearch("Location");
        //    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "APQP");
        //    FrmV.ShowDialog(this);
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    SW.SetFunctionalrights("NPD", "APQP");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    FlexGrdAAPQP.Rows.Count = 1;
                    FlexGrdAAPQP.Rows.Count = 2;
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtALocationCode, TxtALocationName);
                    CodeGen();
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

        private void FlexGrdAAPQP_KeyDown(object sender, KeyEventArgs e)
        {
            int selectedRow = FlexGrdAAPQP.Row;

            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
            }
            if (e.KeyCode == Keys.F1)
            {
                if (FlexGrdAAPQP.ColSel == 3)
                {
                    if(Convert.ToString(FlexGrdAAPQP[selectedRow, 2]) == "Activity")
                    {

                        FlexGrdAAPQP.Cols[3].AllowEditing = false;
                        Callsearch("Activities");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "APQP");
                    FrmV.Show(this);
                    }
                    else
                    {
                        FlexGrdAAPQP.Cols[3].AllowEditing = true;
                    }
                }

                else if (FlexGrdAAPQP.ColSel == 6)
                {

                    Callsearch("Responsibilities");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "APQP");
                    FrmV.Show(this);
                }
            }
            //int keyCode = (int)Keys.F1;
            //if (e.KeyCode == Keys.Enter)
            //{
            //    e.SuppressKeyPress = true;
            //    SW.SWFlexLastColRowGen(FlexGrdAAPQP, FlexGrdAAPQP.Cols.Count, 13);
            //}
           
            if (e.KeyCode == Keys.F2)
            {
                if (MessageBox.Show("Do you want to Delete the Row?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    SW.C1RowDelete(FlexGrdAAPQP);
                }
            }

            if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(FlexGrdAAPQP);

            }
            SW.SWRowHeaderNocomp(FlexGrdAAPQP);
        }

        private void FlexGrdAAPQP_DoubleClick(object sender, EventArgs e)
        {
            int selectedRow = FlexGrdAAPQP.Row;
            //int CurrentRow = FlexGrdAAPQP.Row;

            if (FlexGrdAAPQP.ColSel == 3)
            {
                if (Convert.ToString(FlexGrdAAPQP[selectedRow, 2]) == "Activity")
                {

                    FlexGrdAAPQP.Cols[3].AllowEditing = false;
                    Callsearch("Activities");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "APQP");
                    FrmV.Show(this);
                }
                else
                {
                    FlexGrdAAPQP.Cols[3].AllowEditing = true;
                }
            }



            else if (FlexGrdAAPQP.ColSel == 6)
            {

                Callsearch("Responsibilities");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "APQP");
                FrmV.Show(this);


            }
            //    if (FlexGrdAAPQP.ColSel == 2)
            //    {
            //        {
            //            Callsearch("Activity");
            //            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "APQP");
            //            FrmV.ShowDialog(this);
            //        }
            //    }
            //    else if (FlexGrdAAPQP.ColSel == 9)
            //    {
            //        {
            //            Callsearch("Responsibility");
            //            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "APQP");
            //            FrmV.ShowDialog(this);
            //        }
            //    }
            //    else
            //    {
            //        MessageBox.Show("Please Select Activity and Responsibility");
            //    }
        }
        private void stringcheck()
        {
            //for (int i = 0; i < FlexGrdAAPQP.Rows.Count - 1; i++)
            //{
            //    if (FlexGrdAAPQP[i, 4].ToString() == "" || FlexGrdAAPQP[i, 4].ToString() == null)
            //    {
            //        FlexGrdAAPQP[i, 4] = "";
            //    }
            //}
        }

        private void FlexGrdAAPQP_LeaveCell(object sender, EventArgs e)
        {
            stringcheck();
            DateTime a, b;
            int selectedRow = FlexGrdAAPQP.Row;
            if (FlexGrdAAPQP.ColSel == 3 || FlexGrdAAPQP.ColSel == 4 || FlexGrdAAPQP.ColSel == 5)
            {
                ////if (FlexGrdAAPQP[selectedRow, 3].ToString() != "" && FlexGrdAAPQP[selectedRow, 4].ToString() != "")
                //{
                //    //a = Convert.ToDateTime(FlexGrdAAPQP[selectedRow, 3]);

                //    //b = Convert.ToDateTime(FlexGrdAAPQP[selectedRow, 4]);

                //    //if (a > b) 
                //    ////if ((Convert.ToDateTime(FlexGrdAAPQP[selectedRow, 3]).ToString("dd/MM/yyyy").Length) < 10)
                //    //{
                //    //    MessageBox.Show("Invalid Date", SW.strCompanyName);
                //    //    FlexGrdAAPQP[selectedRow, 3] = "";
                //    //}
                //    //else 
                //    if ((Convert.ToDateTime(FlexGrdAAPQP[selectedRow, 3]).ToString("dd/MM/yyyy").Length) < 10 && (Convert.ToDateTime(FlexGrdAAPQP[selectedRow, 4]).ToString("dd/MM/yyyy").Length) < 10)
                //    {
                //        //MessageBox.Show("Invalid Date", SW.strCompanyName);
                //        //FlexGrdAAPQP[selectedRow, 4] = "";
                //        FlexGrdAAPQP[selectedRow, 4] = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                //        if (SW.EntryDtChk("Plan Start Date", Convert.ToDateTime(FlexGrdAAPQP[selectedRow, 3]), Convert.ToDateTime(FlexGrdAAPQP[selectedRow, 4]), "Plan End Date") == false)
                //        {
                //            FlexGrdAAPQP[selectedRow, 4] = "";
                //        }
                //    }

                //    //FlexGrdAAPQP[selectedRow, 4] = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");

                //    if ((Convert.ToDateTime(FlexGrdAAPQP[selectedRow, 3]).ToString("dd/MM/yyyy").Length) == 10 && (Convert.ToDateTime(FlexGrdAAPQP[selectedRow, 4]).ToString("dd/MM/yyyy").Length) == 10 )
                //    {
                //        //MessageBox.Show("Invalid Date", SW.strCompanyName);
                //        //FlexGrdAAPQP[selectedRow, 4] = "";
                //        //FlexGrdAAPQP[selectedRow, 4] = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");

                //        if (SW.EntryDtChk("Plan Start Date", Convert.ToDateTime(FlexGrdAAPQP[selectedRow, 3]), Convert.ToDateTime(FlexGrdAAPQP[selectedRow, 4]), "Plan End Date") == false)
                //        {
                //            FlexGrdAAPQP[selectedRow, 4] = "";
                //        }
                //    }
                //}

                if (!string.IsNullOrEmpty(Convert.ToString(FlexGrdAAPQP[selectedRow, 4])))
                {
                    if (!string.IsNullOrEmpty(Convert.ToString(FlexGrdAAPQP[selectedRow, 5])))
                    {
                        a = Convert.ToDateTime(FlexGrdAAPQP[selectedRow, 4]);

                        b = Convert.ToDateTime(FlexGrdAAPQP[selectedRow, 5]);

                        if (a > b)
                        //if ((Convert.ToDateTime(FlexGrdAAPQP[selectedRow, 3]).ToString("dd/MM/yyyy").Length) < 10)
                        {
                            MessageBox.Show("Invalid Date", SW.strCompanyName);
                            FlexGrdAAPQP[selectedRow, 5] = "";
                        }
                    }
                }
            }
            if (FlexGrdAAPQP.ColSel == 4 || FlexGrdAAPQP.ColSel == 5 || FlexGrdAAPQP.ColSel == 7 || FlexGrdAAPQP.ColSel == 8)
            {

                if (!string.IsNullOrEmpty(Convert.ToString(FlexGrdAAPQP[selectedRow, 7])))
                {
                    if (!string.IsNullOrEmpty(Convert.ToString(FlexGrdAAPQP[selectedRow, 8])))
                    {
                        a = Convert.ToDateTime(FlexGrdAAPQP[selectedRow, 7]);

                        b = Convert.ToDateTime(FlexGrdAAPQP[selectedRow, 8]);

                        if (a > b)
                        //if ((Convert.ToDateTime(FlexGrdAAPQP[selectedRow, 3]).ToString("dd/MM/yyyy").Length) < 10)
                        {
                            MessageBox.Show("Invalid Date", SW.strCompanyName);
                            FlexGrdAAPQP[selectedRow, 8] = "";
                        }
                    }
                }
            }




                if (FlexGrdAAPQP.ColSel == 4 || FlexGrdAAPQP.ColSel == 5 || FlexGrdAAPQP.ColSel == 7 || FlexGrdAAPQP.ColSel == 8)
                {

                    if (!string.IsNullOrEmpty(Convert.ToString(FlexGrdAAPQP[selectedRow, 4])))
                    {
                        if (!string.IsNullOrEmpty(Convert.ToString(FlexGrdAAPQP[selectedRow, 7])))
                        {
                            a = Convert.ToDateTime(FlexGrdAAPQP[selectedRow, 4]);

                            b = Convert.ToDateTime(FlexGrdAAPQP[selectedRow, 7]);

                            if (a > b)
                            //if ((Convert.ToDateTime(FlexGrdAAPQP[selectedRow, 3]).ToString("dd/MM/yyyy").Length) < 10)
                            {
                                MessageBox.Show("Invalid Date", SW.strCompanyName);
                                FlexGrdAAPQP[selectedRow, 7] = "";
                            }
                        }
                    }
                }


                if (FlexGrdAAPQP.ColSel == 4 || FlexGrdAAPQP.ColSel == 5 || FlexGrdAAPQP.ColSel == 7 || FlexGrdAAPQP.ColSel == 8)
                {

                    if (!string.IsNullOrEmpty(Convert.ToString(FlexGrdAAPQP[selectedRow, 5])))
                    {
                        if (!string.IsNullOrEmpty(Convert.ToString(FlexGrdAAPQP[selectedRow, 8])))
                        {
                            a = Convert.ToDateTime(FlexGrdAAPQP[selectedRow, 5]);

                            b = Convert.ToDateTime(FlexGrdAAPQP[selectedRow, 8]);

                            if (a > b)
                            //if ((Convert.ToDateTime(FlexGrdAAPQP[selectedRow, 3]).ToString("dd/MM/yyyy").Length) < 10)
                            {
                                MessageBox.Show("Invalid Date", SW.strCompanyName);
                                FlexGrdAAPQP[selectedRow, 8] = "";
                            }
                        }
                    }


                }
                if (BtnSubmit.Text == "&Submit")
                {
                    if (StrAction != "Cancel")
                    {
                        if (FlexGrdAAPQP.ColSel == 12)
                        {
                            if (FlexGrdAAPQP.Cols[9].ToString() == "Completed")
                            {
                                if (Convert.ToString(FlexGrdAAPQP[selectedRow, 7]) == "")
                                {
                                    MessageBox.Show("Please Select Actual StartDate");
                                    return;
                                }
                                else if (Convert.ToString(FlexGrdAAPQP[selectedRow, 8]) == "")
                                {
                                    MessageBox.Show("Please Select Actual EndDate");
                                    return;
                                }
                            }
                        }
                    }
                }
            }
       
        
        private void FlexGrdAAPQP_Click(object sender, EventArgs e)
        {
            int selectedRow = FlexGrdAAPQP.Row;
            if (FlexGrdAAPQP.ColSel == 3)
            {
                if (Convert.ToString(FlexGrdAAPQP[selectedRow, 2]) != "")
                {
                    (FlexGrdAAPQP[selectedRow, 9]) = "Pending";
                }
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
                    //if (SW.ChkReverseData("This DC No", "Tbl_InvoiceDt1", "DCNo", Convert.ToString(TxtLocationCode.Text + TxtDcNo.Text + '/' + TxtAccYear.Text), "", "", "Invoice"))
                    //{
                    //    StrAction = "Update";
                    //}
                    //else
                    //{
                    //    return;
                    //}
                }
                if (SW.ValidateForm(this))
                {
                    if (SW.SWFlxGridValidate(FlexGrdAAPQP))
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TbCtrlAPQP_SelectedIndexChanged_1(object sender, EventArgs e)
        {
            try
            {
                if (TbCtrlAPQP.SelectedTab.Text == "Edit")
                {
                    SW.SWCntrlsClear(this);
                    FlexGrdAAPQP.Rows.Count = 1;
                    FlexGrdAAPQP.Rows.Count = 2;
                    FGrdEAPQP.Rows.Count = 1;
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
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
            SW.SWRowHeaderNoComp(FGrdEAPQP);
        }

        private void TxtAPartNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Part1");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "APQP");
                    FrmV.Show(this);

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtACustomerCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Customer1");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "APQP");
                    FrmV.Show(this);

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtELocation_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Location1");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "APQP");
                    FrmV.Show(this);

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FGrdEAPQP_MouseClick(object sender, MouseEventArgs e)
        {
            try
            {
                if (FGrdEAPQP.MouseRow > 0)
                {
                    int CurrentRow = FGrdEAPQP.Row;
                    if (CurrentRow >= 1)
                    {
                        if (Convert.ToString(FGrdEAPQP[CurrentRow, 1]) != "" || Convert.ToString(FGrdEAPQP[CurrentRow, 1]) != null)
                        {
                            if (FGrdEAPQP.ColSel == 8)
                            {
                                SW.SetFunctionalrights("NPD", "APQP");
                                //  MonthlySchedule_Activated("", e);
                                StrAction = "Update";
                                BtnSubmit.Text = "&Update";
                                string sp = Convert.ToString(FGrdEAPQP[CurrentRow, 2]);
                                string[] sps;
                                sps = sp.Split("/".ToCharArray());
                                TxtAEntryNo.Text = Convert.ToString(FGrdEAPQP[CurrentRow, 2]).Substring(sps[0].Length - 5, 5);
                                //TxtSchAcc.Text = sps[1];
                                DisplayHeaderTable(sp);
                                DisplayDtTable(sp);

                                TbCtrlAPQP.SelectedTab = Add;

                                SW.SWFormButtonStatus(this, "Update");

                                FGrdEAPQP.Col = 1;
                                TxtPreparedBy.Text = MdlAuto.StrUserName;
                            }
                            else if (FGrdEAPQP.ColSel == 9)
                            {

                                StrAction = "Delete";
                                FGrdEAPQP.Col = 1;
                                string SchNo = Convert.ToString(FGrdEAPQP[CurrentRow, 2]);
                                //string TblSchNo = SW.SWGet_Name("MonthSchNo", "Tbl_SchMonthHd", "MonthSchNo", SchNo);
                                //if (SchNo == TblSchNo)
                                //{
                                //if (SW.ChkReverseData("This Schedule No", "Tbl_SchAmdHd", "MonthSchNo", Convert.ToString(FGrdEAPQP[CurrentRow, 1]), "", "", "Schedule Amendment"))
                                //{
                                    if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                    {
                                        String StrDeleteErrorResult;
                                        DataTable DeleteDtData = new DataTable();
                                        DeleteDtData = BL.DeleteNPDAPQP("",Convert.ToString(FGrdEAPQP[CurrentRow, 2]), "", "", "","","", "Delete");

                                        StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                       
                                            MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                            FGrdEAPQP.Rows.Count = 1;
                                            //FGrdEAPQP.Rows.Count = 2;
                                            SW.SWCntrlsClear(this);
                                            StrAction = "Save";
                                            SW.SWFormButtonStatus(this, "Save");
                                             FillGrid();
                                             TxtPreparedBy.Text = MdlAuto.StrUserName;
                                             //int Row = FGrdEAPQP.Row;
                                            //SW.AccyearValidation(TxtFrom, TxtTo, DTP4, DTP5);
                                            //DTP4.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));


                                        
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

        private void TxtALocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "APQP");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnShow_Click_1(object sender, EventArgs e)
        {
            DataTable Filldt = new DataTable();
            FGrdEAPQP.Rows.Count = 1;

            Filldt = BL.selectNPDAPQP("", "", MdlAuto.StrAccYear, "", "", "", "", "FillGrid");
            if (Filldt.Rows.Count > 0)
            {
                for (int i = 0; i < Filldt.Rows.Count; i++)
                {
                    FGrdEAPQP.Rows.Add();
                    FGrdEAPQP[i + 1, 1] = Filldt.Rows[i]["LocationCode"].ToString();
                    FGrdEAPQP[i + 1, 2] = Filldt.Rows[i]["APQPNo"].ToString();
                    FGrdEAPQP[i + 1, 3] = Convert.ToDateTime(Filldt.Rows[i]["APQPDate"]).ToString("dd/MM/yyyy");
                    FGrdEAPQP[i + 1, 4] = Filldt.Rows[i]["PartNo"].ToString();
                    FGrdEAPQP[i + 1, 5] = Filldt.Rows[i]["PartName"].ToString();
                    FGrdEAPQP[i + 1, 6] = Filldt.Rows[i]["CustomerCode"].ToString();
                    FGrdEAPQP[i + 1, 7] = Filldt.Rows[i]["CustomerName"].ToString();


                }
                SW.SWRowHeaderNocomp(FGrdEAPQP);

            }
            //FillGrid();
        }

        private void BtnGet_Click_1(object sender, EventArgs e)
        {
            SFill("");
        }

        private void TxtEPartNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Part");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "APQP");
                    FrmV.Show(this);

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
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Customer");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "APQP");
                    FrmV.Show(this);

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtAPQP_DoubleClick(object sender, EventArgs e)
        {

            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("APQPNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "APQP");
                    FrmV.Show(this);

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtAPQP_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("APQPNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "APQP");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void button1_Click_1(object sender, EventArgs e)
        {
            TxtELocation.Clear();
            TxtELocationName.Clear();
            TxtEPartNo.Clear();
            TxtEPartName.Clear();
            TxtECustomerCode.Clear();
            TxtECustomerName.Clear();
            TxtFromDt.Clear();
            TxtToDt.Clear();
            TxtAPQP.Clear();
        }

        private void TxtApprovedBy_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("ApprovedBy");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "APQP");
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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "APQP");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }


    }

}

