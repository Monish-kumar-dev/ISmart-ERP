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
    public partial class FrmNPDRiskAnalysis : Form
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


        public FrmNPDRiskAnalysis()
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
                _intIncNo = SW.SWGetMaxCode("Tbl_NPDRiskHd", "IncNo", "", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, "");
                TxtEntryNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo));
                TxtEntryDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
                SqlConnection con;
                con = SW.SwotConnection();
                DataSet DS = new DataSet();
                SqlDataAdapter SDA = new SqlDataAdapter("select Max(IncNo) IncNo from Tbl_NPDRiskHd where  AccYear='" + SWOT_MFG.MdlAuto.StrAccYear + "' ", con);
                SDA.Fill(DS, "Tbl_NPDRiskHd");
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
                TxtEntryNo.Text = Convert.ToString(string.Format("{0:D5}", IncNo));
            }
        }

        public void Callsearch(string _strOpt)
        {
          
            switch (_strOpt)
            {
                case "Location":
                    SW.SWComSearch(" Select distinct LocationCode,LocationName from Tbl_Location", "Location", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "ApprovedBy":
                    SW.SWComSearch("select distinct EmployeeCode,EmployeeName from Tbl_EmployeeMaster ", "ApprovedBy", "EmployeeCode", "EmployeeName", this, "", "Employee Code", "Employee Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                case "Part":
                    SW.SWComSearch("Select distinct PartNo, PartName ,CustomerCode,CustomerName from Tbl_NPDAPQPHd", "Part", "PartNo", "PartName", this, "", "Part No", "Part Name", "Asc", "CustomerCode", "Customer Code", "CustomerName", "Customer Name", "", "", "", "", "", "", "", 0, "");
                    break;

                case "SLocation":
                    string str1 = "select distinct LocationCode,Locationname from Tbl_NPDRiskHd where  1=1 ";


                    if (TxtECustomerCode.Text != "")
                        {
                            str1 = str1 + "and" + " " + "CustomerCode=" + "'" + TxtECustomerCode.Text + "'";
                        }
                        if (TxtEPartNo.Text != "")
                        {
                            str1 = str1 + "and" + " " + "PartNo=" + "'" + TxtEPartNo.Text + "'";
                        }
                        if (TxtEEntryNo.Text != "")
                        {
                            str1 = str1 + "and" + " " + "EntryNo=" + "'" + TxtEEntryNo.Text + "'";
                        }
                       
                        SW.SWComSearch(str1, "SLocation", "LocationCode", "Locationname", this, "where", "LocationCode", "Locationname", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");


                    //SW.SWComSearch("Select distinct LocationCode,LocationName from Tbl_NPDRiskHd", "SLocation", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "SPart":
                    string str2 = "select distinct PartNo,PartName from Tbl_NPDRiskHd where  1=1 ";


                    if (TxtECustomerCode.Text != "")
                        {
                            str2 = str2 + "and" + " " + "CustomerCode=" + "'" + TxtECustomerCode.Text + "'";
                        }
                    if (TxtELocation.Text != "")
                        {
                            str2 = str2 + "and" + " " + "LocationCode=" + "'" + TxtELocation.Text + "'";
                        }
                        if (TxtEEntryNo.Text != "")
                        {
                            str2 = str2 + "and" + " " + "EntryNo=" + "'" + TxtEEntryNo.Text + "'";
                        }

                        SW.SWComSearch(str2, "SPart", "PartNo", "PartName", this, "where", "PartNo", "PartName", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");


                    //SW.SWComSearch("Select distinct PartNo,PartName from Tbl_NPDRiskHd", "SPart", "PartNo", "PartName", this, "", "Part No", "Part Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "SCustomer":
                    string str3 = "select distinct CustomerCode,CustomerName from Tbl_NPDRiskHd where  1=1 ";


                    if (TxtEPartNo.Text != "")
                    {
                        str3 = str3 + "and" + " " + "PartNo=" + "'" + TxtEPartNo.Text + "'";
                    }
                    if (TxtELocation.Text != "")
                        {
                            str3 = str3 + "and" + " " + "LocationCode=" + "'" + TxtELocation.Text + "'";
                        }
                        if (TxtEEntryNo.Text != "")
                        {
                            str3 = str3 + "and" + " " + "EntryNo=" + "'" + TxtEEntryNo.Text + "'";
                        }

                        SW.SWComSearch(str3, "SCustomer", "CustomerCode", "CustomerName", this, "where", "CustomerCode", "CustomerName", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");


                    //SW.SWComSearch("Select distinct CustomerCode,CustomerName from Tbl_NPDRiskHd", "SCustomer", "CustomerCode", "CustomerName", this, "", "Customer Code", "Customer Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "SEntryNo":

                    string str4 = "select distinct EntryNo,Accyear from Tbl_NPDRiskHd where  1=1 ";


                    if (TxtEPartNo.Text != "")
                    {
                        str4 = str4 + "and" + " " + "PartNo=" + "'" + TxtEPartNo.Text + "'";
                    }
                    if (TxtELocation.Text != "")
                        {
                            str4 = str4 + "and" + " " + "LocationCode=" + "'" + TxtELocation.Text + "'";
                        }
                    if (TxtECustomerCode.Text != "")
                    {
                        str4 = str4 + "and" + " " + "CustomerCode=" + "'" + TxtECustomerCode.Text + "'";
                    }

                        SW.SWComSearch(str4, "SEntryNo", "EntryNo", "Accyear", this, "where", "Entry No", "Accyear", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                    //SW.SWComSearch("Select distinct EntryNo,Accyear from Tbl_NPDRiskHd", "SEntryNo", "EntryNo", "Accyear", this, "", "Entry No", "Accyear", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;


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

                case "ApprovedBy":
                    TxtApprovedBy.Text = FrmView.ListSubVar;
                    //TxtCustomerName.Text = FrmView.ListSubVar;
                    break;

                case "Part":
                    TxtPartNo.Text = FrmView.listvar;
                    TxtPartName.Text = FrmView.ListSubVar;
                    TxtCustomerCode.Text = FrmView.ListSubVar1;
                    TxtCustomerName.Text = FrmView.ListSubVar2;
                    break;

                case "SLocation":
                    TxtELocation.Text = FrmView.listvar;
                    TxtELocationName.Text = FrmView.ListSubVar;
                    break;

                case "SPart":
                    TxtEPartNo.Text = FrmView.listvar;
                    TxtEPartName.Text = FrmView.ListSubVar;
                    break;

                case "SCustomer":
                    TxtECustomerCode.Text = FrmView.listvar;
                    TxtECustomerName.Text = FrmView.ListSubVar;
                    break;

                case "SEntryNo":
                    TxtEEntryNo.Text = FrmView.listvar;
                    TxtEAccYr.Text = FrmView.ListSubVar;
                    break;
               
            }
            }
             catch (Exception ex)
             {
                 MessageBox.Show(ex.Message.ToString());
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

            string com = TxtEntryNo.Text + "/" + TxtAccYear.Text;
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("EntryNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("Area", typeof(string)));
            DtData.Columns.Add(new DataColumn("PerceivedRiskDescription", typeof(string)));
            DtData.Columns.Add(new DataColumn("Rating", typeof(string)));
            DtData.Columns.Add(new DataColumn("MitigatingActionsProposed", typeof(string)));
           

            for (int i = 0; i < FlexGrdRiskana.Rows.Count - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["EntryNo"] = Convert.ToString(com);
                DRow["Area"] = Convert.ToString(FlexGrdRiskana[i + 1, 1]);
                DRow["PerceivedRiskDescription"] = Convert.ToString(FlexGrdRiskana[i + 1, 2]);
                DRow["Rating"] = Convert.ToString(FlexGrdRiskana[i + 1, 3]);
                DRow["MitigatingActionsProposed"] = Convert.ToString(FlexGrdRiskana[i + 1, 4]);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }

            String IncNo1;

            IncNo1 = TxtEntryNo.Text.Substring(0, 5);

            DtInsert = BL.InsertRiskAnalysis(TxtLocationCode.Text, TxtLocationName.Text, com.ToString(), TxtAccYear.Text, TxtCustomerCode.Text, TxtCustomerName.Text,
                TxtPartNo.Text, TxtPartName.Text, IncNo1, TxtOwner.Text, SWOT_MFG.MdlAuto.StrUserName,(Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")),TxtProgram.Text,TxtConclusion.Text,
                TxtApprovedBy.Text,FlagType, DtAllocate,TxtPreparedBy.Text);

            StrErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                DtData.Rows.Clear();
                FlexGrdRiskana.Rows.Count = 1;
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("NPD", "Risk Analysis");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FillGrid();
                //SW.AccyearValidation(TxtFromDt, TxtToDt, TxtFromDt, DTPToDt);
                TxtToDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                CodeGen();
                GrdDetails();
                TxtPreparedBy.Text = MdlAuto.StrUserName;
               // GrdDc.Rows.Count = 2;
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
            FGrdAnalysis.Rows.Count = 1;

            sShow();
            Filldt = BL.selectNPDRiskAnalysis("", "", MdlAuto.StrAccYear, "", "", "", "Fill", TxtFromDt.Text, TxtToDt.Text);


            // FlexGrdPurIndNo.Rows.Count = 1;
            if (Filldt.Rows.Count > 0)
            {
                for (int i = 0; i < Filldt.Rows.Count; i++)
                {
                    FGrdAnalysis.Rows.Add();
                  
                    FGrdAnalysis[i + 1, 1] = Filldt.Rows[i]["LocationCode"].ToString();
                    FGrdAnalysis[i + 1, 2] = Filldt.Rows[i]["EntryNo"].ToString();
                    FGrdAnalysis[i + 1, 3] = Convert.ToDateTime(Filldt.Rows[i]["EntryDt"]).ToString("dd/MM/yyyy");
                    FGrdAnalysis[i + 1, 4] = Filldt.Rows[i]["PartNo"].ToString();
                    FGrdAnalysis[i + 1, 5] = Filldt.Rows[i]["PartName"].ToString();
                   // FGrdAnalysis[i + 1, 4] = SW.SWGet_Name("PartName", "Tbl_Tbl_NPDAPQPHd", "EntryNo", Filldt.Rows[i]["EntryNo"].ToString());
                    FGrdAnalysis[i + 1, 6] = Filldt.Rows[i]["CustomerCode"].ToString();
                    FGrdAnalysis[i + 1, 7] = Filldt.Rows[i]["CustomerName"].ToString();
                    //FGrdAnalysis[i + 1, 6] = SW.SWGet_Name("Customer", "Tbl_Tbl_NPDAPQPHd", "CustomerCode", Filldt.Rows[i]["CustomerCode"].ToString());
                    //FlexGrdEAPQP[i + 1, 7] = Filldt.Rows[i]["LocationCode"].ToString();
                    //FlexGrdEAPQP[i + 1, 8] = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", Filldt.Rows[i]["LocationCode"].ToString());

                }
                SW.SWRowHeaderNoComp(FGrdAnalysis);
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NPDRiskAnalysis");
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
                if (TxtEntryDate.Text != "")
                {
                    if (TxtEntryDate.Text.Length < 10)
                    {
                        SW.IsDate(TxtEntryDate.Text);
                        TxtEntryDate.Clear();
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
                int selectedRow = FGrdAnalysis.Row;
                if (FGrdAnalysis.MouseRow > 0)
                {
                    if (selectedRow >= 1)
                    {
                        if (Convert.ToString(FGrdAnalysis[selectedRow, 1]) != "")
                        {
                            if (FGrdAnalysis.ColSel == 8)
                            {
                                StrAction = "Update";
                                BtnSubmit.Text = "&Update";
                                string sp = (Convert.ToString(FGrdAnalysis[selectedRow, 1]));
                                string[] sps;
                                sps = sp.Split("/".ToCharArray());
                                TxtEntryNo.Text = sps[0];
                                TxtAccYear.Text = sps[1];
                                DisplayHeaderTable("SelectHd", Convert.ToString(FGrdAnalysis[selectedRow, 2]));
                                DisplayDtTable("SelectDt", Convert.ToString(FGrdAnalysis[selectedRow, 2]));
                               
                                TbCtrlAPQP.SelectedTab = Add;
                                TxtPartNo.Focus();
                                SW.SWFormButtonStatus(this, "Update");
                                TxtPreparedBy.Text = MdlAuto.StrUserName;
                            }
                            else if (FGrdAnalysis.ColSel == 6)
                            {
                                StrAction = "Delete";
                                string EntryNo = Convert.ToString(FGrdAnalysis[selectedRow, 1]);
                                string TblEntryNo = SW.SWGet_Name("EntryNo", "Tbl_NPDRiskHd", "EntryNo", EntryNo);
                                if (EntryNo == TblEntryNo)
                                {
                                    //if (SW.ChkReverseData("This DC No", "Tbl_InvoiceDt1", "DCNo", Convert.ToString(FlexGrdEAPQP[selectedRow, 1]), "", "", "Invoice"))
                                    // {
                                    if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                    {
                                        DataTable DeleteDtData = new DataTable();
                                        string sp = (Convert.ToString(FGrdAnalysis[selectedRow, 1]));
                                        string[] sps;
                                        sps = sp.Split("/".ToCharArray());
                                        TxtEntryNo.Text = sps[0];
                                        TxtAccYear.Text = sps[1];
                                        DisplayHeaderTable("SelectHd", Convert.ToString(FGrdAnalysis[selectedRow, 2]));
                                        DisplayDtTable("SelectDt", Convert.ToString(FGrdAnalysis[selectedRow, 2]));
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

        public void DisplayDtTable(String FlagType, string EntryNo)
        {

            DataTable DT = new DataTable();
          
            FlexGrdRiskana.Rows.Count = 1;
            DT = BL.selectNPDRiskAnalysis("", EntryNo, "", "", "", "", "SelectDt", "", "");
           
            for (int i = 0; i < DT.Rows.Count; i++)
            {
                FlexGrdRiskana.Rows.Add();
                FlexGrdRiskana[i + 1, 1] = DT.Rows[i]["Area"].ToString();
                //FlexGrdRiskana[i + 1, 2] = DT.Rows[i]["PerceivedRiskDescription"].ToString();
                FlexGrdRiskana[i + 1, 3] = DT.Rows[i]["Rating"].ToString();
                FlexGrdRiskana[i + 1, 4] = DT.Rows[i]["MitigatingActionsProposed"].ToString();

              
                

                SW.SWRowHeaderNocomp(FlexGrdRiskana);
            }


        }

        public void DisplayHeaderTable(String FlagType, String EntryNo)
        {
            try
            {
                DataTable DS = new DataTable();
                DS = BL.selectNPDRiskAnalysis("", EntryNo, "", "", "", "","SelectHd","","");
                if (DS.Rows.Count > 0)
                {
                    //TxtEntryNo.Text = DS.Rows[0]["EntryNo"].ToString();
                    TxtAccYear.Text = DS.Rows[0]["Accyear"].ToString();
                    if (Convert.ToString(DS.Rows[0]["EntryDt"]) == "")
                    {
                        TxtEntryDate.Text = "";
                    }
                    else
                    {
                        TxtEntryDate.Text = (Convert.ToDateTime(DS.Rows[0]["EntryDt"]).ToString("dd/MM/yyyy"));
                    }
                    TxtCustomerCode.Text = DS.Rows[0]["CustomerCode"].ToString();
                    TxtCustomerName.Text = DS.Rows[0]["CustomerName"].ToString();
                    TxtPartNo.Text = DS.Rows[0]["PartNo"].ToString();
                    TxtPartName.Text = DS.Rows[0]["PartName"].ToString();
                    TxtLocationCode.Text = DS.Rows[0]["LocationCode"].ToString();
                    TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", DS.Rows[0]["LocationCode"].ToString());
                    TxtOwner.Text = DS.Rows[0]["Model"].ToString();
                    if (Convert.ToString(DS.Rows[0]["ProgramNeedDate"]) == "")
                    {
                        TxtProgram.Text = "";
                    }
                    else
                    {
                        TxtProgram.Text = (Convert.ToDateTime(DS.Rows[0]["ProgramNeedDate"]).ToString("dd/MM/yyyy"));
                    }
                    TxtConclusion.Text = DS.Rows[0]["ConclusionByCFT"].ToString();
                    TxtApprovedBy.Text = DS.Rows[0]["ApprovedBy"].ToString();
                    TxtPreparedBy.Text = DS.Rows[0]["PreparedBy"].ToString(); 

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void ClearControl()
        {
            TxtLocationCode.Clear();
            TxtLocationName.Clear();
            TxtEntryNo.Clear();
            TxtEntryDate.Clear();
            TxtPartNo.Clear();
            TxtPartName.Clear();
            TxtCustomerCode.Clear();
            TxtCustomerName.Clear();
            TxtAccYear.Clear();
            TxtFromDt.Clear();
            TxtToDt.Clear();
        }

        private void sShow()
        {
        //    if (TxtELocation.Text == "")
        //    {
        //        TxtELocation.ForeColor = Color.Gray;
        //        TxtELocation.Text = "Press F1 For Choose";
        //        this.TxtELocation.Leave += new System.EventHandler(this.TxtELocation_Leave);
        //        this.TxtELocation.Enter += new System.EventHandler(this.TxtELocation_Enter);
        //    }
        //    if (TxtEPartNo.Text == "")
        //    {
        //        TxtEPartNo.ForeColor = Color.Gray;
        //        TxtEPartNo.Text = "Press F1 For Choose";
        //        this.TxtEPartNo.Leave += new System.EventHandler(this.TxtEPartNo_Leave);
        //        this.TxtEPartNo.Enter += new System.EventHandler(this.TxtEPartNo_Enter);
        //    }
        //    if (TxtECustomerCode.Text == "")
        //    {
        //        TxtECustomerCode.ForeColor = Color.Gray;
        //        TxtECustomerCode.Text = "Press F1 For Choose";
        //        this.TxtECustomerCode.Leave += new System.EventHandler(this.TxtECustomerCode_Leave);
        //        this.TxtECustomerCode.Enter += new System.EventHandler(this.TxtECustomerCode_Enter);
        //    }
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
            SW.SetFunctionalrights("NPD", "Risk Analysis");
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


      

        private void BtnGet_Click(object sender, EventArgs e)
        {
            SFill("Process");
            ClearControl();
            sShow();
        }

        private void SFill(String Event)
        {
            //DataTable Filldt = new DataTable();
            //FGrdAnalysis.Rows.Count = 1;
            //if (Event == "Process")
            //{
            //    Filldt = BL.selectNPDRiskAnalysis( TxtLocationCode.Text, TxtEntryNo.Text, MdlAuto.StrAccYear,TxtCustomerCode.Text, "Fill");
            //}
            //else
            //{
            //    Filldt = BL.selectNPDRiskAnalysis("FillGrid", "", "", MdlAuto.StrAccYear, "", "", "", "");
            //}
            //if (Filldt.Rows.Count > 0)
            //{
            //    for (int i = 0; i < Filldt.Rows.Count; i++)
            //    {
            //        FGrdAnalysis.Rows.Add();
            //        FGrdAnalysis[i + 1, 1] = Filldt.Rows[i]["PurchaseIndentNo"].ToString();
            //        FGrdAnalysis[i + 1, 2] = Convert.ToDateTime(Filldt.Rows[i]["PurchaseIndentDate"]).ToString("dd/MM/yyyy");
            //        FGrdAnalysis[i + 1, 3] = Filldt.Rows[i]["EmployeeCode"].ToString();
            //        FGrdAnalysis[i + 1, 4] = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", Filldt.Rows[i]["EmployeeCode"].ToString());
            //        FGrdAnalysis[i + 1, 5] = Filldt.Rows[i]["DepartmentCode"].ToString();
            //        FGrdAnalysis[i + 1, 6] = SW.SWGet_Name("DepartmentName", "Tbl_DepartmentMaster", "DepartmentCode", Filldt.Rows[i]["DepartmentCode"].ToString());
            //        FGrdAnalysis[i + 1, 7] = Filldt.Rows[i]["LocationCode"].ToString();
            //        FGrdAnalysis[i + 1, 8] = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", Filldt.Rows[i]["LocationCode"].ToString());

            //    }
            //    SW.SWRowHeaderNocomp(FGrdAnalysis);

            //}
        }

        private void DTPFromDt_ValueChanged(object sender, EventArgs e)
        {
            if (TxtFromDt.Text != "")
            {
                TxtFromDt.Text = Convert.ToDateTime(TxtFromDt.Text).ToString("dd/MM/yyyy");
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
            //SW.AccyearValidation(TxtFromDt, TxtToDt, TxtFromDt, DTPToDt);
            //TxtFromDt.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));

        }

        private void button1_Click(object sender, EventArgs e)
        {
            ClearControl();
        }
        

     

        
       

        private void TbCtrlAPQP_Click(object sender, EventArgs e)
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
                    CodeGen();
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
                CodeGen();
            }

        }

        private void TxtALocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NPDRiskAnalysis");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }

        }

        private void TxtALocationCode_Enter(object sender, EventArgs e)
        {
            //if (TxtLocationCode.Text.Length == 0)
            //{
            //    TxtLocationCode.Text = "Press F1 For Choose";
            //    TxtLocationCode.ForeColor = Color.Gray;
            //}

        }

        private void TxtALocationCode_Leave(object sender, EventArgs e)
        {
            //if (TxtLocationCode.Text.Length == 0)
            //{
            //    TxtLocationCode.Text = "Press F1 For Choose";
            //    TxtLocationCode.ForeColor = Color.Gray;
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
                Callsearch("Part");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NPDRiskAnalysis");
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

            //if (TxtCustomerCode.Text.Length == 0)
            //{
            //    TxtCustomerCode.Text = "Press F1 For Choose";
            //    TxtCustomerCode.ForeColor = Color.Gray;
            //}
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
                Callsearch("Customer");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NPDRiskAnalysis");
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
                TxtLocationCode.Focus();
                CodeGen();
                SW.SWRowHeaderNocomp(FlexGrdRiskana);
                SW.SWRowHeaderNocomp(FGrdAnalysis);
                SW.SetFunctionalrights("NPD", "Risk Analysis");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                // FillGrid();
                TxtLocationCode.Focus();
                GrdDetails();
                SW.SWRowHeaderNoComp(FlexGrdRiskana);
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
                FlexGrdRiskana.Rows.Add(34);
                (FlexGrdRiskana[1, 1]) = "CUSTOMER RISK";
                (FlexGrdRiskana[2, 1]) = "Financial Health Of the Customer";
                (FlexGrdRiskana[3, 1]) = "Product Performance in Market";
                (FlexGrdRiskana[4, 1]) = "Stability of volumes";
                (FlexGrdRiskana[5, 1]) = "Pricing Policy";
                (FlexGrdRiskana[6, 1]) = "Market share for us";
                (FlexGrdRiskana[7, 1]) = "FINANCIAL RISK";
                (FlexGrdRiskana[8, 1]) = "Dedicated investment";
                (FlexGrdRiskana[9, 1]) = "Capacity availability";
                (FlexGrdRiskana[10, 1]) = "Allied investment required in tools, fixtures, logistics, gauges, etc.,";
                (FlexGrdRiskana[11, 1]) = "Ability to meet desired margin / returns";
                (FlexGrdRiskana[12, 1]) = "TECHNOLOGY RISK";
                (FlexGrdRiskana[13, 1]) = "Existing or New technology";
                (FlexGrdRiskana[14, 1]) = "PRODUCT/ PROCESS RISK";
                (FlexGrdRiskana[15, 1]) = "Known/new process";
                (FlexGrdRiskana[16, 1]) = "Recyclability of material";
                (FlexGrdRiskana[17, 1]) = "Input/output ratio";
                (FlexGrdRiskana[18, 1]) = "Tool Dimensions";
                (FlexGrdRiskana[19, 1]) = "Cycle times";
                (FlexGrdRiskana[20, 1]) = "Rejection / Re-work rate";
                (FlexGrdRiskana[21, 1]) = "Environmental issues";
                (FlexGrdRiskana[22, 1]) = "DEPENDENCE ON SUPPLIERS";
                (FlexGrdRiskana[23, 1]) = "For tooling development";
                (FlexGrdRiskana[24, 1]) = "For Inputs";
                (FlexGrdRiskana[25, 1]) = "Negotiating Strength with suppliers";
                (FlexGrdRiskana[26, 1]) = "CONTRACTUAL RISK";
                (FlexGrdRiskana[27, 1]) = "Quality required";
                (FlexGrdRiskana[28, 1]) = "Price reduction pressures";
                (FlexGrdRiskana[29, 1]) = "Development time period";
                (FlexGrdRiskana[30, 1]) = "Logistics/Delivery requirements";
                (FlexGrdRiskana[31, 1]) = "Restrictions on subcontracting";
                (FlexGrdRiskana[32, 1]) = "CUSTOMER SPECIFIC REQUIREMENT";
                (FlexGrdRiskana[33, 1]) = "Is there any Customer Specifed source / Sub Contract?";
                (FlexGrdRiskana[34, 1]) = "Is there any Customer Supplied Material ?";
                FlexGrdRiskana.Rows[1].AllowEditing = false;
                FlexGrdRiskana.Rows[7].AllowEditing = false;
                FlexGrdRiskana.Rows[12].AllowEditing = false;
                FlexGrdRiskana.Rows[14].AllowEditing = false;
                FlexGrdRiskana.Rows[22].AllowEditing = false;
                FlexGrdRiskana.Rows[26].AllowEditing = false;
                FlexGrdRiskana.Rows[32].AllowEditing = false;
                C1.Win.C1FlexGrid.CellStyle cs = this.FlexGrdRiskana.Styles.Add("myStyle");
	            cs.Font = new Font("Tahoma", 10, FontStyle.Bold);
               cs.ForeColor = Color.Blue;
               this.FlexGrdRiskana.SetCellStyle(1, 1, "myStyle");
               this.FlexGrdRiskana.SetCellStyle(7, 1, "myStyle");
               this.FlexGrdRiskana.SetCellStyle(12, 1, "myStyle");
               this.FlexGrdRiskana.SetCellStyle(14, 1, "myStyle");
               this.FlexGrdRiskana.SetCellStyle(22, 1, "myStyle");
               this.FlexGrdRiskana.SetCellStyle(26, 1, "myStyle");
               this.FlexGrdRiskana.SetCellStyle(32, 1, "myStyle");
                //FlexGrdRiskana.ForeColor = Color.Brown;
               
           
            //CellPropertySettings.flexcpBackColor
                SW.SWRowHeaderNoComp(FlexGrdRiskana);

            }
        //}

        private void TxtAPartNo_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtALocationCode_MouseDoubleClick(object sender, MouseEventArgs e)
        {
            Callsearch("Location");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NPDRiskAnalysis");
            FrmV.ShowDialog(this);
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    SW.SetFunctionalrights("NPD", "Risk Analysis");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    FlexGrdRiskana.Rows.Count = 1;
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    CodeGen();
                    GrdDetails();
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
            int selectedRow = FlexGrdRiskana.Row;
            int keyCode = (int)Keys.F1;
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FlexGrdRiskana, FlexGrdRiskana.Cols.Count, 13);
            }
            if ((int)e.KeyCode == keyCode)
            {
                if (FlexGrdRiskana.ColSel == 2)
                {
                    {
                        Callsearch("Activity");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NPDRiskAnalysis");
                        FrmV.ShowDialog(this);
                    }
                }
                else if (FlexGrdRiskana.ColSel == 9)
                {
                    {
                        Callsearch("Responsibility");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NPDRiskAnalysis");
                        FrmV.ShowDialog(this);
                    }
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            }
            if (e.KeyCode == Keys.F2)
            {
                if (MessageBox.Show("Do you want to Delete the Row?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    SW.C1RowDelete(FlexGrdRiskana);
                }
            }

            if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(FlexGrdRiskana);

            }
            SW.SWRowHeaderNocomp(FlexGrdRiskana);
        }

        private void FlexGrdAAPQP_DoubleClick(object sender, EventArgs e)
        {
            int selectedRow = FlexGrdRiskana.Row;
                if (FlexGrdRiskana.ColSel == 2)
                {
                    {
                        Callsearch("Activity");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NPDRiskAnalysis");
                        FrmV.ShowDialog(this);
                    }
                }
                else if (FlexGrdRiskana.ColSel == 9)
                {
                    {
                        Callsearch("Responsibility");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NPDRiskAnalysis");
                        FrmV.ShowDialog(this);
                    }
                }
                else
                {
                    //MessageBox.Show("Please Select Activity and Responsibility");
                }
        }

        private void FlexGrdAAPQP_LeaveCell(object sender, EventArgs e)
        {
            //int selectedRow = FlexGrdRiskana.Row;
            //if (FlexGrdRiskana.ColSel == 3 || FlexGrdRiskana.ColSel == 4) 
            //{
            //    if ((Convert.ToDateTime(FlexGrdRiskana[selectedRow, 3]).ToString("dd/MM/yyyy").Length) < 10)
            //    {
            //        MessageBox.Show("Invalid Date", SW.strCompanyName);
            //        FlexGrdRiskana[selectedRow, 3] = "";
            //    }
            //    else if ((Convert.ToDateTime(FlexGrdRiskana[selectedRow, 3]).ToString("dd/MM/yyyy").Length) < 10)
            //    {
            //        MessageBox.Show("Invalid Date", SW.strCompanyName);
            //        FlexGrdRiskana[selectedRow, 4] = "";
                   
            //        //if (SW.EntryDtChk("Plan Start Date", Convert.ToDateTime(FlexGrdAAPQP[selectedRow, 3]), Convert.ToDateTime(FlexGrdAAPQP[selectedRow, 4]), "Plan End Date") == false)
            //        //{
            //        //    FlexGrdAAPQP[selectedRow, 4] = "";
            //        //}
            //    }

            //}
            //if (FlexGrdRiskana.ColSel == 5 || FlexGrdRiskana.ColSel == 6)
            //{
            //    if ((Convert.ToDateTime(FlexGrdRiskana[selectedRow, 3]).ToString("dd/MM/yyyy").Length) < 10)
            //    {
            //        MessageBox.Show("Invalid Date", SW.strCompanyName);
            //        FlexGrdRiskana[selectedRow, 5] = "";
            //    }
            //    else if ((Convert.ToDateTime(FlexGrdRiskana[selectedRow, 3]).ToString("dd/MM/yyyy").Length) < 10)
            //    {
            //        MessageBox.Show("Invalid Date", SW.strCompanyName);
            //        FlexGrdRiskana[selectedRow, 6] = "";

            //        //if (SW.EntryDtChk("Actual Start Date", Convert.ToDateTime(FlexGrdAAPQP[selectedRow, 5]), Convert.ToDateTime(FlexGrdAAPQP[selectedRow, 6]), "Actual End Date") == false)
            //        //{
            //        //    FlexGrdAAPQP[selectedRow, 6] = "";
            //        //}
            //    }
            //}
        }

        private void FlexGrdAAPQP_Click(object sender, EventArgs e)
        {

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
                if (TxtApprovedBy.Text == "")
                {
                    MessageBox.Show("ApprovedBy Should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtApprovedBy.Focus();
                    return;
                }
                //if (SW.ValidateForm(this))
                //{
                    if (SW.SWFlxGridValidate(FlexGrdRiskana))
                    {
                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            ChangeRecord(StrAction);
                        }
                    }
                }
            //}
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
                    FlexGrdRiskana.Rows.Count = 1;
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    FillGrid();
                    GrdDetails();
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    CodeGen();
                    TxtPreparedBy.Text = MdlAuto.StrUserName;
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        FlexGrdRiskana.Rows.Count = 1;
                        SW.SWCntrlsClear(this);
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        CodeGen();
                        GrdDetails();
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

            SW.SWRowHeaderNoComp(FGrdAnalysis);

        }

        private void TxtALocationName_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtCustomerCode_DoubleClick(object sender, EventArgs e)
        {
            //try
            //{
            //    Callsearch("Customer");
            //    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NPDRiskAnalysis");
            //    FrmV.ShowDialog(this);
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void FGrdAnalysis_MouseClick(object sender, MouseEventArgs e)
        {
            try
            {
                int selectedRow = FGrdAnalysis.Row;
                if (FGrdAnalysis.MouseRow > 0)
                {
                    if (selectedRow >= 1)
                    {
                        if (Convert.ToString(FGrdAnalysis[selectedRow, 1]) != "")
                        {
                            if (FGrdAnalysis.ColSel == 8)
                            {
                                StrAction = "Update";
                                BtnSubmit.Text = "&Update";
                                string sp = (Convert.ToString(FGrdAnalysis[selectedRow, 2]));
                                string[] sps;
                                sps = sp.Split("/".ToCharArray());
                                TxtEntryNo.Text = sps[0];
                                DisplayHeaderTable("SelectHd", Convert.ToString(FGrdAnalysis[selectedRow, 2]));
                                DisplayDtTable("SelectDt", Convert.ToString(FGrdAnalysis[selectedRow, 2]));
                                FlexGrdRiskana.Rows[1].AllowEditing = false;
                                FlexGrdRiskana.Rows[7].AllowEditing = false;
                                FlexGrdRiskana.Rows[12].AllowEditing = false;
                                FlexGrdRiskana.Rows[14].AllowEditing = false;
                                FlexGrdRiskana.Rows[22].AllowEditing = false;
                                FlexGrdRiskana.Rows[26].AllowEditing = false;
                                FlexGrdRiskana.Rows[32].AllowEditing = false;
                                C1.Win.C1FlexGrid.CellStyle cs = this.FlexGrdRiskana.Styles.Add("myStyle");
                                cs.Font = new Font("Tahoma", 10, FontStyle.Bold);
                                cs.ForeColor = Color.Blue;
                                this.FlexGrdRiskana.SetCellStyle(1, 1, "myStyle");
                                this.FlexGrdRiskana.SetCellStyle(7, 1, "myStyle");
                                this.FlexGrdRiskana.SetCellStyle(12, 1, "myStyle");
                                this.FlexGrdRiskana.SetCellStyle(14, 1, "myStyle");
                                this.FlexGrdRiskana.SetCellStyle(22, 1, "myStyle");
                                this.FlexGrdRiskana.SetCellStyle(26, 1, "myStyle");
                                this.FlexGrdRiskana.SetCellStyle(32, 1, "myStyle");
                                TbCtrlAPQP.SelectedTab = Add;
                                TxtELocation.Focus();
                                SW.SWFormButtonStatus(this, "Update");
                                TxtPreparedBy.Text = MdlAuto.StrUserName;
                            }
                            else if (FGrdAnalysis.ColSel == 9)
                            {
                               
                                
                                string Entry = Convert.ToString(FGrdAnalysis[selectedRow, 1]);
                                string TblPlanNo = SW.SWGet_Name("EntryNo", "Tbl_NPDRiskHd", "EntryNo", Entry);
                                //if (Entry == TblPlanNo)
                                //{

                                    if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                    {
                                        String StrDeleteErrorResult;
                                        DataTable DeleteDtData = new DataTable();
                                        DeleteDtData = BL.DeleteNPDRiskAnalysis("", Convert.ToString(FGrdAnalysis[selectedRow, 2]), "", "", "", "", "Delete", "", "");
                                        StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);

                                        MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                        //DtData.Rows.Clear();
                                        FGrdAnalysis.Rows.Count = 1;
                                        FGrdAnalysis.Rows.Count = 2;
                                        SW.SWCntrlsClear(this);
                                        StrAction = "Save";
                                        SW.SWFormButtonStatus(this, "Save");
                                        FillGrid();
                                        TxtPreparedBy.Text = MdlAuto.StrUserName;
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

        private void BtnShow_Click_1(object sender, EventArgs e)
        {
            try
            {
                FillGrid();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void BtnGet_Click_1(object sender, EventArgs e)
        {
            FGrdAnalysis.Rows.Count = 1;

            DataTable DS = new DataTable();
            DS = BL.selectNPDRiskAnalysis(TxtELocation.Text, TxtEEntryNo.Text,MdlAuto.StrAccYear, TxtEPartNo.Text, TxtECustomerCode.Text, TxtECustomerName.Text, "Get", TxtFromDt.Text, TxtToDt.Text);
            int row = DS.Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    FGrdAnalysis.Rows.Add();
                    // FlexAppotEdit[i + 1, 0] = DS.Rows[i]["RowNumber"].ToString();
                    FGrdAnalysis[i + 1, 1] = DS.Rows[i]["LocationCode"].ToString();
                    FGrdAnalysis[i + 1, 2] = DS.Rows[i]["EntryNo"].ToString();
                    FGrdAnalysis[i + 1, 3] = Convert.ToDateTime(DS.Rows[i]["EntryDt"]).ToString("dd/MM/yyyy");
                    FGrdAnalysis[i + 1, 4] = DS.Rows[i]["PartNo"].ToString();
                    FGrdAnalysis[i + 1, 5] = DS.Rows[i]["PartName"].ToString();
                    FGrdAnalysis[i + 1, 6] = DS.Rows[i]["CustomerCode"].ToString();
                    FGrdAnalysis[i + 1, 7] = DS.Rows[i]["CustomerName"].ToString();
                }
            }
            SW.SWRowHeaderNocomp(FGrdAnalysis);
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
            TxtEEntryNo.Clear();
            TxtEAccYr.Clear();
        }

      

        private void DTP3_ValueChanged(object sender, EventArgs e)
        {
            TxtProgram.Text = Convert.ToDateTime(DTP3.Text).ToString("dd/MM/yyyy");
        }

        private void groupBox1_Enter(object sender, EventArgs e)
        {

        }

        private void TxtPartNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Part");
                FrmView fv = new FrmView(this, "NPDRiskAnalysis");
                fv.Show(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEEntryNo_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("SEntryNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NPDRiskAnalysis");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtEEntryNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    Callsearch("SEntryNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NPDRiskAnalysis");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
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
                    Callsearch("SLocation");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NPDRiskAnalysis");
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
                    Callsearch("SLocation");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NPDRiskAnalysis");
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
                Callsearch("SLocation");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NPDRiskAnalysis");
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
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("SPart");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NPDRiskAnalysis");
                    FrmV.Show(this);

                }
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
                Callsearch("SPart");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NPDRiskAnalysis");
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
                    Callsearch("SPart");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NPDRiskAnalysis");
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
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("SCustomer");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NPDRiskAnalysis");
                    FrmV.Show(this);

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtECustomerCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    Callsearch("SCustomer");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NPDRiskAnalysis");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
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
                Callsearch("SCustomer");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NPDRiskAnalysis");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void label2_Click(object sender, EventArgs e)
        {

        }

        private void label17_Click(object sender, EventArgs e)
        {

        }

        private void TxtApprovedBy_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("ApprovedBy");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NPDRiskAnalysis");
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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NPDRiskAnalysis");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtEEntryNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SEntryNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NPDRiskAnalysis");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtProgram_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtProgram);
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


    }

}

