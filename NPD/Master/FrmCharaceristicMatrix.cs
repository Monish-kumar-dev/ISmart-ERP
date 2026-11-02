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
    public partial class FrmCharacteristicMatrix : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult, TmpInc;
        int IncNo;
        int _intIncNo;
        DataTable dt = new DataTable();
        DataTable DtData = new DataTable();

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

        public FrmCharacteristicMatrix()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
            TxtPrepared.Text = MdlAuto.StrUserName;
        }

        private void FrmCharacteristicMatrix_Load(object sender, EventArgs e)
        {
            try
            {
                //GrdFill();
               
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                //AutoGen();
                FillGrid();
                CodeGen();
                TxtLocationCode.Focus();
                //SW.SWRowHeaderNocomp(FlexGrdMatrix);
          //      FlexGrdMatrix[0, 0] = "SI.No";
          //      FlexGrdMatrix[1, 0] = "SI.No";
          //      FlexGrdMatrix.Cols[0].AllowMerging = true;
          //      FlexGrdMatrix.Cols[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                FlexGrdMatrix.Rows.Count = 3;
                TxtPrepared.Text = MdlAuto.StrUserName;
                 SW.SWRowHeaderNocomp1(FlexGrdMatrix);
           
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                //BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmCharacteristicMatrix_FormClosing(object sender, FormClosingEventArgs e)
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
                SW.SetFunctionalrights("NPD", "Characteristic Matrix");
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
                    FlexGrdMatrix.Rows.Fixed = 2;
                    //FlexGrdMatrix.Rows.Count = 1;
                    FlexGrdMatrix.Rows.Count = 2;
                    FlexGrdMatrix.Rows.Count = 3;
                    
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                    FillGrid();
                    CodeGen();
                    TxtPrepared.Text = MdlAuto.StrUserName;
                    //AutoGen();
                    TxtLocationCode.Focus();
                    SW.SWRowHeaderNocomp1(FlexGrdMatrix);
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

        private void CodeGen()
        {
            if (BtnSubmit.Text == "&Submit")
            {
                _intIncNo = SW.SWGetMaxCode("Tbl_CharMatrixHd", "IncNo", "LocationCode", "Accyear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
                TxtEntryNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo));
                TmpInc = Convert.ToString(String.Format("{0:D5}", _intIncNo));
                TxtEntryNo.Text = TmpInc.ToString();
                TxtEntryDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                txtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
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

           String com = TxtLocationCode.Text + TxtEntryNo.Text + '/' + txtAccYear.Text;
            DataRow DRow = null;
            
           
            DtData.Columns.Add(new DataColumn("EntryNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("DimensionNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("Description", typeof(String)));
            DtData.Columns.Add(new DataColumn("Specification", typeof(String)));
            DtData.Columns.Add(new DataColumn("OperationNo1", typeof(String)));
            DtData.Columns.Add(new DataColumn("OperationNo2", typeof(String)));
            //DtData.Columns.Add(new DataColumn("OperationNo3", typeof(String)));
            //DtData.Columns.Add(new DataColumn("OperationNo4", typeof(String)));
            //DtData.Columns.Add(new DataColumn("OperationNo5", typeof(String)));
            //DtData.Columns.Add(new DataColumn("OperationNo6", typeof(String)));
            //DtData.Columns.Add(new DataColumn("OperationNo7", typeof(String)));
  
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));
            if (FlexGrdMatrix.Rows.Count > 2)
            {
                for (int i = 2; i < FlexGrdMatrix.Rows.Count; i++)
                {
                    for (int j = 4; j < FlexGrdMatrix.Cols.Count; j++)
                    {
                        
                            //for (int i = 1; i < FlexGrdMatrix.Rows.Count - 1; i++)
                            //{
                            DRow = DtData.NewRow();
                            DRow["EntryNo"] = Convert.ToString(com);


                            DRow["DimensionNo"] = Convert.ToString(FlexGrdMatrix[i, 1]);
                            DRow["Description"] = Convert.ToString(FlexGrdMatrix[i, 2]);
                            DRow["Specification"] = Convert.ToString(FlexGrdMatrix[i, 3]);

                            DRow["OperationNo1"] = Convert.ToString(FlexGrdMatrix[1, j]);
                            DRow["OperationNo2"] = Convert.ToString(FlexGrdMatrix[i, j]);
                            //DRow["OperationNo3"] = Convert.ToString(FlexGrdMatrix[i + 1, 6]);
                            //DRow["OperationNo4"] = Convert.ToString(FlexGrdMatrix[i + 1, 7]);
                            //DRow["OperationNo5"] = Convert.ToString(FlexGrdMatrix[i + 1, 8]);
                            //DRow["OperationNo6"] = Convert.ToString(FlexGrdMatrix[i + 1, 9]);
                            //DRow["OperationNo7"] = Convert.ToString(FlexGrdMatrix[i + 1, 10]);
                            DRow["SINO"] = Convert.ToInt32(i + 1);

                            DtData.Rows.Add(DRow);
                            DtAllocate = DtData;


                        }
                    }
                }
           

            DtInsert = BL.InsertCharMatrix(com.ToString(), txtAccYear.Text, TxtEntryDate.Text, TxtCustcode.Text,  TxtPartNo.Text, TxtPartName.Text,
                       DtAllocate, FlagType, TmpInc, TxtLocationCode.Text, SWOT_MFG.MdlAuto.StrUserName, TxtPrepared.Text, TxtApproved.Text);

            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                DtData.Rows.Clear();
                FlexGrdMatrix.Rows.Count = 1;
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                TxtLocationCode.Focus();
                FillGrid();
                CodeGen();
             
                //GrdFill();
                //FlexGrdMatrix.Clear();
                TxtPrepared.Text = MdlAuto.StrUserName;
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }

        private void FillGrid()
        {
            GrdSCharMatrix.Rows.Count = 1;
            DataSet DS = new DataSet();
            DS = BL.SelectCharMatrix("", "EditFill");
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GrdSCharMatrix.Rows.Add();
                    //GrdSProcessInput.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["EntryNo"].ToString();
                    GrdSCharMatrix[i + 1, 1] = DS.Tables[0].Rows[i]["EntryNo"].ToString();
                    GrdSCharMatrix[i + 1, 2] = DS.Tables[0].Rows[i]["PartNo"].ToString();
                    GrdSCharMatrix[i + 1, 3] = DS.Tables[0].Rows[i]["PartName"].ToString();
                }
            }
            //SW.SWRowHeaderNoComp1(GrdSCharMatrix);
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
                        if (SW.SWFlxGridValidate(FlexGrdMatrix))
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
        }

        private void GrdSCharMatrix_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            //try
            //{
            //    if (Convert.ToString(GrdSCharMatrix.CurrentRow.Cells[0].Value) != "")
            //    {
            //        if (GrdSCharMatrix.CurrentCell.ColumnIndex == 3)
            //        {
                     
            //            StrAction = "Update";
            //            BtnSubmit.Text = "&Update";
            //            string sp = (Convert.ToString(GrdSCharMatrix.CurrentRow.Cells[0].Value));
            //            string[] sps;
            //            sps = sp.Split("/".ToCharArray());
            //            TxtEntryNo.Text = sps[0].Substring(sps[0].Length - 5, 5);
            //            //TxtAccYear.Text = sps[1];
            //            DisplayHeaderTable(Convert.ToString(GrdSCharMatrix.CurrentRow.Cells[0].Value), "SelectHd");
            //            DisplayDtTable(Convert.ToString(GrdSCharMatrix.CurrentRow.Cells[0].Value),"SelectDt");

            //            TblCtrlTeamFeasb.SelectedTab = Add;

            //            SW.SWFormButtonStatus(this, "Update");
            //        }
            //        else if (GrdSCharMatrix.CurrentCell.ColumnIndex == 4)
            //        {
            //            //FrmProcessInput_Activated("", e);
            //            //if (MdlAuto.StrDelete == "0")
            //            //{
            //            //    MessageBox.Show("Delete not allow", CompanyName);
            //            //    return;
            //            //}

            //            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
            //            {
            //                String StrDeleteErrorResult;
            //                DataTable DeleteDtData = new DataTable();
            //                DeleteDtData = BL.DeleteCharMatrix(Convert.ToString(GrdSCharMatrix.CurrentRow.Cells[0].Value), "Delete");
            //                StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
            //                if (StrDeleteErrorResult == "547")
            //                {
            //                    MessageBox.Show("Referance Key Error", SW.strCompanyName);
            //                }
            //                else if (StrDeleteErrorResult == "No Error")
            //                {
            //                    MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
            //                    TxtSEntryNo.Clear();
            //                    FillGrid();
            //                }
            //                else
            //                {
            //                    MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
            //                }
            //            }
            //        }
            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        public void DisplayHeaderTable(String EntryNo,String FlagType)
        {
            DataSet DS = new DataSet();
            DS = BL.SelectCharMatrix(EntryNo, "SelectHd");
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
                txtAccYear.Text = DS.Tables[0].Rows[0]["AccYear"].ToString();
                TxtPartNo.Text = DS.Tables[0].Rows[0]["PartNo"].ToString();
                TxtPartName.Text = DS.Tables[0].Rows[0]["PartName"].ToString();
                TxtCustcode.Text = DS.Tables[0].Rows[0]["CustomerCode"].ToString();
                TxtCustName.Text = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", DS.Tables[0].Rows[0]["CustomerCode"].ToString());
                TxtLocationCode.Text = DS.Tables[0].Rows[0]["LocationCode"].ToString();
                TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                TxtPrepared.Text = DS.Tables[0].Rows[0]["PreparedBy"].ToString();
                TxtApproved.Text = DS.Tables[0].Rows[0]["ApprovedBy"].ToString();
                

            }
        }

        public void DisplayDtTable(String EntryNo, String FlagType)
        {
            FlexGrdMatrix.Cols[1].AllowEditing = true;
            FlexGrdMatrix.Cols[2].AllowEditing = true;
            FlexGrdMatrix.Cols[3].AllowEditing = true;
            //FlexGrdMatrix.Rows.Count = 2;
            //DataSet DS = new DataSet();
            //DS = BL.SelectCharMatrix(EntryNo, "SelectDt");
            //int row = DS.Tables[0].Rows.Count;
            //if (row > 0)
            //{

            //    for (int i = 0; i < row ; i++)
            //    {
            //        FlexGrdMatrix.Rows.Add();
            //        FlexGrdMatrix[i + 2, 1] = DS.Tables[0].Rows[i]["DimensionNo"].ToString();
            //        FlexGrdMatrix[i + 2, 2] = DS.Tables[0].Rows[i]["Description"].ToString();
            //        FlexGrdMatrix[i + 2, 3] = DS.Tables[0].Rows[i]["Specification"].ToString();
            //        FlexGrdMatrix[i + 2, 4] = DS.Tables[0].Rows[i]["OperationNo1"].ToString();
            //        FlexGrdMatrix[i + 2, 5] = DS.Tables[0].Rows[i]["OperationNo2"].ToString();
            //        FlexGrdMatrix[i + 2, 6] = DS.Tables[0].Rows[i]["OperationNo3"].ToString();
            //        FlexGrdMatrix[i + 2, 7] = DS.Tables[0].Rows[i]["OperationNo4"].ToString();
            //        //FlexGrdMatrix[i + 2, 9] = DS.Tables[0].Rows[i]["OperationNo6"].ToString();
            //        //FlexGrdMatrix[i + 2, 10] = DS.Tables[0].Rows[i]["OperationNo7"].ToString();

            //    }
            //}
            //SW.SWRowHeaderNoComp(FlexGrdMatrix);
           
            DataTable dt = new DataTable();
            dt = BL.SelectCharacteristicMatrix(EntryNo, "FlowProcessEdit");
          

            if (dt.Rows.Count > 0)
            {
                FlexGrdMatrix.Cols[1].AllowEditing = true;
                FlexGrdMatrix.Cols[2].AllowEditing = true;
                FlexGrdMatrix.Cols[3].AllowEditing = true;
                //FlexGrdMatrix.AllowMerging = AllowMergingEnum.FixedOnly;
                FlexGrdMatrix.Rows.Count = 2;
                //FlexGrdMatrix.Rows.Fixed = 2;
                FlexGrdMatrix.Cols.Count = 4;
                //FlexGrdMatrix.Cols.Fixed = 4;
                FlexGrdMatrix[0, 0] = "SI.No";
                FlexGrdMatrix[1, 0] = "SI.No";
                FlexGrdMatrix[0, 1] = "DimensionNo";
                FlexGrdMatrix[1, 1] = "DimensionNo";
                FlexGrdMatrix[0, 2] = "Description";
                FlexGrdMatrix[1, 2] = "Description";
                FlexGrdMatrix[0, 3] = "Specification";
                FlexGrdMatrix[1, 3] = "Specification";
                //GrdFill();
                String FixedMatrix = "";
              
                for (int i = 0; i < dt.Rows.Count; i++)
                {

                    //if (SW.SWFlexGridCheckReapted(FlexGrdMatrix, dt.Rows[i]["OperationNo1"].ToString(), FlexGrdMatrix.Cols.Count - 1))
                    //{
                    if (FixedMatrix != dt.Rows[i]["OperationNo1"].ToString())
                    {
                        FixedMatrix = dt.Rows[i]["OperationNo1"].ToString();
                        FlexGrdMatrix.Cols.Count += 1;
                        FlexGrdMatrix[0, FlexGrdMatrix.Cols.Count - 1] = "OperationNo";
                        FlexGrdMatrix[1, FlexGrdMatrix.Cols.Count - 1] = dt.Rows[i]["OperationNo1"].ToString();
                        FlexGrdMatrix.Cols[FlexGrdMatrix.Cols.Count - 1].DataType = typeof(Boolean);
                    }
                    
                }

                FlexGrdMatrix.Rows.Count = 2;
                DataSet DS = new DataSet();
                DS = BL.SelectCharMatrix(EntryNo, "SelectDt");
                int row = DS.Tables[0].Rows.Count;
                //FlexGrdMatrix.AllowMerging = AllowMergingEnum.FixedOnly;
                FlexGrdMatrix.Cols[1].AllowEditing = true;
                FlexGrdMatrix.Cols[2].AllowEditing = true;
                FlexGrdMatrix.Cols[3].AllowEditing = true;
                if (row > 0)
                {
                    String FixedDimension = "";
                    for (int i = 0; i < row; i++)
                    {
                        if (FixedDimension != DS.Tables[0].Rows[i]["DimensionNo"].ToString())
                        {
                            FixedDimension = DS.Tables[0].Rows[i]["DimensionNo"].ToString();

                            FlexGrdMatrix.Rows.Add();
                            FlexGrdMatrix[FlexGrdMatrix.Rows.Count - 1, 1] = DS.Tables[0].Rows[i]["DimensionNo"].ToString();
                            FlexGrdMatrix[FlexGrdMatrix.Rows.Count - 1, 2] = DS.Tables[0].Rows[i]["Description"].ToString();
                            FlexGrdMatrix[FlexGrdMatrix.Rows.Count - 1, 3] = DS.Tables[0].Rows[i]["Specification"].ToString();
                        }
                        //FlexGrdMatrix[i + 2, 4] = DS.Tables[0].Rows[i]["OperationNo1"].ToString();

                        //FlexGrdMatrix[i + 2, 6] = DS.Tables[0].Rows[i]["OperationNo3"].ToString();
                        //FlexGrdMatrix[i + 2, 7] = DS.Tables[0].Rows[i]["OperationNo4"].ToString();
                        //FlexGrdMatrix[i + 2, 9] = DS.Tables[0].Rows[i]["OperationNo6"].ToString();
                        //FlexGrdMatrix[i + 2, 10] = DS.Tables[0].Rows[i]["OperationNo7"].ToString();
                        for (int j = 4; j < FlexGrdMatrix.Cols.Count; j++)
                        {
                            if (FlexGrdMatrix[1, j].ToString() == DS.Tables[0].Rows[i]["OperationNo1"].ToString())
                            {
                                FlexGrdMatrix[FlexGrdMatrix.Rows.Count - 1, j] = DS.Tables[0].Rows[i]["OperationNo2"].ToString();
                            }
                        }

                        for (int j = 4; j < FlexGrdMatrix.Cols.Count; j++)
                        {
                            var Results = from Row in dt.AsEnumerable()
                                          where Row.Field<string>("OperationNo1") == Convert.ToString(FlexGrdMatrix[0, j]) &&
                                          Row.Field<string>("DimensionNo") == Convert.ToString(dt.Rows[i]["DimensionNo"].ToString())
                                          select Row;
                            DataTable Found1 = new DataTable();
                            if (Results.Any())
                            {
                                Found1 = Results.CopyToDataTable();
                            }
                            if (Found1.Rows.Count > 0)
                            {
                                FlexGrdMatrix[FlexGrdMatrix.Rows.Count - 1, j] = true;
                            }

                        }
                        //}
                    }
                   
                }
                SW.SWRowHeaderNocomp1(FlexGrdMatrix);
                
                //DataTable dtEop = new DataTable();
                //dtEop = BL.SelectCharacteristicMatrix(EntryNo, "FlowProcessEditop");


                //for (int k1 = 0; k1 < dtEop.Rows.Count; k1++)
                //{
                //    FlexGrdMatrix.Rows.Count += 1;
                //    FlexGrdMatrix[FlexGrdMatrix.Rows.Count - 1, 0] = k1 + 1;
                //    FlexGrdMatrix[FlexGrdMatrix.Rows.Count - 1, 1] = dtEop.Rows[k1]["DimensionNo"].ToString();
                //    FlexGrdMatrix[FlexGrdMatrix.Rows.Count - 1, 2] = dtEop.Rows[k1]["Description"].ToString();
                //    FlexGrdMatrix[FlexGrdMatrix.Rows.Count - 1, 3] = dtEop.Rows[k1]["Specification"].ToString();
                //    if (dtEop.Rows.Count > 0)
                //    {

                //        //for (int k = 0; k < dtEop.Rows.Count; k++)
                //        //{

                //        for (int j = 4; j < FlexGrdMatrix.Cols.Count; j++)
                //        {
                //            FlexGrdMatrix.Rows.Add();
                //            FlexGrdMatrix[0, FlexGrdMatrix.Cols.Count - 1] = "OperationNo";
                //            FlexGrdMatrix[1, FlexGrdMatrix.Cols.Count - 1] = dt.Rows[k1]["OperationNo1"].ToString();
                //            FlexGrdMatrix[k1, j] = dtEop.Rows[k1]["OperationNo2"].ToString();
                //        }
                //        //for (int i = 0; i < dtEop.Rows.Count; i++)
                //        //{
                //        //    FlexGrdMatrix.Cols.Count += 1;
                //        //    //FlexGrdMatrix[0, FlexGrdMatrix.Cols.Count - 1] = "OperationNo";
                //        //    FlexGrdMatrix[1, FlexGrdMatrix.Cols.Count - 1] = dt.Rows[i]["OperationNo2"].ToString();

                //    }
                //}
                //}
                FlexGrdMatrix.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.RestrictCols;
               
                FlexGrdMatrix.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.Free;

                FlexGrdMatrix.Rows[1].AllowMerging = true;
                FlexGrdMatrix.Rows[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
               

                FlexGrdMatrix.Cols[0].AllowMerging = true;
                FlexGrdMatrix.Cols[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                FlexGrdMatrix.Cols[1].AllowMerging = true;
                FlexGrdMatrix.Cols[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                FlexGrdMatrix.Cols[2].AllowMerging = true;
                FlexGrdMatrix.Cols[2].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                FlexGrdMatrix.Rows[0].AllowMerging = true;
                FlexGrdMatrix.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                FlexGrdMatrix.Cols[3].AllowMerging = true;

                FlexGrdMatrix.Cols[3].AllowMerging = true;

            }
        }
           

        private void FrmCharacteristicMatrix_Activated(object sender, EventArgs e)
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

        private void GrdFill()
        {

            //FlexGrdMatrix.Rows.Count = 3;
            //FlexGrdMatrix.Rows.Fixed = 2;
             
            //int s = 0;

            //s = DtData.Rows.Count * 1;
            //FlexGrdMatrix.Cols.Count = s + 4;
            //GrdProcessPart.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
            FlexGrdMatrix.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.RestrictCols;
            //FlexGrdMatrix.Clear();
            FlexGrdMatrix.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.Free;

            FlexGrdMatrix.Rows[1].AllowMerging = true;
            FlexGrdMatrix.Rows[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            //FlexGrdMatrix.Rows[2].AllowMerging = true;
            //FlexGrdMatrix.Rows[2].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

            FlexGrdMatrix.Cols[0].AllowMerging = true;
            FlexGrdMatrix.Cols[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FlexGrdMatrix.Cols[1].AllowMerging = true;
            FlexGrdMatrix.Cols[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FlexGrdMatrix.Cols[2].AllowMerging = true;
            FlexGrdMatrix.Cols[2].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FlexGrdMatrix.Rows[0].AllowMerging = true;
            FlexGrdMatrix.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FlexGrdMatrix.Cols[3].AllowMerging = true;

            FlexGrdMatrix.Cols[3].AllowMerging = true;
            //FlexGrdMatrix.Cols[3].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            //FlexGrdMatrix.Cols[4].AllowMerging = true;
            //FlexGrdMatrix.Cols[4].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            //FlexGrdMatrix.Cols[5].AllowMerging = true;
            //FlexGrdMatrix.Cols[5].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            //FlexGrdMatrix.Cols[6].AllowMerging = true;
            //FlexGrdMatrix.Cols[6].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            //FlexGrdMatrix.Cols[7].AllowMerging = true;
            //FlexGrdMatrix.Cols[7].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            //FlexGrdMatrix.Cols[8].AllowMerging = true;
            //FlexGrdMatrix.Cols[8].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

            FlexGrdMatrix[0, 0] = "SI.No";
            FlexGrdMatrix[1, 0] = "SI.No";
            FlexGrdMatrix[0, 1] = "DimensionNo";
            FlexGrdMatrix[1, 1] = "DimensionNo";
            FlexGrdMatrix[0, 2] = "Description";
            FlexGrdMatrix[1, 2] = "Description";
            FlexGrdMatrix[0, 3] = "Specification";
            FlexGrdMatrix[1, 3] = "Specification";
            //FlexGrdMatrix[0, 4] = "OperationNo";
            //FlexGrdMatrix[0, 5] = "OperationNo";
            //FlexGrdMatrix[0, 6] = "OperationNo";
            //FlexGrdMatrix[0, 7] = "OperationNo";
            //FlexGrdMatrix[0, 8] = "OperationNo";
            if (TxtLocationCode.Text != "")
            {

                DataTable dt2 = BL.SelectCharacteristicMatrix(TxtPartNo.Text, "CheckRepeat");
                    if (dt2.Rows.Count > 0)
                    {
                        if (Convert.ToInt32(dt2.Rows[0]["Data"]) > 0)
                        {
                            MessageBox.Show("Already Processed", SW.strCompanyName);
                            return;
                        }
                    }
                    DataTable dt1 = new DataTable();
            
                    dt1 = BL.SelectCharacteristicMatrix(TxtPartNo.Text, "Operation");
                    if (dt1.Rows.Count > 0)
                    {
                        FlexGrdMatrix.Cols.Count = 5;
                        for (int i = 0; i < dt1.Rows.Count; i++)
                        {
                            FlexGrdMatrix.Cols.Add();
                            FlexGrdMatrix[0, 4 + i] = "OperationNo";
                            FlexGrdMatrix[1, 4 + i] = dt1.Rows[i]["process"].ToString();
                            FlexGrdMatrix.Cols[4 + i].DataType = typeof(Boolean);
                        }
                    }
                    DataTable dt = new DataTable();
                    dt = BL.SelectCharacteristicMatrix(TxtPartNo.Text, "SelectDt");
                 
                    if (dt.Rows.Count > 0)
                    {
                        FlexGrdMatrix.Rows.Count = 1;
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {
                            FlexGrdMatrix.Rows.Add();
                            FlexGrdMatrix[i + 1, 1] = dt.Rows[i]["DimensionNo"].ToString();
                            FlexGrdMatrix[i + 1, 2] = dt.Rows[i]["Description"].ToString();
                            FlexGrdMatrix[i + 1, 3] = dt.Rows[i]["Specification"].ToString();
                            for (int j = 0; j < dt1.Rows.Count; j++)
                            {
                                FlexGrdMatrix[i + 1, j + 3] = "0.00";
                            }
                        }
                        SW.SWRowHeaderNocomp1(FlexGrdMatrix);


                        FlexGrdMatrix.AutoSizeCols();
                }
                else
                {
                    //MessageBox.Show("Select  LocationCode", SW.strCompanyName);
                }
            }
            else
            {
            //    MessageBox.Show("Select Location Name", SW.strCompanyName);
            }

           
        }

        private void TxtSEntryNo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSEntryNo.Text != "")
                {
                    GrdSCharMatrix.Rows.Count = 1;
                    DataSet DS = new DataSet();
                    DS = BL.SelectCharMatrix(TxtSEntryNo.Text, "SelectHd");
                    int row = DS.Tables[0].Rows.Count;
                    if (row > 0)
                    {
                        for (int i = 0; i < row; i++)
                        {
                            GrdSCharMatrix.Rows.Add();
                            GrdSCharMatrix[i + 1, 1] = DS.Tables[0].Rows[i]["EntryNo"].ToString();
                            GrdSCharMatrix[i + 1, 2] = DS.Tables[0].Rows[i]["PartNo"].ToString();
                            GrdSCharMatrix[i + 1, 3] = DS.Tables[0].Rows[i]["PartName"].ToString();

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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CharacteristicMatrix");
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
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Entry");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CharacteristicMatrix");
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
                        SW.SWComSearch("Select distinct b.ItemCode,a.ItemName,b.CustomerCode,c.CustomerName from Tbl_ItemHd a,Tbl_NpdPartMaster b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and b.CustomerCode=c.CustomerCode and b.ItemCode not in (select distinct d.PartNo from Tbl_CharMatrixHd d where b.ItemCode=d.PartNo)", "Part", "b.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Asc", "b.CustomerCode", "Customer Code", "C.CustomerName", "Customer Name", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Entry":
                        SW.SWComSearch("select distinct Entryno,PartNo from Tbl_CharMatrixHd ", "Entry", "Entryno", "PartNo", this, "", "Entry No", "Part No", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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
                        TxtCustcode.Text = FrmView.ListSubVar1;
                        TxtCustName.Text = FrmView.ListSubVar2;
                        GrdFill();
                        break;
                    case "ApprovedBy":
                        TxtApproved.Text = FrmView.ListSubVar;
                        break;
                    //case "Customer":
                    //    TxtCustcode.Text = FrmView.listvar;
                    //    TxtCustName.Text = FrmView.ListSubVar;
                    //    break;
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
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CharacteristicMatrix");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustcode_DoubleClick(object sender, EventArgs e)
        {
            //try
            //{
            //    Callsearch("Customer");
            //    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CharacteristicMatrix");
            //    FrmV.ShowDialog(this);
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtPartNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Part");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CharacteristicMatrix");
                FrmV.ShowDialog(this);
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CharacteristicMatrix");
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

        private void TxtCustcode_KeyPress(object sender, KeyPressEventArgs e)
        {
            //try
            //{
            //    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            //    {
            //        Callsearch("Customer");
            //        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CharacteristicMatrix");
            //        FrmV.ShowDialog(this);
            //        e.Handled = true;
            //    }
            //    e.Handled = true;
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtPartNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Part");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CharacteristicMatrix");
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

        private void TblCtrlTeamFeasb_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TblCtrlTeamFeasb.SelectedTab.Text == "Edit")
                {
                    SW.SWCntrlsClear(this);
                    //FlxGrdMeasureSysAnalysis.Rows.Count = 1;

                    CodeGen();
                    StrAction = "Save";
                    FillGrid();
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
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
            SW.SWRowHeaderNoComp(GrdSCharMatrix);
        }

        private void Add_Click(object sender, EventArgs e)
        {

        }

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {

        }

        private void GrdSCharMatrix_MouseClick(object sender, MouseEventArgs e)
        {
            try
            {
                if (GrdSCharMatrix.MouseRow > 0)
                {
                    int CurrentRow = GrdSCharMatrix.Row;
                    if (CurrentRow >= 1)
                    {
                        if (Convert.ToString(GrdSCharMatrix[CurrentRow, 1]) != "" || Convert.ToString(GrdSCharMatrix[CurrentRow, 1]) != null)
                        {
                            if (GrdSCharMatrix.ColSel == 5)
                            {
                                SW.SetFunctionalrights("NPD", "Characteristic Matrix");
                                //  MonthlySchedule_Activated("", e);
                                StrAction = "Update";
                                BtnSubmit.Text = "&Update";
                                string sp = Convert.ToString(GrdSCharMatrix[CurrentRow, 1]);
                                string[] sps;
                                sps = sp.Split("/".ToCharArray());
                                TxtEntryNo.Text = Convert.ToString(GrdSCharMatrix[CurrentRow, 1]).Substring(sps[0].Length - 5, 5);
                                //TxtSchAcc.Text = sps[1];
                                DisplayHeaderTable(sp, "SelectHd");
                                DisplayDtTable(sp, "SelectDt");

                                TblCtrlTeamFeasb.SelectedTab = Add;

                                SW.SWFormButtonStatus(this, "Update");

                                GrdSCharMatrix.Col = 1;
                                TxtPrepared.Text = MdlAuto.StrUserName;
                            }
                            else if (GrdSCharMatrix.ColSel == 6)
                            {

                                SW.SetFunctionalrights("NPD", "Characteristic Matrix");
                                StrAction = "Delete";
                                GrdSCharMatrix.Col = 1;
                                string SchNo = Convert.ToString(GrdSCharMatrix[CurrentRow, 1]);
                                //string TblSchNo = SW.SWGet_Name("MonthSchNo", "Tbl_SchMonthHd", "MonthSchNo", SchNo);
                                //if (SchNo == TblSchNo)
                                //{
                                //if (SW.ChkReverseData("This Schedule No", "Tbl_SchAmdHd", "MonthSchNo", Convert.ToString(GrdSCharMatrix[CurrentRow, 1]), "", "", "Schedule Amendment"))
                                //{
                                    if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                    {
                                        String StrDeleteErrorResult;
                                        DataTable DeleteDtData = new DataTable();
                                        DeleteDtData = BL.DeleteCharMatrix(Convert.ToString(GrdSCharMatrix[CurrentRow, 1]), "Delete");

                                        StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);

                                        MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                        GrdSCharMatrix.Rows.Count = 1;
                                        GrdSCharMatrix.Rows.Count = 2;
                                        SW.SWCntrlsClear(this);
                                        SW.SetFunctionalrights("NPD", "Characteristic Matrix");
                                        StrAction = "Save";
                                        SW.SWFormButtonStatus(this, "Save");
                                        FillGrid();
                                        TxtPrepared.Text = MdlAuto.StrUserName;
                                            //int Row = FlexGrdMatrix.Row;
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

        private void FlexGrdMatrix_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F2)
            {
                if (FlexGrdMatrix.Rows.Count > 1)
                {
                    SW.C1RowDelete(FlexGrdMatrix);
                    SW.SWRowHeaderNocomp(FlexGrdMatrix);
                    SW.SWRowHeaderNocomp1(FlexGrdMatrix);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                e.SuppressKeyPress = true;
                SW.C1RowInsert(FlexGrdMatrix);
                SW.SWRowHeaderNocomp(FlexGrdMatrix);
                SW.SWRowHeaderNocomp1(FlexGrdMatrix);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FlexGrdMatrix, FlexGrdMatrix.Cols.Count, 13);
                SW.SWRowHeaderNocomp(FlexGrdMatrix);
                SW.SWRowHeaderNocomp1(FlexGrdMatrix);
            }
        }

        private void BtnShowAll_Click_1(object sender, EventArgs e)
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
            SW.SWRowHeaderNoComp(GrdSCharMatrix);
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            SFill();
        }

        private void SFill()
        {
            GrdSCharMatrix.Rows.Count = 1;
            DataSet DS = new DataSet();
            DS = BL.SelectCharMatrix(TxtSEntryNo.Text, "Get");
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GrdSCharMatrix.Rows.Add();
                    GrdSCharMatrix[i + 1, 1] = DS.Tables[0].Rows[i]["EntryNo"].ToString();
                    GrdSCharMatrix[i + 1, 2] = DS.Tables[0].Rows[i]["EntryDate"].ToString();
                    GrdSCharMatrix[i + 1, 3] = DS.Tables[0].Rows[i]["CustomerCode"].ToString();

                }
            }
            SW.SWRowHeaderNocomp(GrdSCharMatrix);

        }

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Location");
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CharacteristicMatrix");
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustcode_KeyDown(object sender, KeyEventArgs e)
        {
            //try
            //{
            //    if (BtnSubmit.Text == "&Submit")
            //    {
            //        Callsearch("Customer");
            //        int keyCode = (int)Keys.F1;
            //        if ((int)e.KeyCode == keyCode)
            //        {
            //            Callsearch("Customer");
            //            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CharacteristicMatrix");
            //            FrmV.Show(this);
            //        }
            //        else
            //        {
            //            e.SuppressKeyPress = false;
            //            e.Handled = true;
            //        }
            //    }
            //    e.Handled = true;
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtPartNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Part");
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Part");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CharacteristicMatrix");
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void SWRowHeaderNoComp1(C1.Win.C1FlexGrid.C1FlexGrid gv)
        {
            if (gv.Rows.Count != 0)
            {
                for (int y = 1; y < gv.Rows.Count - 1; y++)
                {
                    gv[y + 1, 0] = "" + Convert.ToString(y) + "";
                }
            }
        }

        private void TxtApproved_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("ApprovedBy");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CharacteristicMatrix");
                    FrmV.Show(this);

                }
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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CharacteristicMatrix");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }
    }
}