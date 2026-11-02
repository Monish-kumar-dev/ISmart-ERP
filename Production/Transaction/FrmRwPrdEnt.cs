using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;
using System.Data.OleDb;

namespace SWOT_MFG
{
    public partial class FrmRwPrdEnt : Form
    {
        SWOTCommon SW = new SWOTCommon();       
        Blayer BL = new Blayer();       
        String StrAction, ErrorResult;
        int _intIncNo;

        DataTable DtData = new DataTable();
        DataRow DRow;

        public FrmRwPrdEnt()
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


        private void FrmRwPrdEnt_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar == 13)
                {
                    SW.SWFormKeyPress(this, e.KeyChar);
                }
                SW.EscapeEvent(this, e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void FrmRwPrdEnt_Load(object sender, EventArgs e)
        {
            try
            {
                label1.Visible = false;
                TxtUnit.Visible = false;
                CodeGen();
                SW.SWGridColor(GrdType);
                SW.SWRowHeaderNo(GrdType);
                SW.SWGridColor(GrdRwPrdEnt );
                SW.SWRowHeaderNo(GrdRwPrdEnt);
                SW.SetFunctionalrights("Production", "Deviation Entry");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                GrdRwPrdEnt.Focus();
                //FillGrid();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void CodeGen()
        {
            try
            {
                if ((BtnSubmit.Text == "&Submit") & (StrAction != "Delete"))
                {
                    _intIncNo = SW.SWGetMaxCode1("Tbl_RwPrdEntHd", "IncNo", "LocationCode", TxtLocationCode.Text, "AccYear", SWOT_MFG.MdlAuto.StrAccYear);

                   // _intIncNo = SW.SWGetMaxCode("Tbl_RwPrdEntHd", "IncNo", "", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, "");
                    TxtRwNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo));
                    TxtRwDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
                    //TxtUnit.Text = MdlAuto.StrLoginUnit;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        public void ChangeRecord(String StrAction)
        {
            try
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
                else if (StrAction == "Delete")
                {
                    StrFlagtype = "Delete";
                    InsertTable(StrFlagtype);
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }
      
        private void InsertTable(string Type)
        {
            try
            {
                if (StrAction == "Save")
                {
                    CodeGen();
                }
                DataTable DtInsert = new DataTable();
                DataTable DtData = new DataTable();
                DataTable DtAllocate = new DataTable();
                string com = TxtLocationCode.Text + TxtRwNo.Text + "/" + TxtAccYear.Text;
                DataRow DRow = null;
                DtData.Columns.Add(new DataColumn("ReworkNo", typeof(String)));
                DtData.Columns.Add(new DataColumn("ProductionNo", typeof(String)));
                DtData.Columns.Add(new DataColumn("ProductionDate", typeof(String)));
                DtData.Columns.Add(new DataColumn("MachineCode", typeof(String)));
                DtData.Columns.Add(new DataColumn("MachineName", typeof(String)));
                DtData.Columns.Add(new DataColumn("Shift", typeof(String)));
                DtData.Columns.Add(new DataColumn("JobCardNo", typeof(String)));
                DtData.Columns.Add(new DataColumn("PartNo", typeof(String)));
                DtData.Columns.Add(new DataColumn("PartName", typeof(String)));
                DtData.Columns.Add(new DataColumn("RetItemCode", typeof(String)));
                DtData.Columns.Add(new DataColumn("RetItemName", typeof(String)));
                DtData.Columns.Add(new DataColumn("ReworkQty", typeof(String)));
                DtData.Columns.Add(new DataColumn("AccQty", typeof(String)));
                DtData.Columns.Add(new DataColumn("RejectQty", typeof(String)));
                DtData.Columns.Add(new DataColumn("EmployeeCode", typeof(String)));
                DtData.Columns.Add(new DataColumn("EmployeeName", typeof(String)));
                DtData.Columns.Add(new DataColumn("Remarks", typeof(String)));
                DtData.Columns.Add(new DataColumn("SINO", typeof(int)));

                for (int i = 0; i < GrdRwPrdEnt.RowCount - 1; i++)
                {
                    DRow = DtData.NewRow();
                    DRow["ReworkNo"] = Convert.ToString(com);
                    DRow["ProductionNo"] = Convert.ToString(GrdRwPrdEnt.Rows[i].Cells[0].Value);
                    DRow["ProductionDate"] = Convert.ToString(GrdRwPrdEnt.Rows[i].Cells[1].Value);
                    DRow["MachineCode"] = Convert.ToString(GrdRwPrdEnt.Rows[i].Cells[2].Value);
                    DRow["MachineName"] = Convert.ToString(GrdRwPrdEnt.Rows[i].Cells[3].Value);
                    DRow["Shift"] = Convert.ToString(GrdRwPrdEnt.Rows[i].Cells[4].Value);
                    DRow["JobCardNo"] = Convert.ToString(GrdRwPrdEnt.Rows[i].Cells[5].Value);
                    DRow["PartNo"] = Convert.ToString(GrdRwPrdEnt.Rows[i].Cells[6].Value);
                    DRow["PartName"] = Convert.ToString(GrdRwPrdEnt.Rows[i].Cells[7].Value);
                    DRow["RetItemCode"] = Convert.ToString(GrdRwPrdEnt.Rows[i].Cells[8].Value);
                    DRow["RetItemName"] = Convert.ToString(GrdRwPrdEnt.Rows[i].Cells[9].Value);
                    DRow["ReworkQty"] = Convert.ToDouble(GrdRwPrdEnt.Rows[i].Cells[10].Value);
                    DRow["AccQty"] = Convert.ToDouble(GrdRwPrdEnt.Rows[i].Cells[11].Value);
                    DRow["RejectQty"] = Convert.ToDouble(GrdRwPrdEnt.Rows[i].Cells[12].Value);
                    DRow["EmployeeCode"] = Convert.ToString(GrdRwPrdEnt.Rows[i].Cells[13].Value);
                    DRow["EmployeeName"] = Convert.ToString(GrdRwPrdEnt.Rows[i].Cells[14].Value);
                    DRow["Remarks"] = Convert.ToString(GrdRwPrdEnt.Rows[i].Cells[15].Value);
                    DRow["SINo"] = Convert.ToInt32(i + 1);
                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;
                }

                DtInsert = BL.RwPrdEnt(com.ToString(), TxtRwDate.Text, TxtRwNo.Text, TxtAccYear.Text, TxtRemarks.Text, SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")),
                Type, DtAllocate, TxtLocationCode.Text,CmbReworkFrom.Text );
              
                ErrorResult = BL.checkErrorinDatatable(DtInsert);
                if (ErrorResult == "No Error" || ErrorResult == "No Records")
                {
                    MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    DtData.Rows.Clear();
                    GrdRwPrdEnt.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    SW.SetFunctionalrights("Production", "Deviation Entry");
                    StrAction = "Save";
                    SW.SWFormButtonStatus(this, "Save");
                    GrdRwPrdEnt.Focus();
                    FillGrid();
                    CodeGen();
                }
                else
                {
                    MessageBox.Show("Error Result :" + ErrorResult.ToString());
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }
      
        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "Rework":
                        SW.SWComSearch("select ReworkNo,ReworkDate from Tbl_RwPrdEntHd", "Rework", "ReworkNo", "ReworkDate", this, "", "Rework No", "Rework Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "OPCODE":
                        SW.SWComSearch("select   a.RetItemCode ,a.RetItemName   from tbl_flowprocessdt as a , tbl_operation as b where a.opcode=b.OperationCode  and a.OpNo >= (select OpNo from tbl_flowprocessdt where itemcode+'-'+opcode='" + GrdRwPrdEnt.CurrentRow.Cells[6].Value + "') and   a.itemcode in (select itemcode from tbl_flowprocessdt where itemcode+'-'+opcode='" + GrdRwPrdEnt.CurrentRow.Cells[6].Value + "')", "OPCODE", "a.RetItemCode", "a.RetItemName", this, "where", "RetItemcode ", "RetItem Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                               
                        break;
                    case "Production":
                        SW.SWComSearch("select ProdNo,ProdDate,MachineCode,MachineName,JobCardNo,OperationCode,OperationName from ViwRwProdEntry", "Production", "ProdNo", "ProdDate", this, "", "Production No", "Production Date", "Desc", "MachineCode", "Machine Code", "MachineName", "Machine Name", "JobCardNo", "JobCard No", "OperationCode", "Return Item Code", "OperationName", "Return Item Name", "", 0, "");
                        break;
                    case "Jobcardno":

                         
                                SW.SWComSearch("select JobCardNo,ProdCode,ProdName,uom,ReWorkQty from ViwInhouseReworkPnd where type='" + CmbReworkFrom.Text + "'", "Jobcardno", "JobCardNo", "ProdCode", this, "where", "JobCard No", "Part No", "Desc", "ProdName", "Part Name", "uom", "Uom", "ReWorkQty", "ReWorkQty", "", "", "", "", "", 0, "");
 

                           break;

                    case "Employee":
                        SW.SWComSearch("select EmployeeCode,EmployeeName from Tbl_EmployeeMaster b", "Employee", "EmployeeCode", "EmployeeName", this, "", "Employee Code", "Employee Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Location":
                         SW.SWComSearch("select distinct LocationCode,LocationName from Tbl_Location", "Location", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        //String StrSql = "SELECT distinct A.LocationCode , B.LocationName FROM UserLocation A JOIN Tbl_Location B ON A.LocationCode = B.LocationCode WHERE A.UserName= '" + MdlAuto.StrUserName + "'";
                        //SW.SWComSearch(StrSql, "Location", "A.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "ASC", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                    case "Rework":
                        TxtSRework.Text = FrmView.listvar;
                        break;
                    case "Location":
                        TxtLocationCode.Text = FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar;
                         
                        break;
                    case "Production":
                        int RowCount = GrdRwPrdEnt.RowCount;
                        if ((GrdRwPrdEnt.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            if (SW.SWGridCheckReaptedThree(GrdRwPrdEnt, FrmView.listvar, FrmView.ListSubVar3, FrmView.ListSubVar4, 0, 5, 8))
                            {
                                SqlConnection con;
                                con = SW.SwotConnection();
                                DataSet DS = new DataSet();
                                String StrSql = "Select * from ViwRwProdEntry a where ProdNo='" + FrmView.listvar + "' and JobCardNo='" + FrmView.ListSubVar3 + "' and OperationCode='" + FrmView.ListSubVar4 + "'";
                                SqlDataAdapter SDA = new SqlDataAdapter(StrSql, con);
                                SDA.Fill(DS);
                                int row = DS.Tables[0].Rows.Count;
                                GrdRwPrdEnt.Rows.Clear();
                                for (int i = 0; i <= DS.Tables[0].Rows.Count - 1; i++)
                                {
                                    GrdRwPrdEnt.Rows.Add();
                                    GrdRwPrdEnt.Rows[i].Cells[0].Value = FrmView.listvar;
                                    GrdRwPrdEnt.Rows[i].Cells[1].Value = Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy");
                                    GrdRwPrdEnt.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["MachineCode"].ToString();
                                    GrdRwPrdEnt.Rows[i].Cells[3].Value = DS.Tables[0].Rows[i]["MachineName"].ToString();
                                    GrdRwPrdEnt.Rows[i].Cells[4].Value = DS.Tables[0].Rows[i]["Shift"].ToString();
                                    GrdRwPrdEnt.Rows[i].Cells[5].Value = DS.Tables[0].Rows[i]["JobCardNo"].ToString();
                                    GrdRwPrdEnt.Rows[i].Cells[6].Value = DS.Tables[0].Rows[i]["PartCode"].ToString();
                                    GrdRwPrdEnt.Rows[i].Cells[7].Value = DS.Tables[0].Rows[i]["PartName"].ToString();
                                    GrdRwPrdEnt.Rows[i].Cells[8].Value = DS.Tables[0].Rows[i]["OperationCode"].ToString();
                                    GrdRwPrdEnt.Rows[i].Cells[9].Value = DS.Tables[0].Rows[i]["OperationName"].ToString();
                                    GrdRwPrdEnt.Rows[i].Cells[10].Value = DS.Tables[0].Rows[i]["RwQty"].ToString();
                                    //GrdRwPrdEnt.Rows[i].Cells[13].Value = DS.Tables[0].Rows[i]["EmployeeCode"].ToString();
                                    //GrdRwPrdEnt.Rows[i].Cells[13].Value = DS.Tables[0].Rows[i]["EmployeeName"].ToString();
                                    GrdRwPrdEnt.Rows[i].Cells[13].Value = SW.SWGet_Name("EmployeeCode", "Tbl_EmployeeMaster", "EmployeeType", Convert.ToString(GrdRwPrdEnt.Rows[i].Cells[5].Value));
                                    GrdRwPrdEnt.Rows[i].Cells[14].Value = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", Convert.ToString(GrdRwPrdEnt.Rows[i].Cells[5].Value));
                                    GrdRwPrdEnt.Rows[i].Cells[11].Selected = true;
                                    GrdRwPrdEnt.CurrentCell = GrdRwPrdEnt.Rows[i].Cells[11];
                                }
                            }
                            else
                            {
                                MessageBox.Show("This Production Already Exist", SW.strCompanyName);
                            }
                        }
                        else
                        {
                            if (SW.SWGridCheckReaptedThree(GrdRwPrdEnt, FrmView.listvar, FrmView.ListSubVar3, FrmView.ListSubVar4, 0, 5, 8))
                            {
                                RowCount = GrdRwPrdEnt.RowCount;
                                GrdRwPrdEnt.Rows.Add();
                                SqlConnection con;
                                con = SW.SwotConnection();
                                DataSet DS = new DataSet();
                                String StrSql = "Select * from ViwRwProdEntry a,Tbl_EmployeeMaster b where ProdNo='" + FrmView.listvar + "' and JobCardNo='" + FrmView.ListSubVar3 + "' and OperationCode='" + FrmView.ListSubVar4 + "'";
                                SqlDataAdapter SDA = new SqlDataAdapter(StrSql, con);
                                int row = DS.Tables[0].Rows.Count;
                                GrdRwPrdEnt.Rows.Clear();
                                for (int i = 0; i <= DS.Tables[0].Rows.Count - 1; i++)
                                {
                                    GrdRwPrdEnt.CurrentRow.Cells[0].Value = FrmView.listvar;
                                    GrdRwPrdEnt.CurrentRow.Cells[1].Value = Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy");
                                    GrdRwPrdEnt.CurrentRow.Cells[2].Value = DS.Tables[0].Rows[i]["MachineCode"].ToString();
                                    GrdRwPrdEnt.CurrentRow.Cells[3].Value = DS.Tables[0].Rows[i]["MachineName"].ToString();
                                    GrdRwPrdEnt.CurrentRow.Cells[4].Value = DS.Tables[0].Rows[i]["Shift"].ToString();
                                    GrdRwPrdEnt.CurrentRow.Cells[5].Value = DS.Tables[0].Rows[i]["JobCardNo"].ToString();
                                    GrdRwPrdEnt.CurrentRow.Cells[6].Value = DS.Tables[0].Rows[i]["PartCode"].ToString();
                                    GrdRwPrdEnt.CurrentRow.Cells[7].Value = DS.Tables[0].Rows[i]["PartName"].ToString();
                                    GrdRwPrdEnt.CurrentRow.Cells[8].Value = DS.Tables[0].Rows[i]["OperationCode"].ToString();
                                    GrdRwPrdEnt.CurrentRow.Cells[9].Value = DS.Tables[0].Rows[i]["OperationName"].ToString();
                                    GrdRwPrdEnt.CurrentRow.Cells[10].Value = DS.Tables[0].Rows[i]["RwQty"].ToString();
                                    //GrdRwPrdEnt.Rows[i].Cells[13].Value = SW.SWGet_Name("EmployeeCode", "Tbl_EmployeeMaster", "EmployeeType", Convert.ToString(GrdRwPrdEnt.Rows[i].Cells[5].Value));
                                    //GrdRwPrdEnt.Rows[i].Cells[14].Value = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", Convert.ToString(GrdRwPrdEnt.Rows[i].Cells[5].Value));
                                }
                                GrdRwPrdEnt.CurrentRow.Cells[11].Selected = true;
                                GrdRwPrdEnt.CurrentCell = GrdRwPrdEnt.CurrentRow.Cells[11];
                            }
                            else
                            {
                                MessageBox.Show("This Production Already Exist", SW.strCompanyName);
                            }
                        }
                        break;

                    case"Jobcardno":
                        int RowCount1 = GrdRwPrdEnt.RowCount;
                        if ((GrdRwPrdEnt.CurrentCell.RowIndex + 1) == RowCount1)
                        {
                            if (SW.SWGridCheckReaptedTwo(GrdRwPrdEnt, FrmView.listvar, FrmView.ListSubVar, 5, 6))
                            {

                                GrdRwPrdEnt.Rows.Add();
                                GrdRwPrdEnt.Rows[RowCount1-1].Cells[5].Value = FrmView.listvar;
                                GrdRwPrdEnt.Rows[RowCount1-1].Cells[6].Value = FrmView.ListSubVar;
                                GrdRwPrdEnt.Rows[RowCount1-1].Cells[7].Value = FrmView.ListSubVar1;
                                GrdRwPrdEnt.Rows[RowCount1-1].Cells[10].Value = FrmView.ListSubVar3;
                                GrdRwPrdEnt.Rows[RowCount1-1].Cells[11].Value = FrmView.ListSubVar3;

                                GrdRwPrdEnt.CurrentCell = GrdRwPrdEnt.Rows[RowCount1-1].Cells[8];
                            }

                            else
                            {
                                MessageBox.Show("This Production Already Exist", SW.strCompanyName);
                            }
                        }
                        else
                        {
                            if (SW.SWGridCheckReaptedTwo(GrdRwPrdEnt, FrmView.listvar, FrmView.ListSubVar, 5, 6))
                            {
                                GrdRwPrdEnt.CurrentRow.Cells[5].Value = FrmView.listvar;
                                GrdRwPrdEnt.CurrentRow.Cells[6].Value = FrmView.ListSubVar;
                                GrdRwPrdEnt.CurrentRow.Cells[7].Value = FrmView.ListSubVar1;
                                GrdRwPrdEnt.CurrentRow.Cells[10].Value = FrmView.ListSubVar3;
                                GrdRwPrdEnt.CurrentRow.Cells[11].Value = FrmView.ListSubVar3;
                                 
                            }
                        }

                        break;
                    case "OPCODE":
                        if (SW.SWGridCheckReapted(GrdRwPrdEnt, FrmView.listvar, 8))
                        {
                            GrdRwPrdEnt.CurrentRow.Cells[8].Value = FrmView.listvar;
                            GrdRwPrdEnt.CurrentRow.Cells[9].Value = FrmView.ListSubVar;
                            

                        }
                        break;
                    case "Employee":
                            GrdRwPrdEnt.CurrentRow.Cells[13].Value = FrmView.listvar;
                            GrdRwPrdEnt.CurrentRow.Cells[14].Value = FrmView.ListSubVar;
                         
                   break;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        public void DisplayDtTable(String ReworkNo, String Type)
        {
            try
            {
                SqlConnection con;
                con = SW.SwotConnection();
                DataSet DS = new DataSet();
                DS = BL.SelectRwPrdEntDS(ReworkNo, Type);
                if (DS.Tables[0].Rows.Count > 0)
                {
                    GrdRwPrdEnt.Rows.Clear();
                    for (int i = 0; i <= DS.Tables[0].Rows.Count - 1; i++)
                    {
                        GrdRwPrdEnt.Rows.Add();
                        GrdRwPrdEnt.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["ProductionNo"].ToString();
                        String PrdDate;
                        PrdDate = DS.Tables[0].Rows[i]["ProductionDate"].ToString();
                        if (PrdDate.ToString() == "")
                        {
                            GrdRwPrdEnt.Rows[i].Cells[1].Value = "";
                        }
                        else
                        {
                            GrdRwPrdEnt.Rows[i].Cells[1].Value = Convert.ToDateTime(PrdDate).ToString("dd/MM/yyyy");
                        }
                        GrdRwPrdEnt.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["MachineCode"].ToString();
                        GrdRwPrdEnt.Rows[i].Cells[3].Value = DS.Tables[0].Rows[i]["MachineName"].ToString();
                        GrdRwPrdEnt.Rows[i].Cells[4].Value = DS.Tables[0].Rows[i]["Shift"].ToString();
                        GrdRwPrdEnt.Rows[i].Cells[5].Value = DS.Tables[0].Rows[i]["JobCardNo"].ToString();
                        GrdRwPrdEnt.Rows[i].Cells[6].Value = DS.Tables[0].Rows[i]["PartNo"].ToString();
                        GrdRwPrdEnt.Rows[i].Cells[7].Value = DS.Tables[0].Rows[i]["PartName"].ToString();
                        GrdRwPrdEnt.Rows[i].Cells[8].Value = DS.Tables[0].Rows[i]["RetItemCode"].ToString();
                        GrdRwPrdEnt.Rows[i].Cells[9].Value = DS.Tables[0].Rows[i]["RetItemName"].ToString();
                        GrdRwPrdEnt.Rows[i].Cells[10].Value = DS.Tables[0].Rows[i]["ReworkQty"].ToString();
                        GrdRwPrdEnt.Rows[i].Cells[11].Value = DS.Tables[0].Rows[i]["AccQty"].ToString();
                        GrdRwPrdEnt.Rows[i].Cells[12].Value = DS.Tables[0].Rows[i]["RejectQty"].ToString();
                        GrdRwPrdEnt.Rows[i].Cells[13].Value = DS.Tables[0].Rows[i]["EmployeeCode"].ToString();
                        GrdRwPrdEnt.Rows[i].Cells[13].Value = SW.SWGet_Name("EmployeeCode", "Tbl_EmployeeMaster", "EmployeeName", Convert.ToString(GrdRwPrdEnt.Rows[i].Cells[5].Value));
                        GrdRwPrdEnt.Rows[i].Cells[14].Value = DS.Tables[0].Rows[i]["EmployeeName"].ToString();
                        GrdRwPrdEnt.Rows[i].Cells[15].Value = DS.Tables[0].Rows[i]["Remarks"].ToString();
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        public void DisplayHeaderTable(String ReworkNo, String Type)
        {
            try
            {
                SqlConnection con;
                con = SW.SwotConnection();
                DataSet DS = new DataSet();
                DS = BL.SelectRwPrdEntDS(ReworkNo, Type);
                if (DS.Tables[0].Rows.Count > 0)
                {
                    for (int i = 0; i <= DS.Tables[0].Rows.Count - 1; i++)
                    {
                        TxtAccYear.Text = DS.Tables[0].Rows[i]["AccYear"].ToString();
                        if (Convert.ToString(DS.Tables[0].Rows[i]["ReworkDate"]) == "")
                        {
                            TxtRwDate.Text = "";
                        }
                        else
                        {
                            TxtRwDate.Text = (Convert.ToDateTime(DS.Tables[0].Rows[i]["ReworkDate"]).ToString("dd/MM/yyyy"));
                        }
                        TxtRemarks.Text = DS.Tables[0].Rows[i]["Remarks"].ToString();
                        TxtLocationCode.Text = DS.Tables[0].Rows[i]["LocationCode"].ToString();
                        TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", DS.Tables[0].Rows[i]["LocationCode"].ToString());
                        CmbReworkFrom.Text = DS.Tables[0].Rows[i]["Reworktype"].ToString();
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }  

        private void TxtRwNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }
     
        private void TxtRwDate_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtRwDate);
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
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }             
        }

        private void TxtRwDate_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(lbls2, lbldate, 0);
                lbldate.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void TxtRwDate_Leave(object sender, EventArgs e)
        {
            try
            {
                lbldate.Visible = false;
                if (TxtRwDate.Text.Length < 10)
                {
                    SW.IsDate(TxtRwDate.Text);
                    TxtRwDate.Clear();
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void Dtp1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtRwDate.Text = Convert.ToDateTime(Dtp1.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void GrdRwPrdEnt_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdRwPrdEnt.CurrentCell.ColumnIndex == 0)
                {
                    lblhelp1.Visible = true;
                }
                lblInsertrow.Visible = true;
                ChkQty();
                if (GrdRwPrdEnt.RowCount > 1)
                {
                    lbldelrow.Visible = true;
                }
                else
                {
                    lbldelrow.Visible = false;
                }
              
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdRwPrdEnt_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdRwPrdEnt.RowCount > 1)
                {
                    lbldelrow.Visible = true;
                }
                else
                {
                    lbldelrow.Visible = false;
                }
                ChkQty();
                lblhelp1.Visible = false;
                lblInsertrow.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }
     
        private void GrdRwPrdEnt_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdRwPrdEnt, 0, 13);
                }
                if ((int)e.KeyCode == keyCode)
                {
                    if (GrdRwPrdEnt.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("Production");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ReworkEnt");
                        FrmV.Show(this);
                    }
                    if (GrdRwPrdEnt.CurrentCell.ColumnIndex == 5)
                    {
                        Callsearch("Jobcardno");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ReworkEnt");
                        FrmV.Show(this);
                    }
                    if (GrdRwPrdEnt.CurrentCell.ColumnIndex == 8)
                    {
                        Callsearch("OPCODE");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ReworkEnt");
                        FrmV.Show(this);
                    }
                    if (GrdRwPrdEnt.CurrentCell.ColumnIndex == 13)
                    {
                        Callsearch("Employee");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ReworkEnt");
                        FrmV.Show(this);
                    }
                }
                else if (e.KeyCode == Keys.F2)
                {
                    SW.STRowDelete(GrdRwPrdEnt);
                }
                else if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdRwPrdEnt.Rows.Insert(GrdRwPrdEnt.CurrentRow.Index, DataGrid);
                }
                
                SW.SWRowHeaderNo(GrdRwPrdEnt);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void TxtAccYear_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void TxtAccYear_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void GrdRwPrdEnt_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdRwPrdEnt.CurrentCell.ColumnIndex == 0)
                {
                    Callsearch("Production");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ReworkEnt");
                    FrmV.Show(this);
                }
                if (GrdRwPrdEnt.CurrentCell.ColumnIndex == 8)
                {
                    Callsearch("OPCODE");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ReworkEnt");
                    FrmV.Show(this);
                }
                if (GrdRwPrdEnt.CurrentCell.ColumnIndex == 5)
                {
                    Callsearch("Jobcardno");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ReworkEnt");
                    FrmV.Show(this);
                }
                if (GrdRwPrdEnt.CurrentCell.ColumnIndex == 13)
                {
               
                     Callsearch("Employee");
                       SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ReworkEnt");
                    FrmV.Show(this);
                }


            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }             
        }

        private void GrdRwPrdEnt_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdRwPrdEnt);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void FrmRwPrdEnt_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("Production", "Deviation Entry");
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
                e.Cancel = true;
                SW.SWCallSave(this, "EXIT");
                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void GrdType_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdType.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdType.CurrentCell.ColumnIndex == 4)
                    {
                        FrmRwPrdEnt_Activated("", e);
                        SW.SetFunctionalrights("Production", "Deviation Entry");
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        string sp = (Convert.ToString(GrdType.CurrentRow.Cells[0].Value));
                        string[] sps;
                        sps = sp.Split("/".ToCharArray());
                       // TxtRwNo.Text = sps[0];
                          TxtRwNo.Text = sps[0].Substring(Convert.ToInt32(TxtLocationCode.Text.Length));
                        TxtAccYear.Text = sps[1];
                        DisplayDtTable(Convert.ToString(GrdType.CurrentRow.Cells[0].Value), "SelectDt");
                        DisplayHeaderTable(Convert.ToString(GrdType.CurrentRow.Cells[0].Value), "SelectHd");
                        TbCtrlRewProdEnt.SelectedTab = Add;
                        GrdRwPrdEnt.Focus();
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GrdType.CurrentCell.ColumnIndex == 5)
                    {
                        FrmRwPrdEnt_Activated("", e);
                            //if (MdlAuto.StrDelete == "0")
                            //{
                            //    MessageBox.Show("Delete not allow", CompanyName);
                            //    return;
                            //}

                        //if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        //{
                        //    String StrDeleteErrorResult;
                        //    DataTable DeleteDtData = new DataTable();
                        //    DeleteDtData = BL.SelectRwPrdEnt(Convert.ToString(GrdType.CurrentRow.Cells[0].Value), "Delete");
                        //    StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                        //    if (StrDeleteErrorResult == "547")
                        //    {
                        //        MessageBox.Show("Referance Key Error", SW.strCompanyName);
                        //    }
                        //    else if (StrDeleteErrorResult == "No Error")
                        //    {
                        //        MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                        //        TxtSRework.Clear();
                        //        FillGrid();
                        //    }
                        //    else
                        //    {
                        //        MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                        //    }                                                      
                        //}
                      
                        StrAction = "Delete";
                        if (SW.ChkReverseData("This Production No", "Tbl_PartStockTrans", "PGRNNO", Convert.ToString(GrdType.CurrentRow.Cells[0].Value), "TransFlag", "OUT", "Stock Next Level Moved"))
                        {
                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                string sp = (Convert.ToString(GrdType.CurrentRow.Cells[0].Value));
                                string[] sps;
                                sps = sp.Split("/".ToCharArray());
                                TxtRwNo.Text = sps[0].Substring(Convert.ToInt32(TxtLocationCode.Text.Length));
                                TxtAccYear.Text = sps[1];
                                DisplayDtTable(Convert.ToString(GrdType.CurrentRow.Cells[0].Value), "SelectDt");
                                DisplayHeaderTable(Convert.ToString(GrdType.CurrentRow.Cells[0].Value), "SelectHd");
                                sps = sp.Split("/".ToCharArray());
                                TxtRwNo.Text = sps[0].Substring(Convert.ToInt32(TxtLocationCode.Text.Length));
                                TxtAccYear.Text = sps[1];
                                ChangeRecord(StrAction);
                                DtData.Rows.Clear();
                                GrdRwPrdEnt.Rows.Clear();
                                TxtSRework.Clear();
                                SW.SWCntrlsClear(this);
                                FillGrid();
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void FrmRwPrdEnt_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsProduction", "Parent", "Rework Production Entry", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsProduction", "Parent", "Rework Production Entry", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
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
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void TxtSRework_TextChanged(object sender, EventArgs e)
        {
            try
            {
                GrdType.Rows.Clear();               
                DataSet DS = new DataSet();
                DS = BL.SelectRwPrdEntDS(TxtSRework.Text, "SelectHd");
                int row = DS.Tables[0].Rows.Count;
                GrdType.Rows.Clear();
                for (int i = 0; i < row; i++)
                {
                    GrdType.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["ReworkNo"].ToString();
                    GrdType.Rows[i].Cells[1].Value = Convert.ToDateTime(DS.Tables[0].Rows[i]["ReworkDate"]).ToString("dd/MM/yyyy");
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void FillGrid()
        {
            try
            {
                //GrdType.Rows.Clear();              
                DataSet DS = new DataSet();
                DS = BL.SelectRwPrdEntDS("", "Fill");

                int row = DS.Tables[0].Rows.Count;
                if (row > 0)
                {
                    GrdType.AutoGenerateColumns = false;
                    GrdType.DataSource = DS.Tables[0];
                    SW.SWRowHeaderNo(GrdType);
                }
                else
                {
                    GrdType.AutoGenerateColumns = false;
                    GrdType.DataSource = DS.Tables[0];
                    GrdType.Refresh();
                }
                //for (int i = 0; i < row; i++)
                //{
                //    GrdType.Rows.Add();
                //    GrdType.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["ReworkNo"].ToString();
                //    GrdType.Rows[i].Cells[1].Value = Convert.ToDateTime(DS.Tables[0].Rows[i]["ReworkDate"]).ToString("dd/MM/yyyy");
                //    //i += 1;
                //}
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }


        private void FillGrid1()
        {
            try
            {
                DataSet DS = new DataSet();
                DS = BL.SelectRwPrdEntDS("", "ShowAll");

                int row = DS.Tables[0].Rows.Count;
                if (row > 0)
                {
                    GrdType.AutoGenerateColumns = false;
                    GrdType.DataSource = DS.Tables[0];
                    SW.SWRowHeaderNo(GrdType);
                }
                else
                {
                    GrdType.AutoGenerateColumns = false;
                    GrdType.DataSource = DS.Tables[0];
                    GrdType.Refresh();
                }
           
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }


        private void GrdType_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdType);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void TxtSRework_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Rework");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ReworkEnt");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void TxtSRework_Enter(object sender, EventArgs e)
        {
            try
            {
                label7.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void TxtSRework_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Rework");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ReworkEnt");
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
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void TxtSRework_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Rework");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ReworkEnt");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void TxtSRework_Leave(object sender, EventArgs e)
        {
            try
            {
                label7.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                TxtSRework.Clear();
                FillGrid1();
                TxtSRework.Focus();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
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
                if (TxtRwNo.Text == "")
                {
                    MessageBox.Show("Rework No should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtRwNo.Focus();
                }
                else
                {
                    if (SW.SWGridValidate(GrdRwPrdEnt))
                    {
                        ChkQty();
                        if (SW.ValidateForm(this))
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
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void button1_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    GrdRwPrdEnt.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    SW.SetFunctionalrights("Production", "Deviation Entry");
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                    GrdRwPrdEnt.Focus();
                    FillGrid();
                    CodeGen();
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void GrdRwPrdEnt_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    if (GrdRwPrdEnt.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("Production");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ReworkEnt");
                        FrmV.Show(this);
                    }
                    if (GrdRwPrdEnt.CurrentCell.ColumnIndex == 8)
                    {
                        Callsearch("OPCODE");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ReworkEnt");
                        FrmV.Show(this);
                    }
                    if (GrdRwPrdEnt.CurrentCell.ColumnIndex == 5)
                    {
                        Callsearch("Jobcardno");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ReworkEnt");
                        FrmV.Show(this);
                    }
                    if (GrdRwPrdEnt.CurrentCell.ColumnIndex == 13)
                    {
                        Callsearch("Employee");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ReworkEnt");
                        FrmV.Show(this);
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void TbCtrlRewProdEnt_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbCtrlRewProdEnt.SelectedTab.Text == "Edit")
                {
                    GrdRwPrdEnt.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    SW.SetFunctionalrights("Production", "Deviation Entry");
                    StrAction = "Save";
                    FillGrid();
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    CodeGen();
                }
                if (StrAction == "Cancel")
                {
                    GrdRwPrdEnt.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    SW.SetFunctionalrights("Production", "Deviation Entry");
                    StrAction = "Save";
                    SW.SWFormButtonStatus(this, "Save");
                    BtnSubmit.Text = "&Submit";
                    CodeGen();
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void ChkQty()
        {
            try
            {
                if (GrdRwPrdEnt.CurrentCell.ColumnIndex == 11 || GrdRwPrdEnt.CurrentCell.ColumnIndex == 12)
                {
                    Double RwQty, AccQty, RejQty;
                    for (int i = 0; i < GrdRwPrdEnt.RowCount - 1; i++)
                    {
                        RwQty = Convert.ToDouble(GrdRwPrdEnt.Rows[i].Cells[10].Value);
                        AccQty = Convert.ToDouble(GrdRwPrdEnt.Rows[i].Cells[11].Value);
                        RejQty = Convert.ToDouble(GrdRwPrdEnt.Rows[i].Cells[12].Value);
                        if (RwQty < AccQty)
                        {
                            MessageBox.Show("Accecpted Quantity should not be greater then Rework Quantity", SW.strCompanyName);
                            GrdRwPrdEnt.Rows[i].Cells[11].Value = "0.00";
                        }
                        else
                        {
                            RejQty = RwQty - AccQty;
                            GrdRwPrdEnt.Rows[i].Cells[12].Value = RejQty;
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CmbReworkFrom_SelectedIndexChanged(object sender, EventArgs e)
        {
            GrdRwPrdEnt.Rows.Clear();
            //if (CmbReworkFrom.Text == "InProcessInspRework" || CmbReworkFrom.Text == "ProductionRework")
            //{
            //    GrdRwPrdEnt.Columns[2].Visible = true;
            //    GrdRwPrdEnt.Columns[3].Visible = true;
            //}
            //else
            //{
            //    GrdRwPrdEnt.Columns[2].Visible = false;
            //    GrdRwPrdEnt.Columns[3].Visible = false;
            //}
        }

        private void label8_Click(object sender, EventArgs e)
        {

        }

        private void label7_Click(object sender, EventArgs e)
        {

        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ReworkEnt");
                    FrmV.Show(this);
                }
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
                if (BtnSubmit.Text == "&Submit")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ReworkEnt");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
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
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ReworkEnt");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            CodeGen();
        }

        private void TxtLocationCode_TextChanged(object sender, EventArgs e)
        {
            CodeGen();
        }
    }
}
