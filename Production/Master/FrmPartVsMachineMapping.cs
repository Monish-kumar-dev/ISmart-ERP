using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using C1.Win.C1FlexGrid;
using System.Drawing.Printing;
using System.Xml;
using System.IO;
using System.Collections;
using System.Diagnostics;

namespace SWOT_MFG
{
    public partial class FrmPartVsMachineMapping : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        DataTable dtInsert = new DataTable();
        DataTable DtData1 = new DataTable();
        DataTable DtData2 = new DataTable();
        DataTable DtAllocate1 = new DataTable();
        DataTable DtAllocate2 = new DataTable();
        DataTable dt = new DataTable();
        String StrAction, StrErrorResult;
        DataRow DRow1, DRow2;

        private const int WM_NCLBUTTONDBLCLK = 0xA3;
        const int WM_SYSCOMMAND = 0x0112;
        const int SC_MOVE = 0xF010;

        public FrmPartVsMachineMapping()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private void FrmPartVsMachineMapping_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                FlxGrdPartVsMcMap.Rows.Count = 1;
                FlxGrdPartVsMcMap.Rows.Count = 2;
                FlxGrdAlterMachine.Rows.Count = 1;
                FlxGrdAlterMachine.Rows.Count = 2;
                FlxGrdAlterTool.Rows.Count = 1;
                FlxGrdAlterTool.Rows.Count = 2;
                SW.SWRowHeaderNocomp(FlxGrdPartVsMcMap);
                SW.SWRowHeaderNocomp(FlxGrdAlterMachine);
                SW.SetFunctionalrights("Production", "Part Vs Machine Mapping");
                StrAction = "Save";
                AutoCompelete();
                SW.SWFormButtonStatus(this, "Save");
                TxtItemCode.Focus();
                TxtPreparedBy.Text = MdlAuto.StrUserName;

                DtData1.Columns.Add(new DataColumn("PartNo", typeof(string)));
                DtData1.Columns.Add(new DataColumn("OpCode", typeof(string)));
                DtData1.Columns.Add(new DataColumn("ReturnItemCode", typeof(string)));
                DtData1.Columns.Add(new DataColumn("WCCode", typeof(string)));
                DtData1.Columns.Add(new DataColumn("MachineCode", typeof(string)));
                DtData1.Columns.Add(new DataColumn("MachineName", typeof(string)));
                DtData1.Columns.Add(new DataColumn("ToolCode", typeof(string)));
                DtData1.Columns.Add(new DataColumn("ToolSetup", typeof(string)));
                DtData1.Columns.Add(new DataColumn("NormperHour", typeof(string)));
                DtData1.Columns.Add(new DataColumn("MaxQty", typeof(string)));
                DtData1.Columns.Add(new DataColumn("MaxHour", typeof(string)));
                DtData1.Columns.Add(new DataColumn("CycleTime", typeof(string)));
                DtData1.Columns.Add(new DataColumn("MajorSetting", typeof(string)));
                DtData1.Columns.Add(new DataColumn("SlNo", typeof(int)));

                DtData2.Columns.Add(new DataColumn("PartNo", typeof(string)));
                DtData2.Columns.Add(new DataColumn("ReturnItemCode", typeof(string)));
                DtData2.Columns.Add(new DataColumn("OpCode", typeof(string)));
                DtData2.Columns.Add(new DataColumn("ToolCode", typeof(string)));
                DtData2.Columns.Add(new DataColumn("ToolName", typeof(string)));
                DtData2.Columns.Add(new DataColumn("Norms", typeof(double)));
                DtData2.Columns.Add(new DataColumn("MaxQty", typeof(string)));
                DtData2.Columns.Add(new DataColumn("MaxHour", typeof(string)));
                DtData2.Columns.Add(new DataColumn("Remarks", typeof(string)));
                DtData2.Columns.Add(new DataColumn("SlNo", typeof(int)));
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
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
                if (TxtItemCode.Text == "")
                {
                    MessageBox.Show("Part No should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtItemCode.Focus();
                }
                else
                {                                      
                    if (SW.ValidateForm(this))
                    {
                        if (SW.SWFlxGridValidate(FlxGrdPartVsMcMap))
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
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void AutoCompelete()
        {
            dt = BL.SelectPartVsOperation("Line", "");
            SW.SWSetAutoCompleteTextBox(TxtLine, dt);
        }


        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    SW.SetFunctionalrights("Production", "Part Vs Machine Mapping");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    DtData1.Rows.Clear();
                    DtData2.Rows.Clear();
                    FlxGrdPartVsMcMap.Rows.Count = 1;
                    FlxGrdPartVsMcMap.Rows.Count = 2;
                    FlxGrdAlterMachine.Rows.Count = 1;
                    FlxGrdAlterMachine.Rows.Count = 2;
                    FlxGrdAlterTool.Rows.Count = 1;
                    FlxGrdAlterTool.Rows.Count = 2;
                    SW.SWCntrlsClear(this);
                    AutoCompelete();
                    StrAction = "Save";
                    TxtItemCode.Focus();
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

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                TxtEPartNo.Text = "";
                FillGrid();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void FillGrid()
        {
            DataTable dt = new DataTable();
            dt = BL.SelectPartVsOperation("FillGrid", "");
            FlxGrdEPartVsMachine.Rows.Count = 1;
            if (dt.Rows.Count > 0)
            {
                for (int i = 0, y = 1; i < dt.Rows.Count; i++, y++)
                {
                    FlxGrdEPartVsMachine.Rows.Add();
                    FlxGrdEPartVsMachine[y, "PartNo"] = dt.Rows[i]["PartNo"].ToString();
                    FlxGrdEPartVsMachine[y, "PartName"] = dt.Rows[i]["PartName"].ToString();
                }
                SW.SWRowHeaderNocomp(FlxGrdEPartVsMachine);
            }
        }

        public void ShowRecords(FrmView Frm)
        {
            switch (MdlAuto.Tmpfield)
            {
                case "PartNo":
                    TxtItemCode.Text = FrmView.listvar;
                    TxtItemName.Text = FrmView.ListSubVar;
                    DataTable Dt = new DataTable();
                    Dt = BL.SelectPartVsOperation("Operations", FrmView.listvar);
                    if (Dt.Rows.Count > 0)
                    {
                        FlxGrdPartVsMcMap.Rows.Count = 1;
                        for (int i = 0; i < Dt.Rows.Count; i++)
                        {
                            FlxGrdPartVsMcMap.Rows.Add();
                            FlxGrdPartVsMcMap[i + 1, "RetItemCode"] = Dt.Rows[i]["RetItemCode"].ToString();
                            FlxGrdPartVsMcMap[i + 1, "OpCode"] = Dt.Rows[i]["OpCode"].ToString();
                            FlxGrdPartVsMcMap[i + 1, "OpName"] = Dt.Rows[i]["OperationName"].ToString();
                        }
                        SW.SWRowHeaderNoComp(FlxGrdPartVsMcMap);
                    }
                    break;

                case "Edit":
                    TxtEPartNo.Text = FrmView.listvar;
                    break;

                case "WorkCenter":
                    int CurRow = FlxGrdPartVsMcMap.RowSel;
                    if (Convert.ToString(FlxGrdPartVsMcMap[CurRow, "OpCode"]) != "")
                    {
                        FlxGrdPartVsMcMap[CurRow, "WCCode"] = FrmView.listvar;
                        FlxGrdPartVsMcMap[CurRow, "WCName"] = FrmView.ListSubVar;
                    }
                    SW.SWRowHeaderNoComp(FlxGrdPartVsMcMap);
                    break;

                case "Machine":
                    int CurRow1 = FlxGrdPartVsMcMap.RowSel;
                    
                        FlxGrdPartVsMcMap[CurRow1, "MachineCode1"] = FrmView.listvar;
                        FlxGrdPartVsMcMap[CurRow1, "MachineName1"] = FrmView.ListSubVar;
                    
        
                    break;

                case "AlterMachineWC":
                    int CurRow3 = FlxGrdAlterMachine.RowSel;
                    FlxGrdAlterMachine[CurRow3, "WCCode"] = FrmView.listvar;
                    FlxGrdAlterMachine[CurRow3, "WCName"] = FrmView.ListSubVar;
                    SW.SWRowHeaderNoComp(FlxGrdAlterMachine);
                    break;

                case "AlterMcMachine":
                    int CurRow4 = FlxGrdAlterMachine.Row;
                   // FlxGrdAlterMachine.Rows.Add();
                    FlxGrdAlterMachine[CurRow4, "MachineCode"] = FrmView.listvar;
                    FlxGrdAlterMachine[CurRow4, "MachineName"] = FrmView.ListSubVar;
                    break;

                case "Tool":
                    int CurRow2 = FlxGrdPartVsMcMap.Row;
                    if (Convert.ToString(FlxGrdPartVsMcMap[CurRow2, "OpCode"]) != "")
                    {
                        //FlxGrdPartVsMcMap.Rows.Add();
                        FlxGrdPartVsMcMap[CurRow2, "ToolCode1"] = FrmView.listvar;
                        FlxGrdPartVsMcMap[CurRow2, "ToolName1"] = FrmView.ListSubVar;
                    }
                    break;

                case "AlterTool":
                    int CurRow5 = FlxGrdAlterTool.Row;
                    FlxGrdAlterTool[CurRow5, "ToolCode"] = FrmView.listvar;
                    FlxGrdAlterTool[CurRow5, "ToolName"] = FrmView.ListSubVar;
                    break;
            }
        }

        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "PartNo":
                    SW.SWComSearch("Select Distinct a.ItemCode,b.itemname from Tbl_FlowProcessHd a JOIN tbl_itemhd b ON a.ItemCode=b.itemcode Where a.ItemCode not in(Select PartNo From Tbl_PartVsMachineHd)", "PartNo", "a.ItemCode", "b.itemname", this, "Where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "Edit":
                    SW.SWComSearch("Select Distinct a.PartNo,b.itemname from Tbl_PartVsMachineHd a JOIN tbl_itemhd b ON a.PartNo=b.itemcode", "Edit", "a.PartNo", "b.itemname", this, "", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "WorkCenter":
                    SW.SWComSearch("Select Distinct WCCode,WCName from Tbl_WorkCenterMaster", "WorkCenter", "WCCode", "WCName", this, "", "WorkCenter Code", "WorkCenter Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "Machine":
                    SW.SWComSearch("Select Distinct MachineCode,MachineName from ViwMachines", "Machine", "MachineCode", "MachineName", this, "", "Machine Code", "Machine Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "AlterMachineWC":
                    SW.SWComSearch("Select Distinct WCCode,WCName from Tbl_WorkCenterMaster", "AlterMachineWC", "WCCode", "WCName", this, "", "WorkCenter Code", "WorkCenter Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "AlterMcMachine":
                    int CurrentRow = FlxGrdPartVsMcMap.Row;
                    string MachineCode = Convert.ToString(FlxGrdPartVsMcMap[CurrentRow, 4]);
                    SW.SWComSearch("Select Distinct MachineCode,MachineName from ViwMachines where MachineCode not in ('" + MachineCode + "') ", "AlterMcMachine", "MachineCode", "MachineName", this, "where", "Machine Code", "Machine Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "Tool":
                    SW.SWComSearch("Select Distinct MouldNo,MouldName from ViwTools", "Tool", "MouldNo", "MouldName", this, "", "Tool Code", "Tool Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "AlterTool":
                    SW.SWComSearch("Select Distinct MouldNo,MouldName from ViwTools", "AlterTool", "MouldNo", "MouldName", this, "", "Tool Code", "Tool Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "ItemColour":
                    SW.SWComSearch("Select Distinct ColourCode,ColourName From ProductColour", "ItemColour", "ColourCode", "ColourName", this, "", "Colour Code", "Colour Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "Part":
                    SW.SWComSearch("Select Distinct a.PartNo,a.PartName,a.ShapeCode,a.GroupCode,a.Uom,b.MainQty,b.AddonQty from Part a JOIN ModelVsTypeVsPartDt b ON a.PartNo=b.PartNo Where a.GroupCode in ('ASS','PA','BO')", "Part", "a.PartNo", "a.PartName", this, "where", "Part No", "Part Name", "Desc", "a.ShapeCode", "Shape Code", "a.GroupCode", "Group Code", "a.Uom", "Uom", "b.MainQty", "Main Qty", "b.AddonQty", "Addon Qty", "", 0, "");
                    break;

                case "SalesName":
                    SW.SWComSearch("Select Distinct a.EmployeeCode,a.EmployeeName,b.BranchName From Tbl_EmployeeMaster a,Tbl_Location b Where a.LocationCode=b.LocationCode and DepartmentCode='DEPT-MAR001'", "SalesName", "a.EmployeeCode", "a.EmployeeName", this, "where", "Enployee Code", "Employee Name", "Desc", "b.BranchName", "Branch Name", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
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

        private void DisplayDtTable(String PartNo)
        {
            try
            {
                FlxGrdPartVsMcMap.Rows.Count = 1;
                DataTable Dt = new DataTable();
                Dt = BL.SelectPartVsOperation( "SelectDt",PartNo);
                int row = Dt.Rows.Count;
                if (Dt.Rows.Count > 0)
                {
                    for (int i = 0, y = 1; i < Dt.Rows.Count; i++, y++)
                    {
                        FlxGrdPartVsMcMap.Rows.Add();
                        FlxGrdPartVsMcMap[y, "RetItemCode"] = Dt.Rows[i]["RetItemCode"].ToString();
                        FlxGrdPartVsMcMap[y, "OpCode"] = Dt.Rows[i]["OpCode"].ToString();
                        FlxGrdPartVsMcMap[y, "OpName"] = SW.SWGet_Name("OperationName", "Tbl_Operation", "OperationCode", Dt.Rows[i]["OpCode"].ToString());
                        //FlxGrdPartVsMcMap[y, "WCCode"] = Dt.Rows[i]["WCCode"].ToString();
                       // FlxGrdPartVsMcMap[y, "WCName"] = SW.SWGet_Name("WCName", "Tbl_WorkCenterMaster", "WCCode", Dt.Rows[i]["WCCode"].ToString());
                        FlxGrdPartVsMcMap[y, "MachineCode1"] = Dt.Rows[i]["MachineCode1"].ToString();
                        FlxGrdPartVsMcMap[y, "MachineName1"] = SW.SWGet_Name("MachineName", "ViwMachines", "MachineCode", Dt.Rows[i]["MachineCode1"].ToString());
                        FlxGrdPartVsMcMap[y, "ToolCode1"] = Dt.Rows[i]["ToolCode1"].ToString();
                        //FlxGrdPartVsMcMap[y, "ToolName"] = SW.SWGet_Name("MouldName", "Tbl_MouldHt", "MouldNo", Dt.Rows[i]["ToolCode"].ToString());
                        FlxGrdPartVsMcMap[y, "ToolName1"] = Dt.Rows[i]["ToolName1"].ToString();
                        FlxGrdPartVsMcMap[y, "ToolSetup"] = Dt.Rows[i]["ToolSetup"].ToString();
                        FlxGrdPartVsMcMap[y, "CycleTime"] = Dt.Rows[i]["CycleTime"].ToString();
                        FlxGrdPartVsMcMap[y, "MajorSetting"] = Dt.Rows[i]["MajorSetting"].ToString();

                        FlxGrdPartVsMcMap[y, "NormperHour"] = Dt.Rows[i]["NormperHour"].ToString();
                        FlxGrdPartVsMcMap[y, "MaxQty"] = Dt.Rows[i]["MaxQty"].ToString();
                        FlxGrdPartVsMcMap[y, "MaxHour"] = Dt.Rows[i]["MaxHour"].ToString();

                    }
                    SW.SWRowHeaderNocomp(FlxGrdPartVsMcMap);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayAlterMachineTable(string PartNo)
        {
            try
            {
                DtData1.Rows.Clear();
                DtData1 = BL.SelectPartVsOperation("SelectInnDt", PartNo);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayAlterToolTable(string PartNo)
        {
            try
            {
                DtData2.Rows.Clear();
                DtData2 = BL.SelectPartVsOperation("SelectToolInnDt", PartNo);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void DisplayHtTable(String PartNo)
        {
            try
            {
                DataTable Dt = new DataTable();
                Dt = BL.SelectPartVsOperation("SelectHt", PartNo);
                if (Dt.Rows.Count > 0)
                {
                    TxtLine.Text = Dt.Rows[0]["Line"].ToString();
                    TxtCycleTime.Text = Dt.Rows[0]["CycleTime"].ToString();
                    TxtMajorSetting.Text = Dt.Rows[0]["MajorSetting"].ToString();
                    TxtMinorSetting.Text = Dt.Rows[0]["MinorSetting"].ToString();
                    TxtPreparedBy.Text = Dt.Rows[0]["PreparedBy"].ToString();
                    TxtManPower.Text = Dt.Rows[0]["ManPower"].ToString();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        
        private void InsertTable(String Type)
        {
            dtInsert.Rows.Clear();
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            DataRow DRow = null;

            DtData.Columns.Add(new DataColumn("PartNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("RetItemCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("OpCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("WCCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("AlternativeMachine", typeof(string)));
            DtData.Columns.Add(new DataColumn("AlyternativeTool", typeof(string)));
            DtData.Columns.Add(new DataColumn("ToolSetup", typeof(string)));
            DtData.Columns.Add(new DataColumn("CycleTime", typeof(string)));
            DtData.Columns.Add(new DataColumn("MajorSetting", typeof(string)));

            DtData.Columns.Add(new DataColumn("NormperHour", typeof(string)));
            DtData.Columns.Add(new DataColumn("MaxQty", typeof(string)));
            DtData.Columns.Add(new DataColumn("MaxHour", typeof(string)));

            DtData.Columns.Add(new DataColumn("ToolCode1", typeof(string)));
            DtData.Columns.Add(new DataColumn("ToolName1", typeof(string)));
            DtData.Columns.Add(new DataColumn("MachineCode1", typeof(string)));
            DtData.Columns.Add(new DataColumn("MachineName1", typeof(string)));

            DtData.Columns.Add(new DataColumn("SlNo", typeof(int)));

            for (int i = 0, y = 1; i < FlxGrdPartVsMcMap.Rows.Count - 1; i++, y++)
            {
                DRow = DtData.NewRow();
                DRow["PartNo"] = TxtItemCode.Text;
                DRow["RetItemCode"] = Convert.ToString(FlxGrdPartVsMcMap[y, "RetItemCode"]);
                DRow["OpCode"] = Convert.ToString(FlxGrdPartVsMcMap[y, "OpCode"]);
                DRow["WCCode"] = Convert.ToString(FlxGrdPartVsMcMap[y, "WCCode"]);
                //DRow["MachineCode"] = Convert.ToString(FlxGrdPartVsMcMap[y, "MachineCode"]);
                //DRow["ToolCode"] = Convert.ToString(FlxGrdPartVsMcMap[y, "ToolCode"]);
                DRow["ToolSetup"] = Convert.ToDouble(FlxGrdPartVsMcMap[y, "ToolSetup"]);
                DRow["CycleTime"] = Convert.ToDouble(FlxGrdPartVsMcMap[y, "CycleTime"]);
                DRow["MajorSetting"] = Convert.ToDouble(FlxGrdPartVsMcMap[y, "MajorSetting"]);

                DRow["NormperHour"] = Convert.ToDouble(FlxGrdPartVsMcMap[y, "NormperHour"]);
                DRow["MaxQty"] = Convert.ToDouble(FlxGrdPartVsMcMap[y, "MaxQty"]);
                DRow["MaxHour"] = Convert.ToDouble(FlxGrdPartVsMcMap[y, "MaxHour"]);

                DRow["ToolCode1"] = Convert.ToString(FlxGrdPartVsMcMap[y, "ToolCode1"]);
                DRow["ToolName1"] = Convert.ToString(FlxGrdPartVsMcMap[y, "ToolName1"]);
                DRow["MachineCode1"] = Convert.ToString(FlxGrdPartVsMcMap[y, "MachineCode1"]);
                DRow["MachineName1"] = Convert.ToString(FlxGrdPartVsMcMap[y, "MachineName1"]);

                DRow["SlNo"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
               
            }
            DtAllocate1 = DtData1;
            DtAllocate2 = DtData2;
            dtInsert = BL.PartVsOperation(TxtItemCode.Text, TxtItemName.Text, TxtPreparedBy.Text, MdlAuto.StrUserName, SW.SWDateNow().ToString(), Type,
                DtAllocate, DtAllocate1, DtAllocate2, TxtLine.Text, TxtCycleTime.Text, TxtMajorSetting.Text, TxtMinorSetting.Text, TxtManPower.Text);

            StrErrorResult = BL.checkErrorinDatatable(dtInsert);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                DtData.Rows.Clear();
                DtData1.Rows.Clear();
                DtData2.Rows.Clear();
                FlxGrdPartVsMcMap.Rows.Count = 1;
                FlxGrdPartVsMcMap.Rows.Count = 2;
                FlxGrdAlterMachine.Rows.Count = 1;
                FlxGrdAlterMachine.Rows.Count = 2;
                FlxGrdAlterTool.Rows.Count = 1;
                FlxGrdAlterTool.Rows.Count = 2;
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Production", "Part Vs Machine Mapping");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                AutoCompelete();
                TxtPreparedBy.Text = MdlAuto.StrUserName;
                TxtItemCode.Focus();
            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
        }

        private void TxtItemCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                   
                    Callsearch("PartNo");
                    FrmView FrmV = new FrmView(this, "PartVsMachineMapp");
                    FrmV.ShowDialog(this);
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

        private void TxtItemCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyCode != Keys.Escape)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                         
                            Callsearch("PartNo");
                            FrmView FrmV = new FrmView(this, "PartVsMachineMapp");
                            FrmV.ShowDialog(this);
                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                            e.Handled = true;
                        }
                    }
                }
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

        private void TxtItemCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        
                        Callsearch("PartNo");
                        FrmView FrmV = new FrmView(this, "PartVsMachineMapp");
                        FrmV.ShowDialog(this);
                        e.Handled = true;
                    }
                }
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

        private void TxtEPartNo_DoubleClick(object sender, EventArgs e)
        {
           
            Callsearch("Edit");
            FrmView FrmV = new FrmView(this, "PartVsMachineMapp");
            FrmV.ShowDialog(this);
        }

        private void TxtEPartNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                       
                        Callsearch("Edit");
                        FrmView FrmV = new FrmView(this, "PartVsMachineMapp");
                        FrmV.ShowDialog(this);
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
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEPartNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                   
                    Callsearch("Edit");
                    FrmView FrmV = new FrmView(this, "PartVsMachineMapp");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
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

        private void TxtEPartNo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtEPartNo.Text != "")
                {
                    DataTable dt = new DataTable();
                    dt = BL.SelectPartVsOperation( "TextChanged", TxtEPartNo.Text);
                    FlxGrdEPartVsMachine.Rows.Count = 1;
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 0, y = 1; i < dt.Rows.Count; i++, y++)
                        {
                            FlxGrdEPartVsMachine.Rows.Add();
                            FlxGrdEPartVsMachine[y, "PartNo"] = dt.Rows[i]["PartNo"].ToString();
                            FlxGrdEPartVsMachine[y, "PartName"] = dt.Rows[i]["PartName"].ToString();
                        }
                        SW.SWRowHeaderNocomp(FlxGrdEPartVsMachine);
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

        private void FlxGrdPartVsMcMap_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtItemCode.Text != "")
                {
                    int selectRow = FlxGrdPartVsMcMap.Row;
                    //if (FlxGrdPartVsMcMap.ColSel == 4)
                    //{
                    //    if (Convert.ToString(FlxGrdPartVsMcMap[selectRow, "OpCode"]) != "")
                    //    {
                           
                    //        Callsearch("WorkCenter");
                    //        FrmView FrmV = new FrmView(this, "PartVsMachineMapp");
                    //        FrmV.ShowDialog(this);
                    //    }
                    //}
                    if (FlxGrdPartVsMcMap.ColSel == 6)
                    {
                        if (Convert.ToString(FlxGrdPartVsMcMap[selectRow, "OpCode"]) != "")
                        {

                            Callsearch("AlterMcMachine");
                            FrmView FrmV = new FrmView(this, "PartVsMachineMapp");
                            FrmV.ShowDialog(this);
                        }
                    }
                    if (FlxGrdPartVsMcMap.ColSel == 10)
                    {
                        if (Convert.ToString(FlxGrdPartVsMcMap[selectRow, "OpCode"]) != "")
                        {

                            Callsearch("Tool");
                            FrmView FrmV = new FrmView(this, "PartVsMachineMapp");
                            FrmV.ShowDialog(this);
                        }
                    }
                    //if (FlxGrdPartVsMcMap.ColSel == 9)
                    //{
                    //    if (Convert.ToString(FlxGrdPartVsMcMap[selectRow, "OpCode"]) != "")
                    //    {
                           
                    //        Callsearch("Tool");
                    //        FrmView FrmV = new FrmView(this, "PartVsMachineMapp");
                    //        FrmV.ShowDialog(this);
                    //    }
                    //}

                    if (FlxGrdPartVsMcMap.ColSel == 4)
                    {
                        if (Convert.ToString(FlxGrdPartVsMcMap[selectRow, "OpCode"]) != "")
                        {

                            Callsearch("Machine");
                            FrmView FrmV = new FrmView(this, "PartVsMachineMapp");
                            FrmV.ShowDialog(this);
                        }
                    }
                }

                else
                {
                    MessageBox.Show("Part No Should Not be Empty", SW.strCompanyName);
                    TxtItemCode.Focus();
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

        private void InnerAlterMachineDataDelF2(DataTable DTLevel,String ItemCode, String OpCode)
        {
            try
            {
                int j = 0;
                j = DTLevel.Rows.Count;

                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if (Convert.ToString(DtData1.Rows[j - 1]["PartNo"]) == TxtItemCode.Text & Convert.ToString(DtData1.Rows[j - 1]["OpCode"]) == OpCode)
                        {
                            DtData1.Rows.Remove(DtData1.Rows[j - 1]);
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

        private void InnerAlterToolDataDelF2(DataTable DTTool, String ItemCode, String OpCode)
        {
            try
            {
                int j = 0;
                j = DTTool.Rows.Count;

                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if (Convert.ToString(DtData2.Rows[j - 1]["PartNo"]) == TxtItemCode.Text & Convert.ToString(DtData2.Rows[j - 1]["OpCode"]) == OpCode)
                        {
                            DtData2.Rows.Remove(DtData2.Rows[j - 1]);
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

        private void FlxGrdPartVsMcMap_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int selectRow = FlxGrdPartVsMcMap.Row;
                if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Tab)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        if (TxtItemCode.Text != "")
                        {
                            //if (FlxGrdPartVsMcMap.ColSel == 4)
                            //{
                            //    if (Convert.ToString(FlxGrdPartVsMcMap[selectRow, "OpCode"]) != "")
                            //    {
                                  
                            //        Callsearch("WorkCenter");
                            //        FrmView FrmV = new FrmView(this, "PartVsMachineMapp");
                            //        FrmV.ShowDialog(this);
                            //    }

                            //}
                            if (FlxGrdPartVsMcMap.ColSel == 6)
                            {
                                if (Convert.ToString(FlxGrdPartVsMcMap[selectRow, "OpCode"]) != "")
                                {

                                    Callsearch("AlterMcMachine");
                                    FrmView FrmV = new FrmView(this, "PartVsMachineMapp");
                                    FrmV.ShowDialog(this);
                                }
                            }

                            if (FlxGrdPartVsMcMap.ColSel == 4)
                            {
                                if (Convert.ToString(FlxGrdPartVsMcMap[selectRow, "OpCode"]) != "")
                                {

                                    Callsearch("Machine");
                                    FrmView FrmV = new FrmView(this, "PartVsMachineMapp");
                                    FrmV.ShowDialog(this);
                                }
                            }

                            if (FlxGrdPartVsMcMap.ColSel == 7)
                            {
                                if (Convert.ToString(FlxGrdPartVsMcMap[selectRow, "OpCode"]) != "")
                                {

                                    Callsearch("Tool");
                                    FrmView FrmV = new FrmView(this, "PartVsMachineMapp");
                                    FrmV.ShowDialog(this);
                                }
                            }
                            if (FlxGrdPartVsMcMap.ColSel == 9)
                            {
                                if (Convert.ToString(FlxGrdPartVsMcMap[selectRow, "OpCode"]) != "")
                                {
                                  
                                    Callsearch("Tool");
                                    FrmView FrmV = new FrmView(this, "PartVsMachineMapp");
                                    FrmV.ShowDialog(this);
                                }
                            }
                        }

                           
                        else
                        {
                            MessageBox.Show("Part No Should Not be Empty", SW.strCompanyName);
                            TxtItemCode.Focus();
                        }
                    }
                }
                ////if (e.KeyCode == Keys.F2)
                ////{
                ////    SW.C1RowDelete(FlxGrdPartVsMcMap);
                ////    //InnerAlterMachineDataDelF2(DtData1, TxtItemCode.Text, FlxGrdPartVsMcMap[selectRow,"Opcode"].ToString());
                ////    //InnerAlterToolDataDelF2(DtData2, TxtItemCode.Text, FlxGrdPartVsMcMap[selectRow, "Opcode"].ToString());
                ////    SW.SWRowHeaderNocomp(FlxGrdPartVsMcMap);
                ////}
                ////else if (e.KeyCode == Keys.F3)
                ////{
                ////    SW.C1RowInsert(FlxGrdPartVsMcMap);
                ////    SW.SWRowHeaderNocomp(FlxGrdPartVsMcMap);
                ////}
                ////if (e.KeyCode == Keys.Enter)
                ////{
                ////    e.SuppressKeyPress = true;
                ////    SW.SWFlexLastColRowGen(FlxGrdPartVsMcMap, FlxGrdPartVsMcMap.Cols.Count, 13);
                ////}
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FlxGrdPartVsMcMap_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int selectRow = FlxGrdPartVsMcMap.Row;
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (TxtItemCode.Text != "")
                    {
                        //if (FlxGrdPartVsMcMap.ColSel == 4)
                        //{
                        //    if (Convert.ToString(FlxGrdPartVsMcMap[selectRow, "OpCode"]) != "")
                        //    {
                               
                        //        Callsearch("WorkCenter");
                        //        FrmView FrmV = new FrmView(this, "PartVsMachineMapp");
                        //        FrmV.ShowDialog(this);
                        //        e.Handled = true;
                        //    }
                        //}
                        if (FlxGrdPartVsMcMap.ColSel == 6)
                        {
                            if (Convert.ToString(FlxGrdPartVsMcMap[selectRow, "OpCode"]) != "")
                            {

                                Callsearch("AlterMcMachine");
                                FrmView FrmV = new FrmView(this, "PartVsMachineMapp");
                                FrmV.ShowDialog(this);
                                e.Handled = true;
                            }
                        }

                        if (FlxGrdPartVsMcMap.ColSel == 7)
                        {
                            if (Convert.ToString(FlxGrdPartVsMcMap[selectRow, "OpCode"]) != "")
                            {

                                Callsearch("Tool");
                                FrmView FrmV = new FrmView(this, "PartVsMachineMapp");
                                FrmV.ShowDialog(this);
                                e.Handled = true;
                            }
                        }

                        if (FlxGrdPartVsMcMap.ColSel == 9)
                        {
                            if (Convert.ToString(FlxGrdPartVsMcMap[selectRow, "OpCode"]) != "")
                            {
                                
                                Callsearch("Tool");
                                FrmView FrmV = new FrmView(this, "PartVsMachineMapp");
                                FrmV.ShowDialog(this);
                                e.Handled = true;
                            }
                        }

                        if (FlxGrdPartVsMcMap.ColSel == 4)
                        {
                            if (Convert.ToString(FlxGrdPartVsMcMap[selectRow, "OpCode"]) != "")
                            {

                                Callsearch("Machine");
                                FrmView FrmV = new FrmView(this, "PartVsMachineMapp");
                                FrmV.ShowDialog(this);
                                e.Handled = true;
                            }
                        }
                    }
                    else
                    {
                        MessageBox.Show("Part No Should Not be Empty", SW.strCompanyName);
                        TxtItemCode.Focus();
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

        private void FlxGrdPartVsMcMap_Enter(object sender, EventArgs e)
        {
            LblHelp2.Visible = true;
            LblDelRow.Visible = true;
            LblInsRow.Visible = true;
        }

        private void FlxGrdPartVsMcMap_Leave(object sender, EventArgs e)
        {
            LblHelp2.Visible = false;
            LblDelRow.Visible = false;
            LblInsRow.Visible = false;
        }

        private void FrmPartVsMachineMapping_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                SW.SWCallSave(this, "EXIT");
                e.Cancel = true;
                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void Check()
        {
            int CurrentRow = FlxGrdAlterTool.Row;
            for (int i = 1; i <= FlxGrdAlterTool.Rows.Count - 1; i++)
            {
                if (Convert.ToString(FlxGrdAlterTool[i, 1]) == "")
                {
                    FlxGrdAlterTool[i, 1] = "0.00";
                }
                if (Convert.ToString(FlxGrdAlterTool[i, 2]) == "")
                {
                    FlxGrdAlterTool[i, 2] = "0.00";
                }
                if (Convert.ToString(FlxGrdAlterTool[i, 3]) == "")
                {
                    FlxGrdAlterTool[i, 3] = "0.00";
                }
                if (Convert.ToString(FlxGrdAlterTool[i, 4]) == "")
                {
                    FlxGrdAlterTool[i, 4] = "0.00";
                }
                if (Convert.ToString(FlxGrdAlterTool[i, 5]) == "")
                {
                    FlxGrdAlterTool[i, 5] = "0.00";
                }
            }
        }

        private void FlxGrdPartVsMcMap_Click(object sender, EventArgs e)
        {
            // Check();
            int CurrRow = FlxGrdPartVsMcMap.Row;
            if (Convert.ToString(FlxGrdPartVsMcMap[CurrRow, "OpCode"]) != "")
            {
                //if (BtnSubmit.Text == "&Submit")
                //{
                if (Convert.ToString(FlxGrdPartVsMcMap[CurrRow, "MachineCode1"]) != "")
                {
                    if (FlxGrdPartVsMcMap.ColSel == 9)
                    {
                        TxtRetItemCode.Text = Convert.ToString(FlxGrdPartVsMcMap[CurrRow, 1]);// TxtItemCode.Text;
                        TxtPartNo.Text = TxtItemCode.Text;
                        TxtPartName.Text = SW.SWGet_Name("ItemName", "ViwItemAlldetails", "ItemCode", TxtRetItemCode.Text);//TxtItemName.Text;
                        TxtOpCode.Text = Convert.ToString(FlxGrdPartVsMcMap[CurrRow, 2]);
                        if (DtData1.Rows.Count >= 1)
                        //if(ChkInnerData(DtData1,"DtData1",TxtRetItemCode.Text,TxtOpCode.Text )==true)
                        {
                            FillItemInnerGrid(DtData1, "DtData1");
                        }
                        PanelItemList.Visible = true;
                        PanelAlterTool.Visible = false;
                        GrpMain.Visible = false;
                        // FlxGrdAlterMachine.Rows.Count = 2;

                    }
                }
                // }
                //else
                //{
                //    return;
                //    //if (FlxGrdPartVsMcMap.ColSel == 7)
                //    //{
                //    //    TxtRetItemCode.Text = Convert.ToString(FlxGrdPartVsMcMap[CurrRow, 1]);// TxtItemCode.Text;
                //    //    TxtPartNo.Text = TxtItemCode.Text;
                //    //    TxtPartName.Text = SW.SWGet_Name("ItemName", "ViwItemAlldetails", "ItemCode", TxtRetItemCode.Text);//TxtItemName.Text;
                //    //    TxtOpCode.Text = Convert.ToString(FlxGrdPartVsMcMap[CurrRow, 2]);
                //    //    if (DtData1.Rows.Count >= 1)
                //    //    {
                //    //        FillItemInnerGrid(DtData1, "DtData1");
                //    //    }
                //    //    PanelItemList.Visible = true;
                //    //    PanelAlterTool.Visible = false;
                //    //    GrpMain.Visible = false;

                //    //}
                //}
                if (Convert.ToString(FlxGrdPartVsMcMap[CurrRow, "ToolCode1"]) != "")
                {
                    if (FlxGrdPartVsMcMap.ColSel == 14)
                    {

                        //if (BtnSubmit.Text == "&Submit")
                        //{



                        TxtInPartNo.Text = TxtItemCode.Text;
                        TxtReturnItemcodTool.Text = Convert.ToString(FlxGrdPartVsMcMap[CurrRow, 1]);// Convert.ToString(FlxGrdPartVsMcMap[selectedRow, 1]);
                        TxtInPartName.Text = SW.SWGet_Name("ItemName", "ViwItemAlldetails", "ItemCode", TxtReturnItemcodTool.Text); //TxtItemName.Text;

                        TxtInOpCode.Text = Convert.ToString(FlxGrdPartVsMcMap[CurrRow, 2]);
                        FlxGrdAlterTool[CurrRow, "ToolCode"] = SW.SWGet_Name("ToolCode", "tbl_FlowProcessTool", "OpCode", Convert.ToString(FlxGrdPartVsMcMap[CurrRow, 2]));
                        FlxGrdAlterTool[CurrRow, "ToolName"] = SW.SWGet_Name("ToolName", "tbl_FlowProcessTool", "OpCode", Convert.ToString(FlxGrdPartVsMcMap[CurrRow, 2]));

                        //if (ChkInnerData(DtData2, "DtData2", TxtReturnItemcodTool.Text, TxtInOpCode.Text) == true)
                        if (DtData2.Rows.Count >= 1)
                        {
                            FillAlterToolInnerGrid(DtData2, "DtData2");

                        }
                        PanelAlterTool.Visible = true;
                        PanelItemList.Visible = false;
                        GrpMain.Visible = false;
                        //FlxGrdAlterTool.Rows.Count = 2;
                        //}
                        //else
                        //{
                        //    TxtInPartNo.Text = TxtItemCode.Text;
                        //    TxtReturnItemcodTool.Text = Convert.ToString(FlxGrdPartVsMcMap[CurrRow, 1]);
                        //    TxtInPartName.Text = SW.SWGet_Name("ItemName", "ViwItemAlldetails", "ItemCode", TxtReturnItemcodTool.Text); //TxtItemName.Text;
                        //    TxtInOpCode.Text = Convert.ToString(FlxGrdPartVsMcMap[CurrRow, 2]);
                        //    if (DtData2.Rows.Count >= 1)
                        //    {
                        //        FillAlterToolInnerGrid(DtData2, "DtData2");

                        //    }
                        //    PanelAlterTool.Visible = true;
                        //    PanelItemList.Visible = false;
                        //    GrpMain.Visible = false;
                        //}

                    }

                }
            }
        }
      
        private bool ChkInnerData(DataTable DataTab, String st,String PartNo,String OpCode)
        {

            bool ChkInnerData = false;
            int selectedRow = FlxGrdPartVsMcMap.Row;
            //if (!string.IsNullOrEmpty(Convert.ToString(FlxGrdPartVsMcMap[selectedRow, "OpCode"])))
            //{
                String str = null;
                str = DataTab.ToString();
                if (st == "DtData1")
                {
                    FlxGrdAlterMachine.Rows.Count = 1;
                   // FlxGrdAlterMachine.Rows.Count = 2;
                    int inti = 0;
                    int intj = 0;
                    intj = DataTab.Rows.Count;
                    int intr = 0;
                    intr = 0;

                    for (inti = 0; inti <= intj - 1; inti++)
                    {
                        if ((Convert.ToString(DtData1.Rows[inti]["PartNo"]) == PartNo) & (Convert.ToString(DtData1.Rows[inti]["OpCode"]) == OpCode))
                        {

                            ChkInnerData = true;
                            intr += 1;
                        }
                    }
                }
            //}

            return ChkInnerData;

        }
      


        private void FillItemInnerGrid(DataTable DataTab1, String st)
        {
            try
            {
               int selectedRow = FlxGrdPartVsMcMap.Row;
                if (!string.IsNullOrEmpty(Convert.ToString(FlxGrdPartVsMcMap[selectedRow, "OpCode"])))
                {
                    String str = null;
                    str = DataTab1.ToString();
                    if (st == "DtData1")
                    {
                  
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab1.Rows.Count;
                        FlxGrdAlterMachine.Rows.Count = 1;                   
                       
                        int intr = 0;
                        intr = 0;
                    
                        for (inti = 0; inti <= intj-1; inti++)
                        {
                            if ((Convert.ToString(DtData1.Rows[inti]["ReturnItemCode"]) == (Convert.ToString(FlxGrdPartVsMcMap[selectedRow, "RetItemCode"]))) & (Convert.ToString(DtData1.Rows[inti]["OpCode"]) == (Convert.ToString(FlxGrdPartVsMcMap[selectedRow, "OpCode"]))))
                            {
                                FlxGrdAlterMachine.Rows.Add();
                                FlxGrdAlterMachine[intr + 1, "WCCode"] = DataTab1.Rows[inti]["WCCode"].ToString();
                                //FlxGrdAlterMachine[intr + 1, "WCName"] = DataTab1.Rows[inti]["WCName"].ToString();
                                FlxGrdAlterMachine[intr + 1, "MachineCode"] = DataTab1.Rows[inti]["MachineCode"].ToString();
                                FlxGrdAlterMachine[intr + 1, "MachineName"] = DataTab1.Rows[inti]["MachineName"].ToString();
                                FlxGrdAlterMachine[intr + 1, "NormperHour"] = DataTab1.Rows[inti]["NormperHour"].ToString();
                                FlxGrdAlterMachine[intr + 1, "MaxQty"] = DataTab1.Rows[inti]["MaxQty"].ToString();
                                FlxGrdAlterMachine[intr + 1, "MaxHour"] = DataTab1.Rows[inti]["MaxHour"].ToString();
                                FlxGrdAlterMachine[intr + 1, "ToolSetup"] = DataTab1.Rows[inti]["ToolSetup"].ToString();
                                FlxGrdAlterMachine[intr + 1, "CycleTime"] = DataTab1.Rows[inti]["CycleTime"].ToString();
                                FlxGrdAlterMachine[intr + 1, "MajorSetting"] = DataTab1.Rows[inti]["MajorSetting"].ToString();
                                intr = intr + 1;
                            }
                           // SW.SWRowHeaderNocomp(FlxGrdAlterMachine);
                        }
                        if (FlxGrdAlterMachine.Rows.Count == 1) FlxGrdAlterMachine.Rows.Add();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private bool ChkInnerData2(DataTable DataTab, String st,String PartNo,String OpCode)
        {

            bool ChkInnerData = false;
            int selectedRow = FlxGrdPartVsMcMap.Row;
            if (!string.IsNullOrEmpty(Convert.ToString(FlxGrdPartVsMcMap[selectedRow, "OpCode"])))
            {
                String str = null;
                str = DataTab.ToString();
                if (st == "DtData2")
                {
                    FlxGrdAlterTool.Rows.Count = 1;
                    FlxGrdAlterTool.Rows.Count = 2;
                    int inti = 0;
                    int intj = 0;
                    intj = DataTab.Rows.Count;
                    int intr = 0;
                    intr = 0;

                    for (inti = 0; inti <= intj - 1; inti++)
                    {
                        if ((Convert.ToString(DtData2.Rows[inti]["PartNo"]) == TxtItemCode.Text) & (Convert.ToString(DtData2.Rows[inti]["OpCode"]) == Convert.ToString(FlxGrdPartVsMcMap[selectedRow, "OpCode"])))
                        {

                            ChkInnerData = true;
                            intr += 1;
                        }
                    }
                }
            }

            return ChkInnerData;

        }

        private void FillAlterToolInnerGrid(DataTable DataTab2, String st)
        {
            try
            {
                int selectedRow = FlxGrdPartVsMcMap.Row;
                if (!string.IsNullOrEmpty(Convert.ToString(FlxGrdPartVsMcMap[selectedRow, "OpCode"])))
                {
                    String str = null;
                    str = DataTab2.ToString();
                    if (st == "DtData2")
                    {
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab2.Rows.Count;
                        FlxGrdAlterTool.Rows.Count = 1;                
                       // SW.SWRowHeaderNocomp(FlxGrdAlterTool);
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti < intj; inti++)
                        {
                            if ((Convert.ToString(DtData2.Rows[inti]["ReturnItemCode"]) == Convert.ToString(FlxGrdPartVsMcMap[selectedRow, "RetItemCode"])) & (Convert.ToString(DtData2.Rows[inti]["OpCode"]) == Convert.ToString(FlxGrdPartVsMcMap[selectedRow, "OpCode"])))
                            {
                                FlxGrdAlterTool.Rows.Add();
                                FlxGrdAlterTool[intr + 1, "ToolCode"] = DataTab2.Rows[inti]["ToolCode"].ToString();
                                FlxGrdAlterTool[intr + 1, "ToolName"] = DataTab2.Rows[inti]["ToolName"].ToString();
                                FlxGrdAlterTool[intr + 1, "Norms"] = DataTab2.Rows[inti]["Norms"].ToString();
                                FlxGrdAlterTool[intr + 1, "MaxQty"] = DataTab2.Rows[inti]["MaxQty"].ToString();
                                FlxGrdAlterTool[intr + 1, "MaxHour"] = DataTab2.Rows[inti]["MaxHour"].ToString();
                                FlxGrdAlterTool[intr + 1, "Remarks"] = DataTab2.Rows[inti]["Remarks"].ToString();
                                intr = intr + 1;
                            }
                            //SW.SWRowHeaderNoComp(FlxGrdAlterTool);
                        }
                        //if (FlxGrdAlterTool.Rows.Count == 1) FlxGrdAlterTool.Rows.Add();
                        if (FlxGrdAlterTool.Rows.Count == 1) FlxGrdAlterTool.Rows.Add();

                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void InnerItemDataDel(DataTable DTItem)
        {
            try
            {
                int selectedRow = FlxGrdPartVsMcMap.Row;
                int j = 0;
                j = DTItem.Rows.Count;

                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if (Convert.ToString(DtData1.Rows[j - 1]["ReturnItemCode"]) == Convert.ToString(FlxGrdPartVsMcMap[selectedRow, "RetItemCode"]) & Convert.ToString(DtData1.Rows[j - 1]["OpCode"]) == Convert.ToString(FlxGrdPartVsMcMap[selectedRow, "OpCode"]))
                        {
                            DtData1.Rows.Remove(DtData1.Rows[j - 1]);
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

        private void InnerAlterToolDataDel(DataTable DTAltertool)
        {
            try
            {
                int selectedRow = FlxGrdPartVsMcMap.Row;
                int j = 0;
                j = DTAltertool.Rows.Count;

                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if (Convert.ToString(DtData2.Rows[j - 1]["ReturnItemCode"]) == Convert.ToString(FlxGrdPartVsMcMap[selectedRow, "RetItemCode"]) & Convert.ToString(DtData2.Rows[j - 1]["OpCode"]) == Convert.ToString(FlxGrdPartVsMcMap[selectedRow, "OpCode"]))
                        {
                            DtData2.Rows.Remove(DtData2.Rows[j - 1]);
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

        private void BtnIOk_Click(object sender, EventArgs e)
        {
            try
            {
                int selectedRow = FlxGrdPartVsMcMap.Row;
                InnerItemDataDel(DtData1);
                //for (int i = 0; i < FlxGrdPartVsMcMap.Rows.Count - 1; i++)
                for (int i = 0, y = 1; i < FlxGrdAlterMachine.Rows.Count - 1; i++, y++)
                {
                    DRow1 = DtData1.NewRow();
                    DRow1["ReturnItemCode"] = TxtRetItemCode.Text;// TxtItemCode.Text;
                    DRow1["PartNo"] = TxtItemCode.Text;
                    DRow1["OpCode"] = TxtOpCode.Text;//Convert.ToString(FlxGrdPartVsMcMap[selectedRow, "OpCode"]);
                    DRow1["WCCode"] = Convert.ToString(FlxGrdAlterMachine[y, "WCCode"]);
                    DRow1["MachineCode"] = Convert.ToString(FlxGrdAlterMachine[y, "MachineCode"]);
                    DRow1["MachineName"] = Convert.ToString(FlxGrdAlterMachine[y, "MachineName"]);
                    DRow1["NormperHour"] = Convert.ToDouble(FlxGrdAlterMachine[y, "NormperHour"]);
                    DRow1["MaxQty"] = Convert.ToDouble(FlxGrdAlterMachine[y, "MaxQty"]);
                    DRow1["MaxHour"] = Convert.ToDouble(FlxGrdAlterMachine[y, "MaxHour"]);
                    DRow1["ToolSetup"] = Convert.ToDouble(FlxGrdAlterMachine[y, "ToolSetup"]);
                    DRow1["CycleTime"] = Convert.ToDouble(FlxGrdAlterMachine[y, "CycleTime"]);
                    DRow1["MajorSetting"] = Convert.ToDouble(FlxGrdAlterMachine[y, "MajorSetting"]);
                    DRow1["SlNo"] = Convert.ToInt32(i + 1);
                   // DtData1.Rows.Add(DRow1);
                    DtData1.Rows.Add(DRow1);
                    DtAllocate1 = DtData1;
                }
                PanelItemList.Visible = false;
                GrpMain.Visible = true;
                //TbControl.TabPages.Add(Edit);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnICancel_Click(object sender, EventArgs e)
        {
            GrpMain.Visible = true;
            PanelAlterTool.Visible = false;
            PanelItemList.Visible = false;
            //TbControl.TabPages.Add(Edit);
        }

        private void FlxGrdAlterMachine_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int selectRow = FlxGrdAlterMachine.Row;
                if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Tab)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        if (FlxGrdAlterMachine.ColSel == 1)
                        {
                            
                            Callsearch("AlterMachineWC");
                            FrmView FrmV = new FrmView(this, "PartVsMachineMapp");
                            FrmV.ShowDialog(this);
                        }
                        if (FlxGrdAlterMachine.ColSel == 3)
                        {
                           
                            Callsearch("AlterMcMachine");
                            FrmView FrmV = new FrmView(this, "PartVsMachineMapp");
                            FrmV.ShowDialog(this);
                        }
                    }
                }
                if (e.KeyCode == Keys.F2)
                {
                    SW.C1RowDelete(FlxGrdAlterMachine);
                    SW.SWRowHeaderNocomp(FlxGrdAlterMachine);
                }
                else if (e.KeyCode == Keys.F3)
                {
                    SW.C1RowInsert(FlxGrdAlterMachine);
                    SW.SWRowHeaderNocomp(FlxGrdAlterMachine);
                }
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWFlexLastColRowGen(FlxGrdAlterMachine, FlxGrdAlterMachine.Cols.Count, 13);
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

        private void FlxGrdAlterMachine_Enter(object sender, EventArgs e)
        {
            LblItemF1.Visible = true;
            LblItemF2Del.Visible = true;
            LblItemF3.Visible = true;
        }

        private void FlxGrdAlterMachine_Leave(object sender, EventArgs e)
        {
            LblItemF1.Visible = false;
            LblItemF2Del.Visible = false;
            LblItemF3.Visible = false;
        }

        private void TbControl_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbControl.SelectedTab.Text == "Edit")
                {
                    DtData1.Rows.Clear();
                    DtData2.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    SW.SetFunctionalrights("Production", "Part Vs Machine Mapping");
                    StrAction = "Save";
                    FillGrid();
                    SW.SWFormButtonStatus(this, "Cancel");
                }
                else if (TbControl.SelectedTab.Text == "Add")
                {
                    DtData1.Rows.Clear();
                    DtData2.Rows.Clear();
                    FlxGrdPartVsMcMap.Rows.Count = 1;
                    FlxGrdPartVsMcMap.Rows.Count = 2;
                    FlxGrdAlterMachine.Rows.Count = 1;
                    FlxGrdAlterMachine.Rows.Count = 2;
                    FlxGrdAlterTool.Rows.Count = 1;
                    FlxGrdAlterTool.Rows.Count = 2;
                    SW.SWCntrlsClear(this);
                    SW.SetFunctionalrights("Production", "Part Vs Machine Mapping");
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                }
                if (StrAction == "Cancel")
                {
                    DtData1.Rows.Clear();
                    DtData2.Rows.Clear();
                    FlxGrdPartVsMcMap.Rows.Count = 1;
                    FlxGrdPartVsMcMap.Rows.Count = 2;
                    FlxGrdAlterMachine.Rows.Count = 1;
                    FlxGrdAlterMachine.Rows.Count = 2;
                    FlxGrdAlterTool.Rows.Count = 1;
                    FlxGrdAlterTool.Rows.Count = 2;
                    SW.SWCntrlsClear(this);
                    SW.SetFunctionalrights("Production", "Part Vs Machine Mapping");
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FlxGrdEPartVsMachine_Click(object sender, EventArgs e)
        {
            try
            {
                int selectedRow = FlxGrdEPartVsMachine.Row;
                if (FlxGrdEPartVsMachine.Rows.Count > 1)
                {
                    if (Convert.ToString(FlxGrdEPartVsMachine[selectedRow, "PartNo"]) != "")
                    {
                        if (FlxGrdEPartVsMachine.ColSel == 3)
                        {
                            SW.SetFunctionalrights("Production", "Part Vs Machine Mapping");
                            TbControl.SelectedTab = Add;
                            StrAction = "Update";
                            TxtItemCode.Text = Convert.ToString(FlxGrdEPartVsMachine[selectedRow, "PartNo"]);
                            TxtItemName.Text = Convert.ToString(FlxGrdEPartVsMachine[selectedRow, "PartName"]);
                            DisplayHtTable(Convert.ToString(FlxGrdEPartVsMachine[selectedRow, "PartNo"]));
                            DisplayDtTable(Convert.ToString(FlxGrdEPartVsMachine[selectedRow, "PartNo"]));
                            DisplayAlterMachineTable(Convert.ToString(FlxGrdEPartVsMachine[selectedRow, "PartNo"]));
                            DisplayAlterToolTable(Convert.ToString(FlxGrdEPartVsMachine[selectedRow, "PartNo"]));
                            SW.SWFormButtonStatus(this, "Update");
                            BtnSubmit.Enabled = true;
                            TbControl.Focus();
                        }
                        else if (FlxGrdEPartVsMachine.ColSel == 4)
                        {
                            SW.SetFunctionalrights("Production", "Part Vs Machine Mapping");
                            if (MdlAuto.StrDelete == "0")
                            {
                                MessageBox.Show("Delete not allowed", CompanyName);
                                return;
                            }
                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                String StrDeleteErrorResult;
                                DataTable DeleteDtData = new DataTable();
                                DeleteDtData = BL.SelectPartVsOperation("Delete",Convert.ToString(FlxGrdEPartVsMachine[selectedRow, "PartNo"]));
                                StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                if (StrDeleteErrorResult == "547")
                                {
                                    MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                }
                                else if (StrDeleteErrorResult == "No Error")
                                {
                                    MessageBox.Show("Deleted Successfully", SW.strCompanyName);
                                }
                                else
                                {
                                    MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                                }
                                SW.SWCntrlsClear(this);
                                FillGrid();
                            }
                        }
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

        private void FlxGrdAlterTool_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int selectRow = FlxGrdAlterTool.Row;
                if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Tab)
                {
                    int keyCode = (int)Keys.F1;
                    //if ((int)e.KeyCode == keyCode)
                    //{
                    //    if (FlxGrdAlterTool.ColSel == 1)
                    //    {
                         
                    //        Callsearch("AlterTool");
                    //        FrmView FrmV = new FrmView(this, "PartVsMachineMapp");
                    //        FrmV.ShowDialog(this);
                    //    }
                    //}
                }
                if (e.KeyCode == Keys.F2)
                {
                    SW.C1RowDelete(FlxGrdAlterTool);
                    SW.SWRowHeaderNocomp(FlxGrdAlterTool);
                }
                else if (e.KeyCode == Keys.F3)
                {
                    SW.C1RowInsert(FlxGrdAlterTool);
                    SW.SWRowHeaderNocomp(FlxGrdAlterTool);
                }
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWFlexLastColRowGen(FlxGrdAlterTool, FlxGrdAlterTool.Cols.Count, 13);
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

        private void BtnSOk_Click(object sender, EventArgs e)
        {
            try
            {
                int selectedRow = FlxGrdPartVsMcMap.Row;
                InnerAlterToolDataDel(DtData2);
                for (int i = 0, y = 1; i < FlxGrdAlterTool.Rows.Count - 1; i++, y++)
                {
                    DRow2 = DtData2.NewRow();
                    DRow2["PartNo"] = TxtItemCode.Text;
                    DRow2["ReturnItemCode"] = TxtReturnItemcodTool.Text;
                    DRow2["OpCode"] = TxtInOpCode.Text;//Convert.ToString(FlxGrdPartVsMcMap[selectedRow, "OpCode"]);
                    DRow2["ToolCode"] = Convert.ToString(FlxGrdAlterTool[y, "ToolCode"]);
                    DRow2["ToolName"] = Convert.ToString(FlxGrdAlterTool[y, "ToolName"]);
                    DRow2["Norms"] = Convert.ToDouble(FlxGrdAlterTool[y, "Norms"]);
                    DRow2["MaxQty"] = Convert.ToDouble(FlxGrdAlterTool[y, "MaxQty"]);
                    DRow2["MaxHour"] = Convert.ToDouble(FlxGrdAlterTool[y, "MaxHour"]);
                    DRow2["Remarks"] = Convert.ToString(FlxGrdAlterTool[y, "Remarks"]);
                    DRow2["SlNo"] = Convert.ToInt32(i + 1);
                    //DtData2.Rows.Add(DRow2);
                    DtData2.Rows.Add(DRow2);
                    DtAllocate2 = DtData2;
                }
                PanelItemList.Visible = false;
                PanelAlterTool.Visible = false;
                GrpMain.Visible = true;
                //TbControl.TabPages.Add(Edit);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnSCancel_Click(object sender, EventArgs e)
        {
            GrpMain.Visible = true;
            PanelAlterTool.Visible = false;
            PanelItemList.Visible = false;
            //TbControl.TabPages.Add(Edit);
        }

        private void FlxGrdAlterTool_Enter(object sender, EventArgs e)
        {
            label1.Visible = true;
            label2.Visible = true;
            label5.Visible = true;
        }

        private void FlxGrdAlterTool_Leave(object sender, EventArgs e)
        {
            label1.Visible = false;
            label2.Visible = false;
            label5.Visible = false;
        }

        private void TxtCycleTime_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(TxtCycleTime.Text, e);
        }

        private void TxtMajorSetting_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(TxtMajorSetting.Text, e);
        }

        private void TxtMinorSetting_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(TxtMinorSetting.Text, e);
        }

        private void TxtManPower_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(TxtManPower.Text, e);
        }

        private void FlxGrdPartVsMcMap_LeaveCell(object sender, EventArgs e)
        {

        }

        private void FlxGrdPartVsMcMap_EnterCell(object sender, EventArgs e)
        {
            int SelectRow = FlxGrdPartVsMcMap.Row;
              try
              {
                double Hour = 0.00, TotHour = 0.00;
                if (SelectRow > 0)
                {

                    for (int i = 0; i < FlxGrdPartVsMcMap.Rows.Count - 1; i++)
                    {
                        if (Convert.ToString(FlxGrdPartVsMcMap[i + 1, "CycleTime"]) != "")
                        {

                            Double rollinghours = Convert.ToInt32(FlxGrdPartVsMcMap[i + 1, "CycleTime"]);
                            if (rollinghours > 0)
                            {
                                FlxGrdPartVsMcMap[i + 1, "NormPerHour"] = (Math.Round(3600/rollinghours));


                            }
                            else
                            {
                                FlxGrdPartVsMcMap[i + 1, "NormPerHour"] = "0.00";

                            }



                            // }
                        }
                    }
                }
                    //int tothours = Convert.ToInt32(TotHour) / 60;
                    //int totminutes = Convert.ToInt32(TotHour) % 60;
                    //var tottime = string.Format("{0} : {1}", tothours, totminutes);
                }
                
            
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FlxGrdAlterTool_DoubleClick(object sender, EventArgs e)
        {
            //Callsearch("AlterTool");
            //FrmView FrmV = new FrmView(this, "PartVsMachineMapp");
            //FrmV.ShowDialog(this);
        }

        private void FlxGrdAlterMachine_DoubleClick(object sender, EventArgs e)
        {
            if (FlxGrdAlterMachine.ColSel == 3)
            {

                Callsearch("AlterMcMachine");
                FrmView FrmV = new FrmView(this, "PartVsMachineMapp");
                FrmV.ShowDialog(this);
            }
        }
    }
}
