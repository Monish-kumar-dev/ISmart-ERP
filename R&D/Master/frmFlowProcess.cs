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
    public partial class frmFlowProcess : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        string finalallow;
        DataTable DtAllocate2 = new DataTable();
        DataTable DtData2 = new DataTable();
        DataTable DtAllocate3 = new DataTable();
        DataTable DtData3 = new DataTable();
        DataTable DtData5 = new DataTable();
        DataTable DtData6 = new DataTable();
        DataTable DtData8 = new DataTable();
        DataRow DRow2, DRow3, DRow4, DRow5;
        DataTable DtData4 = new DataTable();
        DataTable DtAllocate4 = new DataTable();
        DataTable DtAllocate5 = new DataTable();
        DataTable DtAllocate6 = new DataTable();
        DataTable DtAllocate8 = new DataTable();
        string allow = "";
        String UplodeFile = "";
        string FileExtension = "";
        string DrawingPath = "";
        SaveFileDialog sfd = new SaveFileDialog();

        DataTable DtData7 = new DataTable();
        DataTable DtAllocate7 = new DataTable();
        DataRow DRow7;

        public frmFlowProcess()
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

        private void frmFlowProcess_Load(object sender, EventArgs e)
        {
            try
            {
                flowgrid.RowCount = 1;
                if (MdlAuto.BomApprove == 1)
                {
                    DisplayBomDetailshd();
                    DisplayBomDetailsDt();
                    DisplayHeaderTable("SelectHd", txtpartcode.Text, MdlAuto.RevNo);
                    DisplayDtTable("SelectDt", txtpartcode.Text, MdlAuto.RevNo);
                    DisplayInner("SelectInner", txtpartcode.Text, MdlAuto.RevNo);
                    DisplayInnerSetup("SelectInnerSetup", txtpartcode.Text, MdlAuto.RevNo);
                    DisplayInnerAssem("SelectAssem", txtpartcode.Text, MdlAuto.RevNo);
                    DisplayInnerTool("SelectTool", txtpartcode.Text, MdlAuto.RevNo);
                    BtnSubmit.Enabled = false;
                    BtnCan.Enabled = false;
                    //TpFlowProcess.SelectedTab =Add;
                    //flowgrid.Enabled = true;
                    flowgrid.ReadOnly = true;
                    DataGrid grid = new DataGrid();


                    SW.SWFormColor(this);
                    txtpartcode.Enabled = false;
                    txtpartname.Enabled = false;
                    TxtDrawingNo.Enabled = false;
                    ((Control)this.Edit).Enabled = false;


                    TpFlowProcess.TabPages.Remove(Edit);
                    label26.Visible = true;
                    TxtCustomerPartNo.Visible = true;

                }
                else
                {
                    txtRevisionReason.Visible = false;
                    SW.SWGridColor(flowgrid);
                    SW.SWRowHeaderNo(flowgrid);
                    SW.SWGridColor(flowgridinner);
                    SW.SWRowHeaderNo(flowgridinner);
                    SW.SWGridColor(GrdSFlowProcess);
                    SW.SWRowHeaderNo(GrdSFlowProcess);
                    SW.SWGridColor(GridTool);
                    SW.SWRowHeaderNo(GridTool);
                    SW.SWGridColor(GrdAssemblies);
                    SW.SWRowHeaderNo(GrdAssemblies);
                    SW.SWFormColor(this);
                    SW.SWLabelColor(this);
                    if (MdlAuto.ModuleName == "Production")
                    {
                        SW.SetFunctionalrights("Production", "Flow Process");
                    }

                    StrAction = "Save";
                    SW.SWFormButtonStatus(this, "Save");
                    FillGrid();
                    InnerPanel.Visible = false;
                    InnerPanel2.Visible = false;
                    ToolPanel.Visible = false;
                    flowgrid.Visible = true;
                    txtpartcode.Focus();
                    DtData2.Columns.Add(new DataColumn("ItemCode", typeof(String)));
                    DtData2.Columns.Add(new DataColumn("OpCode", typeof(String)));
                    DtData2.Columns.Add(new DataColumn("RetItemCode", typeof(String)));
                    DtData2.Columns.Add(new DataColumn("RetItemName", typeof(String)));
                    DtData2.Columns.Add(new DataColumn("Type", typeof(String)));
                    DtData2.Columns.Add(new DataColumn("Characters", typeof(String)));
                    DtData2.Columns.Add(new DataColumn("Specification", typeof(String)));
                    DtData2.Columns.Add(new DataColumn("TMinSign", typeof(String)));
                    DtData2.Columns.Add(new DataColumn("TolMinimum", typeof(String)));
                    DtData2.Columns.Add(new DataColumn("TMaxSign", typeof(String)));
                    DtData2.Columns.Add(new DataColumn("TolMaximum", typeof(String)));
                    DtData2.Columns.Add(new DataColumn("Classification", typeof(String)));
                    DtData2.Columns.Add(new DataColumn("MethOfCheck", typeof(String)));
                    DtData2.Columns.Add(new DataColumn("SINo", typeof(int)));
                    DtData2.Columns.Add(new DataColumn("RowNo", typeof(int)));


                    DtData3.Columns.Add(new DataColumn("ItemCode", typeof(String)));
                    DtData3.Columns.Add(new DataColumn("OpCode", typeof(String)));
                    DtData3.Columns.Add(new DataColumn("RetItemCode", typeof(String)));
                    DtData3.Columns.Add(new DataColumn("RetItemName", typeof(String)));
                    DtData3.Columns.Add(new DataColumn("GroupCode", typeof(String)));
                    DtData3.Columns.Add(new DataColumn("MaterialCode", typeof(String)));
                    DtData3.Columns.Add(new DataColumn("Quantity", typeof(decimal)));
                    DtData3.Columns.Add(new DataColumn("SINO", typeof(int)));
                    DtData3.Columns.Add(new DataColumn("RowNo", typeof(int)));


                    DtData4.Columns.Add(new DataColumn("PartCode", typeof(String)));
                    DtData4.Columns.Add(new DataColumn("OpCode", typeof(String)));
                    DtData4.Columns.Add(new DataColumn("RetItemCode", typeof(String)));
                    DtData4.Columns.Add(new DataColumn("Type", typeof(String)));
                    DtData4.Columns.Add(new DataColumn("ToolCode", typeof(String)));
                    DtData4.Columns.Add(new DataColumn("ToolName", typeof(String)));
                    DtData4.Columns.Add(new DataColumn("Qty", typeof(String)));
                    DtData4.Columns.Add(new DataColumn("SINo", typeof(int)));
                    DtData4.Columns.Add(new DataColumn("RowNo", typeof(int)));

                    DtData5.Columns.Add(new DataColumn("ItemCode", typeof(String)));
                    DtData5.Columns.Add(new DataColumn("OpCode", typeof(String)));
                    DtData5.Columns.Add(new DataColumn("RetItemCode", typeof(String)));
                    DtData5.Columns.Add(new DataColumn("RetItemName", typeof(String)));
                    DtData5.Columns.Add(new DataColumn("Type", typeof(String)));
                    DtData5.Columns.Add(new DataColumn("Characters", typeof(String)));
                    DtData5.Columns.Add(new DataColumn("Specification", typeof(String)));
                    DtData5.Columns.Add(new DataColumn("TMinSign", typeof(String)));
                    DtData5.Columns.Add(new DataColumn("TolMinimum", typeof(String)));
                    DtData5.Columns.Add(new DataColumn("TMaxSign", typeof(String)));
                    DtData5.Columns.Add(new DataColumn("TolMaximum", typeof(String)));
                    DtData5.Columns.Add(new DataColumn("Classification", typeof(String)));
                    DtData5.Columns.Add(new DataColumn("MethOfCheck", typeof(String)));
                    DtData5.Columns.Add(new DataColumn("SINo", typeof(int)));
                    DtData5.Columns.Add(new DataColumn("RowNo", typeof(int)));


                    DtData7.Columns.Add(new DataColumn("PartCode", typeof(string)));
                    DtData7.Columns.Add(new DataColumn("Type", typeof(string)));
                    DtData7.Columns.Add(new DataColumn("DrawingNo", typeof(string)));
                    DtData7.Columns.Add(new DataColumn("Path", typeof(string)));
                    DtData7.Columns.Add(new DataColumn("DrawingRevisionNo", typeof(string)));
                    DtData7.Columns.Add(new DataColumn("DrawingRevisionDate", typeof(DateTime)));
                    DtData7.Columns.Add(new DataColumn("CreatedDate", typeof(DateTime)));
                    DtData7.Columns.Add(new DataColumn("DrawingOwner", typeof(string)));
                    DtData7.Columns.Add(new DataColumn("DrawingBy", typeof(string)));
                    DtData7.Columns.Add(new DataColumn("SINo", typeof(int)));
                }
                SW.SWExecuteQuery("truncate table Tbl_SubassemblyTmp");
                SW.SWExecuteQuery("truncate table Tbl_SubassemblyTmp1");
                SW.SWExecuteQuery("truncate table Tbl_SubassemblyTmp2");
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void FillGrid()
        {
            try
            {
                //GrdSFlowProcess.Rows.Clear();
                DataTable Dt = new DataTable();
                Dt = BL.FlowDetails("Fill", "", 0, "", "");

                if (Dt.Rows.Count > 0)
                {
                    GrdSFlowProcess.AutoGenerateColumns = false;
                    GrdSFlowProcess.DataSource = Dt;
                    SW.SWRowHeaderNo(GrdSFlowProcess);
                }
                else
                {
                    GrdSFlowProcess.DataSource = Dt;
                    GrdSFlowProcess.Refresh();
                }
                /*  for (int i = 0; i <= Dt.Rows.Count - 1; i++)
                  {
                      GrdSFlowProcess.Rows.Add();
                      GrdSFlowProcess.Rows[i].Cells[0].Value = Dt.Rows[i]["ItemCode"].ToString();
                      GrdSFlowProcess.Rows[i].Cells[1].Value = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", Convert.ToString(GrdSFlowProcess.Rows[i].Cells[0].Value));
                      GrdSFlowProcess.Rows[i].Cells[2].Value = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", Convert.ToString(GrdSFlowProcess.Rows[i].Cells[0].Value));
                      GrdSFlowProcess.Rows[i].Cells[3].Value = Dt.Rows[i]["RevNo"].ToString();
                  }*/

            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void FillGrid1()
        {
            try
            {
                //GrdSFlowProcess.Rows.Clear();
                DataTable Dt = new DataTable();
                Dt = BL.FlowDetails("Fill1", "", 0, "", "");

                if (Dt.Rows.Count > 0)
                {
                    GrdSFlowProcess.AutoGenerateColumns = false;
                    GrdSFlowProcess.DataSource = Dt;
                    SW.SWRowHeaderNo(GrdSFlowProcess);
                }
                else
                {
                    GrdSFlowProcess.DataSource = Dt;
                    GrdSFlowProcess.Refresh();
                }
                /*for (int i = 0; i <= Dt.Rows.Count - 1; i++)
                {
                    GrdSFlowProcess.Rows.Add();
                    GrdSFlowProcess.Rows[i].Cells[0].Value = Dt.Rows[i]["ItemCode"].ToString();
                    GrdSFlowProcess.Rows[i].Cells[1].Value = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", Convert.ToString(GrdSFlowProcess.Rows[i].Cells[0].Value));
                    GrdSFlowProcess.Rows[i].Cells[2].Value = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", Convert.ToString(GrdSFlowProcess.Rows[i].Cells[0].Value));
                    GrdSFlowProcess.Rows[i].Cells[3].Value = Dt.Rows[i]["RevNo"].ToString();
                }*/

            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void frmFlowProcess_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar == 13)
                {
                    SW.SWFormKeyPress(this, e.KeyChar);
                }
                else if (e.KeyChar == 39)
                {
                    e.Handled = true;
                }
                SW.EscapeEvent(this, e);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void ChangeRecord(String StrAction)
        {
            try
            {
                String StrFlagtype = "";
                if (StrAction == "Save")
                {
                    StrFlagtype = "Insert";
                    InsertHeader(StrFlagtype);
                }
                else if (StrAction == "Update")
                {
                    StrFlagtype = "Update";
                    InsertHeader(StrFlagtype);
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void InsertHeader(String Type)
        {
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("ItemCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("OpCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("OpCategory", typeof(String)));
            DtData.Columns.Add(new DataColumn("Status", typeof(String)));
            DtData.Columns.Add(new DataColumn("DrawNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("RetItemCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("RetItemName", typeof(String)));
            DtData.Columns.Add(new DataColumn("SetupTime", typeof(String)));
            DtData.Columns.Add(new DataColumn("Weight", typeof(String)));
            DtData.Columns.Add(new DataColumn("Location", typeof(String)));
            DtData.Columns.Add(new DataColumn("Wiprate", typeof(String)));
            DtData.Columns.Add(new DataColumn("SINo", typeof(int)));
            DtData.Columns.Add(new DataColumn("OpNo", typeof(int)));
            DtData.Columns.Add(new DataColumn("InprocessInspection", typeof(String)));
            DtData.Columns.Add(new DataColumn("DrawingNoPath", typeof(String)));
            DtData.Columns.Add(new DataColumn("CycleTime", typeof(String)));
            DtData.Columns.Add(new DataColumn("NCPH", typeof(String)));
            DtData.Columns.Add(new DataColumn("WorkCenterCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("WorkCenterName", typeof(String)));
            DtData.Columns.Add(new DataColumn("Scrap", typeof(String)));
            DtData.Columns.Add(new DataColumn("BinRequired", typeof(String)));
            DtData.Columns.Add(new DataColumn("BinQty", typeof(String)));
            DtData.Columns.Add(new DataColumn("BarCodeRequired", typeof(String)));
            DtData.Columns.Add(new DataColumn("NCPB", typeof(String)));
            DtData.Columns.Add(new DataColumn("CustomerPartNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("RHItem", typeof(String)));
            DtData.Columns.Add(new DataColumn("Excess", typeof(String)));
            DtData.Columns.Add(new DataColumn("Temperature", typeof(String)));
            for (int i = 0; i < flowgrid.RowCount - 1; i++)
            {
                String sInprocess = Convert.ToString(flowgrid.Rows[i].Cells[11].Value);
                String chkInprocess;
                if (sInprocess == "True")
                {
                    chkInprocess = "1";
                }
                else
                {
                    chkInprocess = "0";
                }
                String sBinRequired = Convert.ToString(flowgrid.Rows[i].Cells[25].Value);
                String chkBinRequired;
                if (sBinRequired == "True")
                {
                    chkBinRequired = "1";
                }
                else
                {
                    chkBinRequired = "0";
                }
                String sBarcodeRequired = Convert.ToString(flowgrid.Rows[i].Cells[27].Value);
                String chkBarcodeRequired;
                if (sBarcodeRequired == "True")
                {
                    chkBarcodeRequired = "1";
                }
                else
                {
                    chkBarcodeRequired = "0";
                }
                String SExcess = Convert.ToString(flowgrid.Rows[i].Cells[31].Value);
                String chkExcess;
                if (SExcess == "True")
                {
                    chkExcess = "1";
                }
                else
                {
                    chkExcess = "0";
                }
                DRow = DtData.NewRow();
                DRow["ItemCode"] = txtpartcode.Text;
                DRow["OpCode"] = Convert.ToString(flowgrid.Rows[i].Cells[0].Value);
                DRow["OpCategory"] = Convert.ToString(flowgrid.Rows[i].Cells[2].Value);
                DRow["Status"] = Convert.ToString(flowgrid.Rows[i].Cells[3].Value);
                DRow["DrawNo"] = Convert.ToString(flowgrid.Rows[i].Cells[4].Value);
                DRow["RetItemCode"] = Convert.ToString(flowgrid.Rows[i].Cells[7].Value);
                DRow["RetItemName"] = Convert.ToString(flowgrid.Rows[i].Cells[8].Value);
                DRow["SetupTime"] = Convert.ToDateTime(flowgrid.Rows[i].Cells[14].Value).ToString("HH:mm:ss");
                DRow["Weight"] = Convert.ToString(flowgrid.Rows[i].Cells[15].Value);
                DRow["Location"] = Convert.ToString(flowgrid.Rows[i].Cells[16].Value);
                DRow["Wiprate"] = Convert.ToString(flowgrid.Rows[i].Cells[17].Value);
                DRow["SINo"] = Convert.ToInt16(i + 1);
                DRow["OpNo"] = Convert.ToDouble(i + 1) * 10;
                DRow["InprocessInspection"] = Convert.ToDouble(chkInprocess);
                DRow["Wiprate"] = Convert.ToString(flowgrid.Rows[i].Cells[17].Value);
                DRow["CycleTime"] = Convert.ToDateTime(flowgrid.Rows[i].Cells[20].Value).ToString("HH:mm:ss");
                DRow["NCPH"] = Convert.ToString(flowgrid.Rows[i].Cells[21].Value);
                DRow["WorkCenterCode"] = Convert.ToString(flowgrid.Rows[i].Cells[22].Value);
                DRow["WorkCenterName"] = Convert.ToString(flowgrid.Rows[i].Cells[23].Value);
                DRow["Scrap"] = Convert.ToString(flowgrid.Rows[i].Cells[24].Value);
                DRow["BinRequired"] = Convert.ToDouble(chkBinRequired);
                DRow["BinQty"] = Convert.ToDouble(flowgrid.Rows[i].Cells[26].Value);
                DRow["BarCodeRequired"] = Convert.ToDouble(chkBarcodeRequired);
                if (Convert.ToString(flowgrid.Rows[i].Cells[19].Value) != "")
                {
                    String Path = Convert.ToString(flowgrid.Rows[i].Cells[19].Value);
                    string item = Convert.ToString(flowgrid.Rows[i].Cells[7].Value).Trim();
                    FileCopy1(Path, item);

                    DRow["DrawingNoPath"] = Convert.ToString(UplodeFile);
                }
                DRow["NCPB"] = Convert.ToDouble(flowgrid.Rows[i].Cells[28].Value);
                DRow["CustomerPartNo"] = Convert.ToString(flowgrid.Rows[i].Cells[29].Value);
                DRow["RHItem"] = Convert.ToString(flowgrid.Rows[i].Cells[30].Value);
                DRow["RHItem"] = Convert.ToString(flowgrid.Rows[i].Cells[30].Value);
                DRow["Excess"] = Convert.ToDouble(chkExcess);
                DRow["Temperature"] = Convert.ToString(flowgrid.Rows[i].Cells[32].Value);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }
            string Srevflag = "";
            if (ChkRev.Checked == true)
            {
                Srevflag = "1";
            }
            else
            {
                Srevflag = "0";
            }


            string ChkedRm = "";
            if (ChkRm.Checked == true)
            {
                ChkedRm = "1";
            }
            else
            {
                ChkedRm = "0";
            }
            int optype = OPType.Checked == true ? 1 : 0;
            DtAllocate2 = DtData2;
          //  DtAllocate3 = DtData3;
            DtAllocate4 = DtData4;
            DtAllocate5 = DtData5;
            DtAllocate7 = DtData7;
            DtInsert = BL.InsertFlow(Type, txtpartcode.Text,
            TxtDrawingNo.Text, Srevflag, txtCustRev.Text, txtRevDt.Text, txtRevisionReason.Text, TxtEffDate.Text, SWOT_MFG.MdlAuto.StrUserName,
            (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")),
            DtAllocate, DtAllocate2, DtAllocate3, DtAllocate4, TxtDrawing.Text, DtAllocate5, optype, TxtScrapCode.Text, DtAllocate7, ChkedRm);
            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                if (MdlAuto.ModuleName == "Production")
                {
                    SW.SetFunctionalrights("Production", "Flow Process");
                }

                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FillGrid();
                DtData2.Rows.Clear();
                DtData3.Rows.Clear();
                DtData4.Rows.Clear();
                DtData5.Rows.Clear();
                DtData7.Rows.Clear();
                GrdSetupParameters.Rows.Clear();
                flowgridinner.Rows.Clear();
                GrdAssemblies.Rows.Clear();
                GridTool.Rows.Clear();
                flowgrid.Rows.Clear();
                SW.SWCntrlsClear(this);
                PnlSetUp.Visible = false;
                InnerPanel.Visible = false;
                InnerPanel2.Visible = false;
                ToolPanel.Visible = false;
                flowgrid.Visible = true;
                txtpartcode.Focus();
                allow = "";
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }

        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "PartNo":
                        SW.SWComSearch("select distinct ItemCode,ItemName,DrawingNo,customerpartno from tbl_ItemHd  where ItemCode not in(select ItemCode from Tbl_FlowProcessHd) and (Inactivate='0' or Inactivate is null) ", "PartNo", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Desc", "DrawingNo", "Drawing No", "customerpartno", "Customer PartNo", "", "", "", "", "", "", "", 0, "");
                        //SW.SWComSearch("select distinct a.ItemCode,a.ItemName,a.DrawingNo,a.customerpartno from tbl_ItemHd a,TBL_BOMDt b where a.ItemCode not in(select a.ItemCode from Tbl_FlowProcessHd a) and (Inactivate='0' or Inactivate is null) and a.ItemCode = b.PartCode", "PartNo", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Desc", "DrawingNo", "Drawing No", "customerpartno", "Customer PartNo", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "RHItem":
                        SW.SWComSearch("select distinct ItemCode,ItemName,DrawingNo,customerpartno from tbl_ItemHd  where ItemCode<>'" + (txtpartcode.Text) + "'and (Inactivate='0'or Inactivate is null)", "RHItem", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Desc", "DrawingNo", "Drawing No", "customerpartno", "Customer PartNo", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "ScrapCode":

                        if (ChkRm.Checked == true)
                        {
                            SW.SWComSearch("select distinct ItemCode,ItemName from tbl_ItemHd  where Category = 'RAW MATERIAL' and (Inactivate='0'or Inactivate is null)", "ScrapCode", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                        }
                        else
                        {
                            SW.SWComSearch("select distinct ItemCode,ItemName from tbl_ItemHd  where Category='Scrap' and (Inactivate='0'or Inactivate is null)", "ScrapCode", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                       
                        }
                        //SW.SWComSearch("select distinct ItemCode,ItemName from tbl_ItemHd  where Category='Scrap' and (Inactivate='0'or Inactivate is null)", "ScrapCode", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                       
                        break;

                    case "FlowPartNo":
                        SW.SWComSearch("select distinct a.ItemCode,b.ItemName,b.CustomerPartNo from Tbl_FlowProcessHd a,Tbl_ItemHd b where a.Itemcode=b.ItemCode and (b.Inactivate='0'or b.Inactivate is null) ", "FlowPartNo", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "RepeatPart":
                        SW.SWComSearch("select distinct a.ItemCode,b.ItemName from Tbl_FlowProcessHd a,Tbl_ItemHd b where a.Itemcode=b.ItemCode and (b.Inactivate='0'or b.Inactivate is null)", "RepeatPart", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "OperNo":
                        SW.SWComSearch("select OperationCode,OperationName from Tbl_Operation", "OperNo", "OperationCode", "OperationName", this, "", "Operation Code", "Operation Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "BOM":
                        ////   //SW.SWComSearch("select distinct b.MainGroup,c.MainGroupName,a.MaterialCode,b.ItemName,a.Quantity from Tbl_BOMDt a,Tbl_ItemHd b,Tbl_MainGroup c where a.MaterialCode=b.ItemCode and b.MainGroup=c.MainGroupCode and a.PartCode='" + txtpartcode.Text + "' ", "BOM", "b.MainGroup", "C.MainGroupName", this, "where", "Group Code", "Group Name", "Desc", "a.MaterialCode", "Item Code", "b.ItemName", "Item Name", "a.Quantity", "Quantity", "", "", "", "", "", 0, "");
                        ////   //SW.SWComSearch("select MainGroup,MainGroupName,MaterialCode,ItemName,Quantity from ViwFlowProcessSub where ItemCode='" + txtpartcode.Text + "' ", "BOM", "MainGroup", "MainGroupName", this, "where", "Group Code", "Group Name", "Asc", "MaterialCode", "Item Code", "ItemName", "Item Name", "Quantity", "Quantity", "", "", "", "", "", 0, "");
                        ////// SW.SWComSearch("select MainGroup,MainGroupName,MaterialCode,ItemName,Quantity,CustomerPartNo from ViwFlowProcessSub1 where ItemCode='" + txtpartcode.Text + "' ", "BOM", "MainGroup", "MainGroupName", this, "where", "Group Code", "Group Name", "Asc", "MaterialCode", "Item Code", "ItemName", "Item Name", "Quantity", "Quantity", "CustomerPartNo", "CustomerPartNo", "", "", "", 0, "");
                        ////  // SW.SWComSearch("select MainGroup,MainGroupName,MaterialCode,ItemName,Quantity,CustomerPartNo from ViwFlowProcessSub1 where MaterialCode not in (select a.RetItemCode from Tbl_SubassemblyTmp2 a,Tbl_SubassemblyTmp b where a.RetItemCode=b.MaterialCode ) and ItemCode='" + txtpartcode.Text + "' ", "BOM", "MainGroup", "MainGroupName", this, "where", "Group Code", "Group Name", "Asc", "MaterialCode", "Item Code", "ItemName", "Item Name", "Quantity", "Quantity", "CustomerPartNo", "CustomerPartNo", "", "", "", 0, "");
                        ////   SW.SWComSearch("select MainGroup,MainGroupName,MaterialCode,ItemName,Quantity,CustomerPartNo from ViwFlowProcessSub1 where MaterialCode not in (select MaterialCode from Tbl_SubassemblyTmp1 ) and ItemCode='" + txtpartcode.Text + "' ", "BOM", "MainGroup", "MainGroupName", this, "where", "Group Code", "Group Name", "Asc", "MaterialCode", "Item Code", "ItemName", "Item Name", "Quantity", "Quantity", "CustomerPartNo", "CustomerPartNo", "", "", "", 0, "");
                        //   SW.SWComSearch("select MainGroup,MainGroupName,MaterialCode,ItemName,Quantity,CustomerPartNo from ViwFlowProcessSub1 where ItemCode='" + txtpartcode.Text + "' ", "BOM", "MainGroup", "MainGroupName", this, "where", "Group Code", "Group Name", "Asc", "MaterialCode", "Item Code", "ItemName", "Item Name", "Quantity", "Quantity", "CustomerPartNo", "CustomerPartNo", "", "", "", 0, "");
                        int currentRowIndex = flowgrid.CurrentCell.RowIndex;

                        if (currentRowIndex == 0)
                        {
                            // 👉 First row clicked - Run normal query using only ItemCode
                            string query = "SELECT MainGroup, MainGroupName, MaterialCode, ItemName, Quantity, CustomerPartNo " +
                                           "FROM ViwFlowProcessSub1 " +
                                           "WHERE ItemCode = '" + txtpartcode.Text.Trim() + "'";

                            SW.SWComSearch(query, "BOM", "MainGroup", "MainGroupName", this,
                                "where", "Group Code", "Group Name", "Asc",
                                "MaterialCode", "Item Code", "ItemName", "Item Name",
                                "Quantity", "Quantity", "CustomerPartNo", "CustomerPartNo",
                                "", "", "", 0, "");
                        }
                        else
                        {
                            // 👉 Second row or below - Run query using previous rows' ReturnItemCodes in MaterialCode
                            List<string> returnItemCodes = new List<string>();

                            for (int i = 0; i < currentRowIndex; i++)
                            {
                                var cellValue = flowgrid.Rows[i].Cells[7].Value;  // Column 7 = Return Item Code
                                if (cellValue != null && !string.IsNullOrWhiteSpace(cellValue.ToString()))
                                {
                                    returnItemCodes.Add("'" + cellValue.ToString().Trim() + "'");
                                }
                            }

                            if (returnItemCodes.Count == 0)
                            {
                                MessageBox.Show("No previous Return Item Codes found.", SW.strCompanyName);
                                return;
                            }

                            string inClause = string.Join(",", returnItemCodes);

                           // string query = "SELECT MainGroup, MainGroupName, MaterialCode, ItemName, Quantity, CustomerPartNo " +
                           //"FROM ViwFlowProcessSub1 " +
                           //"WHERE ItemCode = '" + txtpartcode.Text.Trim() + "' " +
                           //"AND MaterialCode IN (" + inClause + ") " +

                           //"UNION ALL " +

                           //"SELECT MainGroup, MainGroupName, MaterialCode, ItemName, Quantity, CustomerPartNo " +
                           //"FROM ViwFlowProcessSub1 " +
                           //"WHERE ItemCode ='" + txtpartcode.Text.Trim() + "' " +
                           //"AND MainGroup = 'rm'";


                            string query = 
                         "SELECT MainGroup, MainGroupName, MaterialCode, ItemName, Quantity, CustomerPartNo " +
                         "FROM ViwFlowProcessSub1 " +
                         "WHERE ItemCode ='" + txtpartcode.Text.Trim() + "' ";



                            SW.SWComSearch(query, "BOM", "MainGroup", "MainGroupName", this,
                                "where", "Group Code", "Group Name", "Asc",
                                "MaterialCode", "Item Code", "ItemName", "Item Name",
                                "Quantity", "Quantity", "CustomerPartNo", "CustomerPartNo",
                                "", "", "", 0, "");
                        }



                        break;

                    case "BOM1":
                        //////SW.SWComSearch("select distinct b.MainGroup,c.MainGroupName,a.MaterialCode,b.ItemName,a.Quantity from Tbl_BOMDt a,Tbl_ItemHd b,Tbl_MainGroup c where a.MaterialCode=b.ItemCode and b.MainGroup=c.MainGroupCode and a.PartCode='" + txtpartcode.Text + "' ", "BOM", "b.MainGroup", "C.MainGroupName", this, "where", "Group Code", "Group Name", "Desc", "a.MaterialCode", "Item Code", "b.ItemName", "Item Name", "a.Quantity", "Quantity", "", "", "", "", "", 0, "");
                        ////SW.SWComSearch("select MainGroup,MainGroupName,MaterialCode,ItemName,Quantity,CustomerPartNo from ViwFlowProcessSub1 where ItemCode='" + txtpartcode.Text + "' and materialcode != '" + TxtItemcode.Text + "'", "BOM1", "MainGroup", "MainGroupName", this, "where", "Group Code", "Group Name", "Asc", "MaterialCode", "Item Code", "ItemName", "Item Name", "Quantity", "Quantity", "CustomerPartNo", "CustomerPartNo", "", "", "", 0, "");
                        SW.SWComSearch("select MainGroup,MainGroupName,MaterialCode,ItemName,Quantity,CustomerPartNo from ViwFlowProcessSub1 where ItemCode='" + txtpartcode.Text + "' and MainGroup <> 'sf' ", "BOM1", "MainGroup", "MainGroupName", this, "where", "Group Code", "Group Name", "Asc", "MaterialCode", "Item Code", "ItemName", "Item Name", "Quantity", "Quantity", "CustomerPartNo", "CustomerPartNo", "", "", "", 0, "");
                        //int currentRowIndex1 = flowgrid.CurrentCell.RowIndex;

                        // if (currentRowIndex1 == 0)
                        // {
                        //     // 👉 First row clicked - Run normal query using only ItemCode
                        //     string query = "SELECT MainGroup, MainGroupName, MaterialCode, ItemName, Quantity, CustomerPartNo " +
                        //                    "FROM ViwFlowProcessSub1 " +
                        //                    "WHERE ItemCode = '" + txtpartcode.Text.Trim() + "'";

                        //     SW.SWComSearch(query, "BOM1", "MainGroup", "MainGroupName", this,
                        //         "where", "Group Code", "Group Name", "Asc",
                        //         "MaterialCode", "Item Code", "ItemName", "Item Name",
                        //         "Quantity", "Quantity", "CustomerPartNo", "CustomerPartNo",
                        //         "", "", "", 0, "");
                        // }
                        // else
                        // {
                        //     // 👉 Second row or below - Run query using previous rows' ReturnItemCodes in MaterialCode
                        //     List<string> returnItemCodes = new List<string>();

                        //     for (int i = 0; i < currentRowIndex1; i++)
                        //     {
                        //         var cellValue = flowgrid.Rows[i].Cells[7].Value;  // Column 7 = Return Item Code
                        //         if (cellValue != null && !string.IsNullOrWhiteSpace(cellValue.ToString()))
                        //         {
                        //             returnItemCodes.Add("'" + cellValue.ToString().Trim() + "'");
                        //         }
                        //     }

                        //     if (returnItemCodes.Count == 0)
                        //     {
                        //         MessageBox.Show("No previous Return Item Codes found.", SW.strCompanyName);
                        //         return;
                        //     }

                        //     string inClause = string.Join(",", returnItemCodes);

                        //     string query = "SELECT MainGroup, MainGroupName, MaterialCode, ItemName, Quantity, CustomerPartNo " +
                        //     "FROM ViwFlowProcessSub1 " +
                        //     "WHERE ItemCode = '" + txtpartcode.Text.Trim() + "' " +
                        //     "AND MaterialCode IN (" + inClause + ") " +

                        //     "UNION ALL " +

                        //     "SELECT MainGroup, MainGroupName, MaterialCode, ItemName, Quantity, CustomerPartNo " +
                        //     "FROM ViwFlowProcessSub1 " +
                        //     "WHERE ItemCode ='" + txtpartcode.Text.Trim() + "' "+ 
                        //     "AND MainGroup = 'rm'";


                        //     SW.SWComSearch(query, "BOM1", "MainGroup", "MainGroupName", this,
                        //         "where", "Group Code", "Group Name", "Asc",
                        //         "MaterialCode", "Item Code", "ItemName", "Item Name",
                        //         "Quantity", "Quantity", "CustomerPartNo", "CustomerPartNo",
                        //         "", "", "", 0, "");
                        // }


                        break;

                    //case "BOM":
                    //    //SW.SWComSearch("select distinct b.MainGroup,c.MainGroupName,a.MaterialCode,b.ItemName,a.Quantity from Tbl_BOMDt a,Tbl_ItemHd b,Tbl_MainGroup c where a.MaterialCode=b.ItemCode and b.MainGroup=c.MainGroupCode and a.PartCode='" + txtpartcode.Text + "' ", "BOM", "b.MainGroup", "C.MainGroupName", this, "where", "Group Code", "Group Name", "Desc", "a.MaterialCode", "Item Code", "b.ItemName", "Item Name", "a.Quantity", "Quantity", "", "", "", "", "", 0, "");
                    //    SW.SWComSearch("select MainGroup,MainGroupName,MaterialCode,ItemName,Quantity from ViwFlowProcessSub where ItemCode='" + txtpartcode.Text + "' ", "BOM", "MainGroup", "MainGroupName", this, "where", "Group Code", "Group Name", "Asc", "MaterialCode", "Item Code", "ItemName", "Item Name", "Quantity", "Quantity", "", "", "", "", "", 0, "");
                    //    break;

                    case "Character":
                        SW.SWComSearch("select distinct Characters from Tbl_FlowProcessInner", "Character", "Characters", "", this, "", "Characterstics", "", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "MethodCheck":
                        SW.SWComSearch("select distinct MethOfCheck from Tbl_FlowProcessInner", "MethodCheck", "MethOfCheck", "", this, "", "Method Of Check", "", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Character1":
                        SW.SWComSearch("select distinct Characters from Tbl_FlowProcessSetupInner", "Character1", "Characters", "", this, "", "Characterstics", "", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "MethodCheck1":
                        SW.SWComSearch("select distinct MethOfCheck from Tbl_FlowProcessSetupInner", "MethodCheck1", "MethOfCheck", "", this, "", "Method Of Check", "", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Type":
                        if (Convert.ToString(GridTool.CurrentRow.Cells[0].Value) == "Tool")
                        {
                            //SW.SWComSearch("select ToolNo,ToolName from Tbl_ToolMasterHd where ItemCode='" + TxtTPartNo.Text + "'", "Type", "ToolNo", "ToolName", this, "", "Tool Code", "Tool Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            SW.SWComSearch("select a.Itemcode,a.ItemName,b.CustomerPartNo from Tbl_ToolMasterHd a left join tbl_ItemHd b on a.Itemcode=b.Itemcode where  1=1", "Type", "a.Itemcode", "a.ItemName", this, "where", "Tool Code", "Tool Name", "Asc", "b.CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (Convert.ToString(GridTool.CurrentRow.Cells[0].Value) == "Mould")
                        {
                            //SW.SWComSearch("select ToolNo,ToolName from Tbl_ToolMasterHd where ItemCode='" + TxtTPartNo.Text + "'", "Type", "ToolNo", "ToolName", this, "", "Tool Code", "Tool Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            SW.SWComSearch("select distinct MouldNo,MouldName  from Tbl_MouldHt where 1=1", "Type", "MouldNo", "MouldName", this, "where", "Mould No", "Mould Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (Convert.ToString(GridTool.CurrentRow.Cells[0].Value) == "Gauge")
                        {
                            SW.SWComSearch("select GaugeCode,GaugeName from Tbl_Gauge", "Type", "GaugeCode", "GaugeName", this, "", "Gauge Code", "Gauge Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (Convert.ToString(GridTool.CurrentRow.Cells[0].Value) == "Instrument")
                        {
                            SW.SWComSearch("select InstrumentCode,InstrumentName from Tbl_Instrument", "Type", "InstrumentCode", "InstrumentName", this, "", "Instrument Code", "Instrument Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        break;

                    case "Flow":
                        SW.SWComSearch("select Distinct a.Itemcode,b.CustomerPartNo,b.ItemName from Tbl_FlowProcessInner a,tbl_Itemhd b where a.Itemcode=b.itemcode and a.opcode='" + TxtOpCode.Text + "'", "Flow", "a.Itemcode", "b.CustomerPartNo", this, "", "Item Code", "Customer Part No", "Asc", "b.ItemName", "ItemName", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "WorkCenter":
                       // SW.SWComSearch("select Distinct a.WorkCenterCode,a.WorkCenterName from  Tbl_WorkCenter a ", "WorkCenter", "a.WorkCenterCode", "a.WorkCenterName", this, "", "WorkCenter Code", "WorkCenter Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        SW.SWComSearch("select Distinct a.LocationCode,a.LocationName from Tbl_Location a ", "WorkCenter", "a.LocationCode", "a.LocationName", this, "", "WorkCenter Code", "WorkCenter Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                      
                        break;

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                    case "PartNo":
                        txtpartcode.Text = FrmView.listvar;
                        txtpartname.Text = FrmView.ListSubVar;
                        TxtDrawingNo.Text = FrmView.ListSubVar1;
                        TxtCustomerPartNo.Text = FrmView.ListSubVar2;
                        flowgrid.Focus();
                        break;
                    case "ScrapCode":
                        TxtScrapCode.Text = FrmView.listvar;
                        TxtScrapName.Text = FrmView.ListSubVar;
                        break;
                    case "RepeatPart":
                        TxtRepeatPart.Text = FrmView.listvar;
                        break;

                    case "Flow":
                        TxtFlowItem.Text = FrmView.listvar;
                        break;

                    case "FlowPartNo":
                        TxtSpartCode.Text = FrmView.listvar;
                        break;

                    case "RHItem":

                        if (SW.SWGridCheckReapted(flowgrid, FrmView.listvar, 30))
                        {
                            flowgrid.CurrentRow.Cells[30].Value = FrmView.listvar;

                        }
                        else
                        {
                            MessageBox.Show("This RH Item already Exist", SW.strCompanyName);
                        }

                        break;

                    case "OperNo":
                        int RowCount = flowgrid.RowCount;
                        if ((flowgrid.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            if (SW.SWGridCheckReapted(flowgrid, FrmView.listvar, 0))
                            {
                                RowCount = flowgrid.RowCount;
                                flowgrid.Rows.Add();
                                flowgrid.Rows[RowCount - 1].Cells[0].Value = FrmView.listvar.Trim();
                                flowgrid.Rows[RowCount - 1].Cells[1].Value = FrmView.ListSubVar;
                                flowgrid.Rows[RowCount - 1].Cells[17].Value = SW.SWGet_Name("Rate", "Tbl_Operation", "OperationCode", FrmView.listvar);
                                flowgrid.Rows[RowCount - 1].Cells[2].Selected = true;
                                flowgrid.CurrentCell = flowgrid.Rows[RowCount - 1].Cells[2];
                            }
                            else
                            {
                                MessageBox.Show("This Operation Code already Exist", SW.strCompanyName);
                            }
                        }
                        else
                        {
                            if (SW.SWGridCheckReapted(flowgrid, FrmView.listvar, 0))
                            {
                                flowgrid.CurrentRow.Cells[0].Value = FrmView.listvar.Trim();
                                flowgrid.CurrentRow.Cells[1].Value = FrmView.ListSubVar;
                                flowgrid.CurrentRow.Cells[2].Selected = true;
                                flowgrid.CurrentCell = flowgrid.CurrentRow.Cells[2];
                            }
                            else
                            {
                                MessageBox.Show("This Operation Code already Exist", SW.strCompanyName);
                            }
                        }
                        break;

                    case "BOM":
                        if (SW.SWGridCheckReaptedTwo(GrdAssemblies, FrmView.listvar, FrmView.ListSubVar1, 0, 2))
                        {
                            GrdAssemblies.Rows.Add();
                            RowCount = GrdAssemblies.RowCount;
                            GrdAssemblies.Rows[RowCount - 2].Cells[0].Value = FrmView.listvar;
                            GrdAssemblies.Rows[RowCount - 2].Cells[1].Value = FrmView.ListSubVar;
                            GrdAssemblies.Rows[RowCount - 2].Cells[2].Value = FrmView.ListSubVar1;
                            GrdAssemblies.Rows[RowCount - 2].Cells[3].Value = FrmView.ListSubVar2;
                            GrdAssemblies.Rows[RowCount - 2].Cells[4].Value = FrmView.ListSubVar3;
                            GrdAssemblies.Rows[RowCount - 1].Cells[0].Selected = true;
                            GrdAssemblies.CurrentCell = GrdAssemblies.Rows[RowCount - 1].Cells[0];
                        }
                        else
                        {
                            MessageBox.Show("This Group Code and Material Code are already Exist", SW.strCompanyName);
                        }
                        break;

                    case "Character":
                        RowCount = flowgridinner.RowCount;
                        if ((flowgridinner.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            RowCount = flowgridinner.RowCount;
                            flowgridinner.Rows.Add();
                            flowgridinner.Rows[RowCount - 1].Cells[1].Value = FrmView.listvar;
                            flowgridinner.Rows[RowCount - 1].Cells[2].Selected = true;
                            flowgridinner.CurrentCell = flowgridinner.Rows[RowCount - 1].Cells[2];
                        }
                        else
                        {
                            flowgridinner.CurrentRow.Cells[1].Value = FrmView.listvar;
                            flowgridinner.CurrentRow.Cells[2].Selected = true;
                            flowgridinner.CurrentCell = flowgridinner.CurrentRow.Cells[2];
                        }
                        break;

                    case "MethodCheck":
                        RowCount = flowgridinner.RowCount;
                        if ((flowgridinner.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            RowCount = flowgridinner.RowCount;
                            flowgridinner.Rows.Add();
                            flowgridinner.Rows[RowCount - 1].Cells[8].Value = FrmView.listvar;
                            flowgridinner.Rows[RowCount].Cells[0].Selected = true;
                            flowgridinner.CurrentCell = flowgridinner.Rows[RowCount].Cells[0];
                        }
                        else
                        {
                            RowCount = flowgridinner.RowCount;
                            flowgridinner.CurrentRow.Cells[8].Value = FrmView.listvar;
                            flowgridinner.Rows[RowCount - 1].Cells[0].Selected = true;
                            flowgridinner.CurrentCell = flowgridinner.Rows[RowCount - 1].Cells[0];
                        }
                        break;

                    case "Character1":
                        RowCount = GrdSetupParameters.RowCount;
                        if ((GrdSetupParameters.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            RowCount = GrdSetupParameters.RowCount;
                            GrdSetupParameters.Rows.Add();
                            GrdSetupParameters.Rows[RowCount - 1].Cells[1].Value = FrmView.listvar;
                            GrdSetupParameters.Rows[RowCount - 1].Cells[2].Selected = true;
                            GrdSetupParameters.CurrentCell = GrdSetupParameters.Rows[RowCount - 1].Cells[2];
                        }
                        else
                        {
                            GrdSetupParameters.CurrentRow.Cells[1].Value = FrmView.listvar;
                            GrdSetupParameters.CurrentRow.Cells[2].Selected = true;
                            GrdSetupParameters.CurrentCell = GrdSetupParameters.CurrentRow.Cells[2];
                        }
                        break;

                    case "MethodCheck1":
                        RowCount = GrdSetupParameters.RowCount;
                        if ((GrdSetupParameters.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            RowCount = GrdSetupParameters.RowCount;
                            GrdSetupParameters.Rows.Add();
                            GrdSetupParameters.Rows[RowCount - 1].Cells[8].Value = FrmView.listvar;
                            GrdSetupParameters.Rows[RowCount].Cells[0].Selected = true;
                            GrdSetupParameters.CurrentCell = GrdSetupParameters.Rows[RowCount].Cells[0];
                        }
                        else
                        {
                            RowCount = GrdSetupParameters.RowCount;
                            GrdSetupParameters.CurrentRow.Cells[8].Value = FrmView.listvar;
                            GrdSetupParameters.Rows[RowCount - 1].Cells[0].Selected = true;
                            GrdSetupParameters.CurrentCell = GrdSetupParameters.Rows[RowCount - 1].Cells[0];
                        }
                        break;


                    case "Type":
                        RowCount = GridTool.RowCount;
                        if ((GridTool.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            if (SW.SWGridCheckReaptedTwo(GridTool, Convert.ToString(GridTool.CurrentRow.Cells[0].Value), FrmView.listvar, 0, 1))
                            {
                                RowCount = GridTool.RowCount;
                                GridTool.Rows.Add();
                                GridTool.Rows[RowCount - 1].Cells[1].Value = FrmView.listvar;
                                GridTool.Rows[RowCount - 1].Cells[2].Value = FrmView.ListSubVar;
                                GridTool.Rows[RowCount - 1].Cells[3].Value = FrmView.ListSubVar1;
                            }
                            else
                            {
                                MessageBox.Show("This Type Code is Already Exist", SW.strCompanyName);
                            }
                        }
                        else
                        {
                            if (SW.SWGridCheckReaptedTwo(GridTool, Convert.ToString(GridTool.CurrentRow.Cells[0].Value), FrmView.listvar, 0, 1))
                            {
                                GridTool.CurrentRow.Cells[1].Value = FrmView.listvar;
                                GridTool.CurrentRow.Cells[2].Value = FrmView.ListSubVar;
                                GridTool.CurrentRow.Cells[3].Value = FrmView.ListSubVar1;
                            }
                            else
                            {
                                MessageBox.Show("This Type Code is Already Exist", SW.strCompanyName);
                            }
                        }
                        break;


                    case "WorkCenter":
                        int RowCount1 = flowgrid.RowCount;
                        //if ((flowgrid.CurrentCell.RowIndex + 1) == RowCount1)
                        //{
                        //    if (SW.SWGridCheckReapted(flowgrid, FrmView.listvar, 0))
                        //    {
                        //        RowCount1 = flowgrid.RowCount;
                        //        flowgrid.Rows.Add();
                        //        flowgrid.Rows[RowCount1 - 1].Cells[22].Value = FrmView.listvar;
                        //        flowgrid.Rows[RowCount1 - 1].Cells[23].Value = FrmView.ListSubVar;
                        //        flowgrid.Rows[RowCount1 - 1].Cells[24].Selected = true;
                        //        flowgrid.CurrentCell = flowgrid.Rows[RowCount1 - 1].Cells[24];
                        //    }
                        //    else
                        //    {
                        //        MessageBox.Show("This Work Center Code already Exist", SW.strCompanyName);
                        //    }
                        //}
                        //else
                        //{
                        //    if (SW.SWGridCheckReapted(flowgrid, FrmView.listvar, 22))
                        //    {
                        //        flowgrid.CurrentRow.Cells[22].Value = FrmView.listvar;
                        //        flowgrid.CurrentRow.Cells[23].Value = FrmView.ListSubVar;
                        //        flowgrid.CurrentRow.Cells[24].Selected = true;
                        //        flowgrid.CurrentCell = flowgrid.CurrentRow.Cells[24];
                        //    }
                        //    else
                        //    {
                        //        MessageBox.Show("This Work Center Code already Exist", SW.strCompanyName);
                        //    }
                        //}

                        if ((flowgrid.CurrentCell.RowIndex + 1) == RowCount1)
                        {
                            //if (SW.SWGridCheckReapted(flowgrid, FrmView.listvar, 0))
                            //{
                                RowCount1 = flowgrid.RowCount;
                                flowgrid.Rows.Add();
                                flowgrid.Rows[RowCount1 - 1].Cells[22].Value = FrmView.listvar;
                                flowgrid.Rows[RowCount1 - 1].Cells[23].Value = FrmView.ListSubVar;
                                flowgrid.Rows[RowCount1 - 1].Cells[24].Selected = true;
                                flowgrid.CurrentCell = flowgrid.Rows[RowCount1 - 1].Cells[24];
                            //}
                            //else
                            //{
                            //    MessageBox.Show("This Work Center Code already Exist", SW.strCompanyName);
                            //}
                        }
                        else
                        {
                            //if (SW.SWGridCheckReapted(flowgrid, FrmView.listvar, 22))
                            //{
                                flowgrid.CurrentRow.Cells[22].Value = FrmView.listvar;
                                flowgrid.CurrentRow.Cells[23].Value = FrmView.ListSubVar;
                                flowgrid.CurrentRow.Cells[24].Selected = true;
                                flowgrid.CurrentCell = flowgrid.CurrentRow.Cells[24];
                            //}
                            //else
                            //{
                            //    MessageBox.Show("This Work Center Code already Exist", SW.strCompanyName);
                            //}
                        }
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.ToString());
            }
        }

        public void DisplayHeaderTable(String Type, String PartNo, int RevNo)
        {
            try
            {
                DataTable dtH = new DataTable();
                dtH = BL.FlowDetails(Type, PartNo, 0, "", "");
                if (dtH.Rows.Count > 0)
                {
                    txtpartcode.Text = dtH.Rows[0]["ItemCode"].ToString();
                    txtpartname.Text = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", txtpartcode.Text);
                    TxtDrawingNo.Text = dtH.Rows[0]["DrawingNo"].ToString();
                    txtCustRev.Text = RevNo.ToString();
                    if (dtH.Rows[0]["DrawingPath"].ToString() == "")
                    {
                        TxtDrawing.Text = "";
                    }
                    else
                    {
                        TxtDrawing.Text = dtH.Rows[0]["DrawingPath"].ToString();
                    }
                    //txttypename.Text = dtH.Rows[0]["TypeName"].ToString();
                    TxtScrapCode.Text = dtH.Rows[0]["ScrapCode"].ToString();
                    TxtScrapName.Text = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", TxtScrapCode.Text);
                    TxtCustomerPartNo.Text = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", txtpartcode.Text);

                    if (dtH.Rows[0]["ChkRm"].ToString() == "1")
                    {
                        ChkRm.Checked = true;
                    }
                    else
                    {
                        ChkRm.Checked = false;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayDtTable(string Type, string PartCode, int RevNo)
        {
            try
            {
                DataTable DT = new DataTable();
                DT = BL.FlowDetails(Type, PartCode, RevNo, "", "");
                if (DT.Rows.Count > 0)
                {
                    flowgrid.Rows.Clear();

                    for (int i = 0; i <= DT.Rows.Count - 1; i++)
                    {
                        flowgrid.Rows.Add();
                        flowgrid.Rows[i].Cells[0].Value = DT.Rows[i]["OpCode"].ToString();
                        flowgrid.Rows[i].Cells[1].Value = SW.SWGet_Name("OperationName", "Tbl_Operation", "OperationCode", Convert.ToString(flowgrid.Rows[i].Cells[0].Value));
                        flowgrid.Rows[i].Cells[2].Value = DT.Rows[i]["OpCategory"].ToString();
                        flowgrid.Rows[i].Cells[3].Value = DT.Rows[i]["Status"].ToString();
                        flowgrid.Rows[i].Cells[4].Value = DT.Rows[i]["DrawNo"].ToString();
                        flowgrid.Rows[i].Cells[7].Value = DT.Rows[i]["RetItemCode"].ToString();
                        flowgrid.Rows[i].Cells[8].Value = DT.Rows[i]["RetItemName"].ToString();
                        if (Convert.ToString(DT.Rows[i]["InprocessInspection"]).ToString() == "1")
                        {
                            flowgrid.Rows[i].Cells[11].Value = true;
                        }
                        else
                        {
                            flowgrid.Rows[i].Cells[11].Value = false;
                        }
                        if (Convert.ToString(DT.Rows[i]["SetupTime"]) == "")
                        {
                            flowgrid.Rows[i].Cells[14].Value = "00:00:00";
                        }
                        else
                        {
                            flowgrid.Rows[i].Cells[14].Value = DT.Rows[i]["SetupTime"].ToString();//Convert.ToDateTime(DT.Rows[i]["SetupTime"]).ToString("HH:mm:ss");
                        }
                        flowgrid.Rows[i].Cells[15].Value = DT.Rows[i]["Weight"].ToString();
                        flowgrid.Rows[i].Cells[16].Value = DT.Rows[i]["Location"].ToString();
                        flowgrid.Rows[i].Cells[17].Value = DT.Rows[i]["Wiprate"].ToString();
                        flowgrid.Rows[i].Cells[19].Value = DT.Rows[i]["DrawingNoPath"].ToString();
                        if (Convert.ToString(DT.Rows[i]["CycleTime"]) == "")
                        {
                            flowgrid.Rows[i].Cells[20].Value = "00:00:00";
                        }
                        else
                        {
                            flowgrid.Rows[i].Cells[20].Value = Convert.ToString(DT.Rows[i]["CycleTime"]);
                        }
                        flowgrid.Rows[i].Cells[21].Value = DT.Rows[i]["NCPH"].ToString();
                        flowgrid.Rows[i].Cells[22].Value = DT.Rows[i]["WorkCenterCode"].ToString();
                      //  flowgrid.Rows[i].Cells[23].Value = SW.SWGet_Name("WorkCenterName", "Tbl_WorkCenter", "WorkCenterCode", Convert.ToString(flowgrid.Rows[i].Cells[22].Value));
                        flowgrid.Rows[i].Cells[23].Value = SW.SWGet_Name("LocationName", "tbl_location", "LocationCode", Convert.ToString(flowgrid.Rows[i].Cells[22].Value));
                       
                        flowgrid.Rows[i].Cells[24].Value = DT.Rows[i]["Scrap"].ToString();
                        flowgrid.Rows[i].Cells[28].Value = DT.Rows[i]["NCPB"].ToString();
                        flowgrid.Rows[i].Cells[29].Value = DT.Rows[i]["CustomerPartNo"].ToString();
                        flowgrid.Rows[i].Cells[30].Value = DT.Rows[i]["RHItem"].ToString();
                        ChkRev.Visible = true;
                        if (Convert.ToString(DT.Rows[i]["BinRequired"]).ToString() == "1")
                        {
                            flowgrid.Rows[i].Cells[25].Value = true;
                        }
                        else
                        {
                            flowgrid.Rows[i].Cells[25].Value = false;
                        }
                        flowgrid.Rows[i].Cells[26].Value = DT.Rows[i]["BinQty"].ToString();
                        if (Convert.ToString(DT.Rows[i]["BarCodeRequired"]).ToString() == "1")
                        {
                            flowgrid.Rows[i].Cells[27].Value = true;
                        }
                        else
                        {
                            flowgrid.Rows[i].Cells[27].Value = false;
                        }
                        if (Convert.ToString(DT.Rows[i]["Excess"]).ToString() == "1")
                        {
                            flowgrid.Rows[i].Cells[31].Value = true;
                        }
                        else
                        {
                            flowgrid.Rows[i].Cells[31].Value = false;
                        }
                        flowgrid.Rows[i].Cells[32].Value = DT.Rows[i]["Temperature"].ToString();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayInner(string Type, string PartNo, int RevNo)
        {
            try
            {
                DtData2 = new DataTable();
                DtData2 = BL.FlowDetails(Type, PartNo, RevNo, "", "");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayInnerSetup(string Type, string PartNo, int RevNo)
        {
            try
            {
                DtData5 = new DataTable();
                DtData5 = BL.FlowDetails(Type, PartNo, RevNo, "", "");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayInnerAssem(string Type, string PartCode, int RevNo)
        {
            try
            {
                DtData3 = new DataTable();
                DtData3 = BL.FlowDetails(Type, PartCode, RevNo, "", "");
                //if (DtData3.Rows.Count > 0)
                //{
                //    SW.SWExecuteQuery("truncate table Tbl_SubassemblyTmp");
                //    for (int i = 0; i < DtData3.Rows.Count; i++)
                //    {
                //        SW.SWExecuteQuery("insert into Tbl_SubassemblyTmp(ItemCode,OpCode,RetItemCode,RetItemName,GroupCode,MaterialCode,Quantity,SINO,RowNo)values('" + DtData3.Rows[i]["ItemCode"].ToString() + "','" + DtData3.Rows[i]["OpCode"].ToString() + "','" + DtData3.Rows[i]["RetItemCode"].ToString() + "','" + DtData3.Rows[i]["RetItemName"].ToString() + "','" + DtData3.Rows[i]["GroupCode"].ToString() + "','" + DtData3.Rows[i]["MaterialCode"].ToString() + "','" + DtData3.Rows[i]["Quantity"].ToString() + "','" + DtData3.Rows[i]["SINO"].ToString() + "','" + DtData3.Rows[i]["RowNo"].ToString() + "' )");
                //    }
                //}
                if (DtData3.Rows.Count == 0)
                {
                    SW.SWExecuteQuery("truncate table Tbl_SubassemblyTmp");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void DisplayInnerSubAssem(string Type, string PartCode, int RevNo)
        {
            try
            {
                DtData6 = new DataTable();
                DtData6 = BL.FlowDetails(Type, PartCode, RevNo, "", "");
                if (DtData6.Rows.Count > 0)
                {
                    SW.SWExecuteQuery("truncate table Tbl_SubassemblyTmp1");
                    for (int i = 0; i < DtData6.Rows.Count; i++)
                    {
                        //  SW.SWExecuteQuery("insert into Tbl_SubassemblyTmp1(ItemCode,OpCode,RetItemCode,RetItemName,GroupCode,MaterialCode,Quantity,SINO,RowNo)values('" + DtData3.Rows[i]["ItemCode"].ToString() + "','" + DtData3.Rows[i]["OpCode"].ToString() + "','" + DtData3.Rows[i]["RetItemCode"].ToString() + "','" + DtData3.Rows[i]["RetItemName"].ToString() + "','" + DtData3.Rows[i]["GroupCode"].ToString() + "','" + DtData3.Rows[i]["MaterialCode"].ToString() + "','" + DtData3.Rows[i]["Quantity"].ToString() + "','" + DtData3.Rows[i]["SINO"].ToString() + "','" + DtData3.Rows[i]["RowNo"].ToString() + "' )");
                        SW.SWExecuteQuery("insert into Tbl_SubassemblyTmp1(ItemCode,OpCode,RetItemCode,RetItemName,SubItemCode,SubItemName,GroupCode,MaterialCode,MaterialName,Quantity,SINO,RowNo)values('" + DtData6.Rows[i]["ItemCode"].ToString() + "','" + DtData6.Rows[i]["OpCode"].ToString() + "','" + DtData6.Rows[i]["RetItemCode"].ToString() + "','" + DtData6.Rows[i]["RetItemName"].ToString() + "','" + DtData6.Rows[i]["SubItemCode"].ToString() + "','" + DtData6.Rows[i]["SubItemName"].ToString() + "','" + DtData6.Rows[i]["GroupCode"].ToString() + "','" + DtData6.Rows[i]["MaterialCode"].ToString() + "','" + DtData6.Rows[i]["MaterialName"].ToString() + "','" + DtData6.Rows[i]["Quantity"].ToString() + "','" + DtData6.Rows[i]["SINO"].ToString() + "','" + DtData6.Rows[i]["RowNo"].ToString() + "' )");
                    }
                }
                if (DtData6.Rows.Count == 0)
                {
                    SW.SWExecuteQuery("truncate table Tbl_SubassemblyTmp1");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        //private void InnerDataDelBom1(DataTable DT1)
        //{
        //    try
        //    {
        //        string VntGrnNo;
        //        VntGrnNo = Convert.ToString(txtpartcode.Text);
        //        //  VntGrnNo = Convert.ToString(TxtItemcode.Text);

        //        int j = 0;
        //        j = DT1.Rows.Count;
        //        if ((j > 0))
        //        {
        //            while ((j > 0))
        //            {
        //                string OpCode = Convert.ToString(flowgrid.CurrentRow.Cells[0].Value);
        //                string RetItmCode = TxtInn2RetItemCode.Text;
        //                string ItmCode = TxtItemcode.Text;

        //                if ((DtData6.Rows[j - 1][0].ToString() == VntGrnNo & DtData6.Rows[j - 1][1].ToString() == OpCode & DtData6.Rows[j - 1][2].ToString() == RetItmCode & DtData6.Rows[j - 1][4].ToString() == ItmCode))
        //                // if ((DtData6.Rows[j - 1][0].ToString() == VntGrnNo & DtData6.Rows[j - 1][1].ToString() == OpCode & DtData6.Rows[j - 1][2].ToString() == RetItmCode))
        //                {
        //                    DtData6.Rows.Remove(DtData6.Rows[j - 1]);
        //                }
        //                j -= 1;
        //            }
        //        }
        //    }
        //    catch (Exception ex)
        //    {
        //        MessageBox.Show(ex.Message.ToString());
        //    }
        //}
        ////public void DataTable_Read6()
        ////{
        ////    try
        ////    {
        ////        // Step 1️⃣: Clear existing data
        ////        InnerDataDelBom1(DtData6);

        ////        // Step 2️⃣: If Inner Grid has Excel Data
        ////        if (GrdInnerItem.DataSource != null && GrdInnerItem.DataSource is DataTable)
        ////        {
        ////            DataTable excelData = (DataTable)GrdInnerItem.DataSource;
        ////            DtData6 = excelData.Copy();
        ////        }
        ////        else
        ////        {
        ////            // Step 3️⃣: Manual entry logic
        ////            for (int i = 0; i < GrdInnerItem.RowCount; i++)
        ////            {
        ////                if (GrdInnerItem.Rows[i].IsNewRow) continue;

        ////                DataRow DRow6 = DtData6.NewRow();
        ////                DRow6["ItemCode"] = txtpartcode.Text.Trim();
        ////                DRow6["OpCode"] = Convert.ToString(flowgrid.CurrentRow.Cells[0].Value).Trim();
        ////                DRow6["RetItemCode"] = TxtInn2RetItemCode.Text.Trim();
        ////                DRow6["RetItemName"] = TxtInn2RetItemName.Text.Trim();
        ////                DRow6["SubItemCode"] = TxtItemcode.Text.Trim();
        ////                DRow6["SubItemName"] = TxtItemName.Text.Trim();
        ////                DRow6["GroupCode"] = Convert.ToString(GrdInnerItem.Rows[i].Cells[0].Value).Trim();
        ////                DRow6["MaterialCode"] = Convert.ToString(GrdInnerItem.Rows[i].Cells[2].Value).Trim();
        ////                DRow6["MaterialName"] = Convert.ToString(GrdInnerItem.Rows[i].Cells[3].Value).Trim();
        ////                DRow6["Quantity"] = Convert.ToDecimal(GrdInnerItem.Rows[i].Cells[4].Value);
        ////                DRow6["SINO"] = i + 1;
        ////                DRow6["RowNo"] = flowgrid.CurrentRow.Index + 1;
        ////                DtData6.Rows.Add(DRow6);
        ////                DtAllocate6 = DtData6;
        ////            }
        ////        }

        ////        // Step 4️⃣: Insert into Tbl_SubassemblyTmp1
        ////        SW.SWExecuteQuery("TRUNCATE TABLE Tbl_SubassemblyTmp1");

        ////        if (DtData6 != null && DtData6.Rows.Count > 0)
        ////        {
        ////            for (int i = 0; i < DtData6.Rows.Count; i++)
        ////            {

        ////                string itemCode = DtData6.Rows[i]["ItemCode"].ToString().Trim();
        ////                string opCode = DtData6.Rows[i]["OpCode"].ToString().Trim();

        ////                string retItemName = "";
        ////                string retItemCode = "";


        ////                for (int j = 0; j < flowgrid.Rows.Count; j++)
        ////                {
        ////                    // Skip empty rows
        ////                    if (flowgrid.Rows[j].IsNewRow) continue;

        ////                    string status = Convert.ToString(flowgrid.Rows[j].Cells[3].Value).Trim();
        ////                    string gridRetItemCode = Convert.ToString(flowgrid.Rows[j].Cells[7].Value).Trim();

        ////                    if (status == "SemiFinished")
        ////                    {
        ////                        retItemCode = itemCode + "-" + opCode;

        ////                        if (gridRetItemCode == retItemCode)
        ////                        {
        ////                            retItemName = Convert.ToString(flowgrid.Rows[j].Cells[8].Value).Trim();
        ////                            break;
        ////                        }
        ////                    }
        ////                    else if (status == "Finished")
        ////                    {
        ////                        retItemCode = txtpartcode.Text.Trim();
        ////                        retItemName = txtpartname.Text.Trim();
        ////                        break;
        ////                    }
        ////                }
        ////                // 🔹 Fallback if not found
        ////                if (string.IsNullOrEmpty(retItemName))
        ////                    retItemName = TxtInn2RetItemName.Text.Trim();


        ////                string subItemCode = DtData6.Rows[i]["SubItemCode"].ToString().Trim();
        ////                string subItemName = DtData6.Rows[i]["SubItemName"].ToString().Trim();
        ////                string groupCode = DtData6.Rows[i]["GroupCode"].ToString().Trim();
        ////                string materialCode = DtData6.Rows[i]["MaterialCode"].ToString().Trim();
        ////                string materialName = DtData6.Rows[i]["MaterialName"].ToString().Trim();
        ////                string qty = DtData6.Rows[i]["Quantity"].ToString().Trim();
        ////                string sino = DtData6.Rows[i]["SINO"].ToString().Trim();
        ////                string rowNo = DtData6.Rows[i]["RowNo"].ToString().Trim();

        ////                // Escape single quotes
        ////                retItemName = retItemName.Replace("'", "''");
        ////                subItemName = subItemName.Replace("'", "''");
        ////                materialName = materialName.Replace("'", "''");

        ////                string sql = "INSERT INTO Tbl_SubassemblyTmp1 " +
        ////                             "(ItemCode, OpCode, RetItemCode, RetItemName, SubItemCode, SubItemName, " +
        ////                             "GroupCode, MaterialCode, MaterialName, Quantity, SINO, RowNo) " +
        ////                             "VALUES ('" + itemCode + "','" + opCode + "','" + retItemCode + "','" + retItemName + "','" +
        ////                             subItemCode + "','" + subItemName + "','" + groupCode + "','" + materialCode + "','" +
        ////                             materialName + "','" + qty + "','" + sino + "','" + rowNo + "')";
        ////                SW.SWExecuteQuery(sql);
        ////            }




        ////        }

        ////        // Step 5️⃣: Highlight rows in GrdAssemblies where sub-subassembly found
        ////        if (DtData6.Rows.Count > 0)
        ////        {
        ////            foreach (DataGridViewRow row in GrdAssemblies.Rows)
        ////            {
        ////                if (!row.IsNewRow)
        ////                {
        ////                    string subItemCode = Convert.ToString(row.Cells[2].Value).Trim();
        ////                    if (subItemCode == TxtItemcode.Text.Trim())
        ////                    {
        ////                        row.DefaultCellStyle.BackColor = Color.LightGreen;
        ////                        row.DefaultCellStyle.ForeColor = Color.Black;
        ////                    }
        ////                }
        ////            }
        ////        }


        ////    }
        ////    catch (Exception ex)
        ////    {
        ////        MessageBox.Show(ex.Message.ToString());
        ////    }
        ////}
        public void DisplayInnerSubAssem1(string Type, string PartCode, int RevNo)
        {
            try
            {
                DtData8 = new DataTable();
                DtData8 = BL.FlowDetails(Type, PartCode, RevNo, "", "");
                if (DtData8.Rows.Count > 0)
                {
                    SW.SWExecuteQuery("truncate table Tbl_SubassemblyTmp2");
                    for (int i = 0; i < DtData8.Rows.Count; i++)
                    {
                        //  SW.SWExecuteQuery("insert into Tbl_SubassemblyTmp1(ItemCode,OpCode,RetItemCode,RetItemName,GroupCode,MaterialCode,Quantity,SINO,RowNo)values('" + DtData3.Rows[i]["ItemCode"].ToString() + "','" + DtData3.Rows[i]["OpCode"].ToString() + "','" + DtData3.Rows[i]["RetItemCode"].ToString() + "','" + DtData3.Rows[i]["RetItemName"].ToString() + "','" + DtData3.Rows[i]["GroupCode"].ToString() + "','" + DtData3.Rows[i]["MaterialCode"].ToString() + "','" + DtData3.Rows[i]["Quantity"].ToString() + "','" + DtData3.Rows[i]["SINO"].ToString() + "','" + DtData3.Rows[i]["RowNo"].ToString() + "' )");
                        SW.SWExecuteQuery("insert into Tbl_SubassemblyTmp2(ItemCode,OpCode,RetItemCode,RetItemName,SINO,RowNo)values('" + DtData8.Rows[i]["ItemCode"].ToString() + "','" + DtData8.Rows[i]["OpCode"].ToString() + "','" + DtData8.Rows[i]["RetItemCode"].ToString() + "','" + DtData8.Rows[i]["RetItemName"].ToString() + "','" + DtData8.Rows[i]["SINO"].ToString() + "','" + DtData8.Rows[i]["RowNo"].ToString() + "' )");
                    }
                }
                if (DtData8.Rows.Count == 0)
                {
                    SW.SWExecuteQuery("truncate table Tbl_SubassemblyTmp2");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void DisplayInnerTool(string Type, string PartCode, int RevNo)
        {
            try
            {
                DtData4 = new DataTable();
                DtData4 = BL.FlowDetails(Type, PartCode, RevNo, "", "");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void flowgrid_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (MdlAuto.BomApprove == 0)
                {
                    if (Convert.ToString(flowgrid.CurrentRow.Cells[20].Value) != "")
                    {
                        int DHours, Dminute, GHours, Gminute = 0;
                        int Minutes = 0;
                        string GH, GM;


                        DHours = Convert.ToInt32(Convert.ToDateTime(flowgrid.CurrentRow.Cells[20].Value).Hour);
                        //Dminute = Convert.ToInt32(Convert.ToDateTime(Convert.ToString(flowgrid.CurrentRow.Cells[20].Value)).Minute);
                        //DSeconds = Convert.ToInt32(Convert.ToDateTime(Convert.ToString(flowgrid.CurrentRow.Cells[20].Value)).Second);

                        //Hours = (DHours * 3600);
                        //Minutes = (Dminute * 60);
                        //Seconds = (DSeconds);

                        // Hours1 = Hours + Minutes + Seconds;
                        if (DHours > 0)
                        {
                            int NCPH;
                            NCPH = 3600 / DHours;
                            flowgrid.CurrentRow.Cells[21].Value = NCPH.ToString();
                        }


                    }
                    if (flowgrid.CurrentCell.ColumnIndex == 12)
                    {
                        PnlSetUp.Visible = false;
                        string OperCode = Convert.ToString(flowgrid.CurrentRow.Cells[0].Value);
                        string RetItemCode = Convert.ToString(flowgrid.CurrentRow.Cells[7].Value);
                        if (OperCode != "" & RetItemCode != "")
                        {
                            InnerPanel.Visible = true;
                            flowgridinner.Visible = true;
                            groupBox1.Visible = false;
                            groupBox2.Visible = false;
                            flowgrid.Visible = false;
                            InnerPanel2.Visible = false;
                            GrdAssemblies.Visible = false;
                            ChkRev.Visible = false;
                            LblRevNo.Visible = false;
                            LblRevDate.Visible = false;
                            lblRevReason.Visible = false;
                            LblEffDate.Visible = false;
                            txtCustRev.Visible = false;
                            txtRevDt.Visible = false;
                            txtRevisionReason.Visible = false;
                            TxtEffDate.Visible = false;
                            LblRowDel.Visible = false;
                            DTP1.Visible = false;
                            DTP2.Visible = false;
                            LblS5.Visible = false;
                            LblS6.Visible = false;
                            txtretitmcode.Text = Convert.ToString(flowgrid.CurrentRow.Cells[7].Value);
                            txtretitmname.Text = Convert.ToString(flowgrid.CurrentRow.Cells[8].Value);
                            TxtOpCode.Text = Convert.ToString(flowgrid.CurrentRow.Cells[0].Value);
                            TxtFlowItem.Clear();
                            TxtInnPartNo.Text = txtpartcode.Text;
                            TxtInnPartName.Text = txtpartname.Text;
                            MainVisibleStatus("Disable");
                            if (DtData2.Rows.Count >= 1)
                            {
                                FillInnerGridInsp(DtData2, "DtData2");
                            }
                        }
                    }


                    if (flowgrid.CurrentCell.ColumnIndex == 13)
                    {
                        PnlSetUp.Visible = true;
                        string OperCode = Convert.ToString(flowgrid.CurrentRow.Cells[0].Value);
                        string RetItemCode = Convert.ToString(flowgrid.CurrentRow.Cells[7].Value);
                        if (OperCode != "" & RetItemCode != "")
                        {
                            InnerPanel.Visible = false;
                            flowgridinner.Visible = false;
                            groupBox1.Visible = false;
                            groupBox2.Visible = false;
                            flowgrid.Visible = false;
                            InnerPanel2.Visible = false;
                            GrdAssemblies.Visible = false;
                            ChkRev.Visible = false;
                            LblRevNo.Visible = false;
                            LblRevDate.Visible = false;
                            lblRevReason.Visible = false;
                            LblEffDate.Visible = false;
                            txtCustRev.Visible = false;
                            txtRevDt.Visible = false;
                            txtRevisionReason.Visible = false;
                            TxtEffDate.Visible = false;
                            LblRowDel.Visible = false;
                            DTP1.Visible = false;
                            DTP2.Visible = false;
                            LblS5.Visible = false;
                            LblS6.Visible = false;
                            TxtSetupRetItemcode.Text = Convert.ToString(flowgrid.CurrentRow.Cells[7].Value);
                            TxtSetupRetItemName.Text = Convert.ToString(flowgrid.CurrentRow.Cells[8].Value);
                            TxtSetupOpcode.Text = Convert.ToString(flowgrid.CurrentRow.Cells[0].Value);
                            TxtFlowItemSetup.Clear();
                            TxtSetupItemcode.Text = txtpartcode.Text;
                            TxtSetupItemName.Text = txtpartname.Text;
                            MainVisibleStatus("Disable");
                            PnlSetUp.Visible = true;
                            GrdSetupParameters.Visible = true;
                            if (DtData5.Rows.Count >= 1)
                            {
                                FillInnerGridSetup(DtData5, "DtData5");
                            }
                        }
                    }



                    else if (flowgrid.CurrentCell.ColumnIndex == 9)
                    {
                        string OperCode = Convert.ToString(flowgrid.CurrentRow.Cells[0].Value);
                        string RetItemCode = Convert.ToString(flowgrid.CurrentRow.Cells[7].Value);
                        if (OperCode != "" & RetItemCode != "")
                        {
                            PnlSetUp.Visible = false;
                            groupBox1.Visible = false;
                            groupBox2.Visible = false;
                            InnerPanel2.Visible = true;
                            GrdAssemblies.Visible = true;
                            //InnerPanel2.Width = 787;
                            //InnerPanel2.Height = 350;
                            // InnerPanel2.Left = (this.Width / 2) - (InnerPanel2.Width / 2);
                            //  InnerPanel2.Top = (this.Height / 2) - (InnerPanel2.Height / 2);
                            flowgrid.Visible = false;
                            flowgridinner.Visible = false;
                            InnerPanel.Visible = false;
                            TxtInn2RetItemCode.Text = Convert.ToString(flowgrid.CurrentRow.Cells[7].Value);
                            TxtInn2RetItemName.Text = Convert.ToString(flowgrid.CurrentRow.Cells[8].Value);
                            TxtInn2PartNo.Text = txtpartcode.Text;
                            TxtInn2PartName.Text = txtpartname.Text;

                            MainVisibleStatus("Disable");
                            if (DtData3.Rows.Count >= 1)
                            {
                                //if (ChkRev.Checked == true)
                                //{
                                //    DtData3.Rows.Clear();
                                //    SW.SWExecuteQuery("truncate table Tbl_SubassemblyTmp");
                                //    SW.SWExecuteQuery("truncate table Tbl_SubassemblyTmp1");
                                //    SW.SWExecuteQuery("truncate table Tbl_SubassemblyTmp2");
                                //}
                                //else
                                //{
                                    FillInnerGridAss(DtData3, "DtData3");
                                //}
                                    
                            }
                        }
                        else
                        {
                            GrdAssemblies.Rows.Clear();
                        }
                    }
                    else if (flowgrid.CurrentCell.ColumnIndex == 10)
                    {
                        PnlSetUp.Visible = false;
                        string OperCode = Convert.ToString(flowgrid.CurrentRow.Cells[0].Value);
                        string RetItemCode = Convert.ToString(flowgrid.CurrentRow.Cells[7].Value);
                        if (OperCode != "" & RetItemCode != "")
                        {
                            ToolPanel.Visible = true;
                            GridTool.Visible = true;
                            //ToolPanel.Width = 787;
                            //ToolPanel.Height = 350;
                            //  ToolPanel.Left = (this.Width / 2) - (ToolPanel.Width / 2);
                            //  ToolPanel.Top = (this.Height / 2) - (ToolPanel.Height / 2);
                            flowgrid.Visible = false;
                            flowgridinner.Visible = false;
                            InnerPanel.Visible = false;
                            InnerPanel2.Visible = false;
                            ChkRev.Visible = false;
                            lbldate.Visible = false;
                            LblRevDate.Visible = false;
                            lblRevReason.Visible = false;
                            LblEffDate.Visible = false;
                            txtRevDt.Visible = false;
                            txtRevisionReason.Visible = false;
                            TxtEffDate.Visible = false;
                            LblS5.Visible = false;
                            LblS6.Visible = false;
                            DTP1.Visible = false;
                            DTP2.Visible = false;
                            LblRevNo.Visible = false;
                            txtCustRev.Visible = false;
                            TxtTRetCode.Text = Convert.ToString(flowgrid.CurrentRow.Cells[7].Value);
                            TxtTRetName.Text = Convert.ToString(flowgrid.CurrentRow.Cells[8].Value);
                            TxtTPartNo.Text = txtpartcode.Text;
                            TxtTPartName.Text = txtpartname.Text;
                            MainVisibleStatus("Disable");
                            if (DtData4.Rows.Count >= 1)
                            {
                                FillInnerGridTool(DtData4, "DtData4");
                            }
                        }
                        else
                        {
                            GridTool.Rows.Clear();
                        }
                    }
                    else if (flowgrid.CurrentCell.ColumnIndex == 5)
                    {
                        PnlSetUp.Visible = false;
                        if (Convert.ToString(flowgrid.CurrentRow.Cells[0].Value) != "")
                        {
                            DialogResult result = openFileDialog1.ShowDialog(); // Show the dialog.
                            if (result == DialogResult.OK) // Test result.
                            {
                                string file = openFileDialog1.FileName;
                                String filename = DialogResult.ToString();
                                flowgrid.CurrentRow.Cells[19].Value = file;
                                FileExtension = Path.GetExtension(Convert.ToString(flowgrid.CurrentRow.Cells[19].Value));


                            }
                        }
                    }


                    else if (flowgrid.CurrentCell.ColumnIndex == 6)
                    {
                        PnlSetUp.Visible = false;
                        if (Convert.ToString(flowgrid.CurrentRow.Cells[0].Value) != "")
                        {
                            //if (BtnSubmit.Text == "&Update")
                            //{
                            if (Convert.ToString(flowgrid.CurrentRow.Cells[19].Value) != "")
                            {
                                DataSet DS = new DataSet();
                                DS = BL.Salessettingscreen("Selecthd", "");
                                int row = DS.Tables[0].Rows.Count;
                                if (row > 0)
                                {
                                    if (Convert.ToString(DS.Tables[0].Rows[0]["AttchDoc"]) == "1")
                                    {
                                        if (Convert.ToString(flowgrid.CurrentRow.Cells[19].Value) != "")
                                        {
                                            string PAth = Convert.ToString(flowgrid.CurrentRow.Cells[19].Value);
                                            string targetURL = "http:" + PAth;
                                            System.Diagnostics.Process.Start(targetURL);
                                            //System.Diagnostics.Process.Start(Convert.ToString(GrdFeasibilityRev.CurrentRow.Cells[4].Value));
                                        }
                                    }
                                    else
                                    {
                                        System.Diagnostics.Process.Start(Convert.ToString(flowgrid.CurrentRow.Cells[19].Value));
                                    }
                                }
                                else
                                {
                                    System.Diagnostics.Process.Start(Convert.ToString(flowgrid.CurrentRow.Cells[19].Value));
                                }


                            }
                            //   }
                        }

                    }



                    //if (flowgrid.CurrentCell.ColumnIndex == 6)
                    //{

                    //    if (Convert.ToString(flowgrid.CurrentRow.Cells[18].Value) != "")
                    //    {
                    //        System.Diagnostics.Process.Start(Convert.ToString(flowgrid.CurrentRow.Cells[18].Value));
                    //    }


                    //}

                }
                BinRequiredQty();

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void btnok_Click(object sender, EventArgs e)
        {
            try
            {
                DataTable_Read();
                groupBox1.Visible = true;
                groupBox2.Visible = true;
                flowgrid.Visible = true;
                flowgridinner.Visible = false;
                InnerPanel.Visible = false;
                MainVisibleStatus("Enable");
                ChkRev.Visible = false;
                LblRevNo.Visible = false;
                LblRevDate.Visible = false;
                lblRevReason.Visible = false;
                LblEffDate.Visible = false;
                txtCustRev.Visible = false;
                txtRevDt.Visible = false;
                txtRevisionReason.Visible = false;
                TxtEffDate.Visible = false;
                DTP1.Visible = false;
                DTP2.Visible = false;
                LblS5.Visible = false;
                LblS6.Visible = false;
                if (StrAction == "Update")
                {
                    ChkRev.Visible = true;
                    if (ChkRev.Checked == true)
                    {
                        LblRevNo.Visible = true;
                        LblRevDate.Visible = true;
                        lblRevReason.Visible = true;
                        LblEffDate.Visible = true;
                        txtCustRev.Visible = true;
                        txtRevDt.Visible = true;
                        txtRevisionReason.Visible = true;
                        TxtEffDate.Visible = true;
                        DTP1.Visible = true;
                        DTP2.Visible = true;
                        LblS5.Visible = true;
                        LblS6.Visible = true;
                    }
                    else
                    {
                        LblRevNo.Visible = false;
                        LblRevDate.Visible = false;
                        lblRevReason.Visible = false;
                        LblEffDate.Visible = false;
                        txtCustRev.Visible = false;
                        txtRevDt.Visible = false;
                        txtRevisionReason.Visible = false;
                        TxtEffDate.Visible = false;
                        DTP1.Visible = false;
                        DTP2.Visible = false;
                        LblS5.Visible = false;
                        LblS6.Visible = false;
                    }
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        public void DataTable_Read()
        {
            try
            {
                InnerDataDel(DtData2);
                for (int i = 0; i < flowgridinner.RowCount - 1; i++)
                {
                    DRow2 = DtData2.NewRow();
                    DRow2["ItemCode"] = txtpartcode.Text;
                    DRow2["OpCode"] = Convert.ToString(flowgrid.CurrentRow.Cells[0].Value);
                    DRow2["RetItemCode"] = txtretitmcode.Text;
                    DRow2["RetItemName"] = txtretitmname.Text;
                    DRow2["Type"] = Convert.ToString(flowgridinner.Rows[i].Cells[0].Value);
                    DRow2["Characters"] = Convert.ToString(flowgridinner.Rows[i].Cells[1].Value);
                    DRow2["Specification"] = Convert.ToString(flowgridinner.Rows[i].Cells[2].Value);
                    DRow2["TMinSign"] = Convert.ToString(flowgridinner.Rows[i].Cells[3].Value);
                    DRow2["TolMinimum"] = Convert.ToDouble(flowgridinner.Rows[i].Cells[4].Value);
                    DRow2["TMaxSign"] = Convert.ToString(flowgridinner.Rows[i].Cells[5].Value);
                    DRow2["TolMaximum"] = Convert.ToDouble(flowgridinner.Rows[i].Cells[6].Value);
                    DRow2["Classification"] = Convert.ToString(flowgridinner.Rows[i].Cells[7].Value);
                    DRow2["MethOfCheck"] = Convert.ToString(flowgridinner.Rows[i].Cells[8].Value);
                    DRow2["SINo"] = Convert.ToInt16(i + 1);
                    DRow2["RowNo"] = Convert.ToInt16(flowgrid.CurrentRow.Index) + 1;
                    DtData2.Rows.Add(DRow2);
                    DtAllocate2 = DtData2;
                }
                flowgridinner.Rows.Clear();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DataTable_Read5()
        {
            try
            {
                InnerDataDel5(DtData5);
                for (int i = 0; i < GrdSetupParameters.RowCount - 1; i++)
                {
                    DRow5 = DtData5.NewRow();
                    DRow5["ItemCode"] = txtpartcode.Text;
                    DRow5["OpCode"] = Convert.ToString(flowgrid.CurrentRow.Cells[0].Value);
                    DRow5["RetItemCode"] = TxtSetupRetItemcode.Text;
                    DRow5["RetItemName"] = TxtSetupRetItemName.Text;
                    DRow5["Type"] = Convert.ToString(GrdSetupParameters.Rows[i].Cells[0].Value);
                    DRow5["Characters"] = Convert.ToString(GrdSetupParameters.Rows[i].Cells[1].Value);
                    DRow5["Specification"] = Convert.ToString(GrdSetupParameters.Rows[i].Cells[2].Value);
                    DRow5["TMinSign"] = Convert.ToString(GrdSetupParameters.Rows[i].Cells[3].Value);
                    DRow5["TolMinimum"] = Convert.ToDouble(GrdSetupParameters.Rows[i].Cells[4].Value);
                    DRow5["TMaxSign"] = Convert.ToString(GrdSetupParameters.Rows[i].Cells[5].Value);
                    DRow5["TolMaximum"] = Convert.ToDouble(GrdSetupParameters.Rows[i].Cells[6].Value);
                    DRow5["Classification"] = Convert.ToString(GrdSetupParameters.Rows[i].Cells[7].Value);
                    DRow5["MethOfCheck"] = Convert.ToString(GrdSetupParameters.Rows[i].Cells[8].Value);
                    DRow5["SINo"] = Convert.ToInt16(i + 1);
                    DRow5["RowNo"] = Convert.ToInt16(flowgrid.CurrentRow.Index) + 1;
                    DtData5.Rows.Add(DRow5);
                    DtAllocate5 = DtData5;
                }
                GrdSetupParameters.Rows.Clear();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void MainVisibleStatus(String Status)
        {
            if (Status == "Disable")
            {

            }
            else if (Status == "Enable")
            {
                flowgrid.Visible = true;
                InnerPanel.Visible = false;
                InnerPanel2.Visible = false;
                ToolPanel.Visible = false;
            }
        }

        private void InnerDataDel(DataTable DT1)
        {
            try
            {
                string VntGrnNo;
                VntGrnNo = Convert.ToString(txtpartcode.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        string OpCode = Convert.ToString(flowgrid.CurrentRow.Cells[0].Value);
                        string RetItmCode = txtretitmcode.Text;
                        if ((DtData2.Rows[j - 1][0].ToString() == VntGrnNo & DtData2.Rows[j - 1][1].ToString() == OpCode & DtData2.Rows[j - 1][2].ToString() == RetItmCode))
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
        private void InnerDataDel(DataTable DT1, String OperCode, String RetItemCode)
        {
            try
            {
                string VntGrnNo = Convert.ToString(txtpartcode.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData3.Rows[j - 1][0].ToString() == VntGrnNo & (DtData3.Rows[j - 1][1].ToString() == OperCode)) && (DtData3.Rows[j - 1][0].ToString() == VntGrnNo & (DtData3.Rows[j - 1][2].ToString() == RetItemCode)))
                        {

                            SW.SWExecuteQuery("delete  from Tbl_SubassemblyTmp where itemcode='" + VntGrnNo + "' and RetItemCode='" + DtData3.Rows[j - 1][2].ToString() + "'");// and MaterialCode='" + DtData3.Rows[j - 1][5].ToString() + "'");
                            SW.SWExecuteQuery("delete  from Tbl_SubassemblyTmp1 where itemcode='" + VntGrnNo + "' and RetItemCode='" + DtData3.Rows[j - 1][2].ToString() + "'");// and SubItemCode='" + DtData3.Rows[j - 1][5].ToString() + "'");
                            SW.SWExecuteQuery("delete  from Tbl_SubassemblyTmp2 where itemcode='" + VntGrnNo + "' and RetItemCode='" + DtData3.Rows[j - 1][2].ToString() + "'");


                           // InnerDataDelMain1(DtData6, OperCode, RetItemCode);
                            DtData3.Rows.Remove(DtData3.Rows[j - 1]);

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
        private void InnerDataDelMain(DataTable DT1, String OperCode, String RetItemCode)
        {
            try
            {
                string VntGrnNo = Convert.ToString(txtpartcode.Text);


                int j = 0;
                j = DT1.Rows.Count;
                String RetItemCode1 = DtData8.Rows[j - 1][2].ToString();
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData8.Rows[j - 1][0].ToString() == VntGrnNo & (DtData8.Rows[j - 1][1].ToString() == OperCode)) && (DtData8.Rows[j - 1][0].ToString() == VntGrnNo & (DtData8.Rows[j - 1][2].ToString() == RetItemCode1)))
                        // if ((DtData3.Rows[j - 1][0].ToString() == VntGrnNo & (DtData3.Rows[j - 1][1].ToString() == OperCode)) && (DtData3.Rows[j - 1][2].ToString() == RetItemCode & (DtData3.Rows[j - 1][5].ToString() == MaterialCode)))
                        {

                            //SW.SWExecuteQuery("delete  from Tbl_SubassemblyTmp where itemcode='" + VntGrnNo + "' and RetItemCode='" + DtData3.Rows[j - 1][2].ToString() + "' and MaterialCode='" + DtData3.Rows[j - 1][5].ToString() + "'");
                            //SW.SWExecuteQuery("delete  from Tbl_SubassemblyTmp1 where itemcode='" + VntGrnNo + "' and RetItemCode='" + DtData3.Rows[j - 1][2].ToString() + "' and SubItemCode='" + DtData3.Rows[j - 1][5].ToString() + "'");
                            SW.SWExecuteQuery("delete  from Tbl_SubassemblyTmp where itemcode='" + VntGrnNo + "' and RetItemCode='" + RetItemCode1 + "' ");
                            SW.SWExecuteQuery("delete  from Tbl_SubassemblyTmp1 where itemcode='" + VntGrnNo + "' and RetItemCode='" + RetItemCode1 + "' ");
                            SW.SWExecuteQuery("delete  from Tbl_SubassemblyTmp2 where itemcode='" + VntGrnNo + "' and RetItemCode='" + RetItemCode1 + "' ");

                            DtData8.Rows.Remove(DtData8.Rows[j - 1]);
                            //  InnerDataDelF2Inner(DtData6, Convert.ToString(flowgrid.CurrentRow.Cells[0].Value), Convert.ToString(flowgrid.CurrentRow.Cells[7].Value));
                            InnerDataDel(DtData3, OperCode, RetItemCode);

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
        //private void InnerDataDelF2Bom(DataTable DT1, String OperCode, String RetItemCode)
        //{
        //    try
        //    {
        //        string VntGrnNo = Convert.ToString(txtpartcode.Text);


        //        int j = 0;
        //        j = DT1.Rows.Count;
        //        String MaterialCode = DtData3.Rows[j - 1][5].ToString();
        //        if ((j > 0))
        //        {
        //            while ((j > 0))
        //            {
        //                // if ((DtData3.Rows[j - 1][0].ToString() == VntGrnNo & (DtData3.Rows[j - 1][1].ToString() == OperCode)) && (DtData3.Rows[j - 1][0].ToString() == VntGrnNo & (DtData3.Rows[j - 1][2].ToString() == RetItemCode)))
        //                if ((DtData3.Rows[j - 1][0].ToString() == VntGrnNo & (DtData3.Rows[j - 1][1].ToString() == OperCode)) && (DtData3.Rows[j - 1][2].ToString() == RetItemCode & (DtData3.Rows[j - 1][5].ToString() == MaterialCode)))
        //                {

        //                    SW.SWExecuteQuery("delete  from Tbl_SubassemblyTmp where itemcode='" + VntGrnNo + "' and RetItemCode='" + DtData3.Rows[j - 1][2].ToString() + "' and MaterialCode='" + DtData3.Rows[j - 1][5].ToString() + "'");
        //                    SW.SWExecuteQuery("delete  from Tbl_SubassemblyTmp1 where itemcode='" + VntGrnNo + "' and RetItemCode='" + DtData3.Rows[j - 1][2].ToString() + "' and SubItemCode='" + DtData3.Rows[j - 1][5].ToString() + "'");

        //                    DtData3.Rows.Remove(DtData3.Rows[j - 1]);
        //                   // InnerDataDelF2Inner(DtData6, Convert.ToString(flowgrid.CurrentRow.Cells[0].Value), Convert.ToString(flowgrid.CurrentRow.Cells[7].Value));


        //                }
        //                j -= 1;
        //            }
        //        }
        //    }
        //    catch (Exception ex)
        //    {
        //        MessageBox.Show(ex.Message.ToString());
        //    }
        //}

        private void InnerDataDelF2Bom(DataTable DT1, String OperCode, String RetItemCode)
        {
            try
            {
                string VntGrnNo = Convert.ToString(txtpartcode.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData3.Rows[j - 1][0].ToString() == VntGrnNo & (DtData3.Rows[j - 1][1].ToString() == OperCode)) && (DtData3.Rows[j - 1][0].ToString() == VntGrnNo & (DtData3.Rows[j - 1][2].ToString() == RetItemCode)))
                        {
                            DtData3.Rows.Remove(DtData3.Rows[j - 1]);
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


        //private void InnerDataDelF2Inner(DataTable DT1, String OperCode, String RetItemCode)
        //{
        //    try
        //    {

        //        string VntGrnNo = Convert.ToString(TxtItemcode.Text);
        //        string VntGrnNo1 = Convert.ToString(txtpartcode.Text);
        //        int j = 0;
        //        j = DT1.Rows.Count;
        //        if ((j > 0))
        //        {
        //            while ((j > 0))
        //            {
        //                // if (( (DtData6.Rows[j - 1][1].ToString() == OperCode)) && ( (DtData6.Rows[j - 1][2].ToString() == RetItemCode)))
        //                if ((DtData6.Rows[j - 1][4].ToString() == VntGrnNo & (DtData6.Rows[j - 1][1].ToString() == OperCode)) && (DtData6.Rows[j - 1][0].ToString() == VntGrnNo1 & (DtData6.Rows[j - 1][2].ToString() == RetItemCode)))
        //                {
        //                    DtData6.Rows.Remove(DtData6.Rows[j - 1]);
        //                }
        //                j -= 1;
        //            }
        //        }
        //    }
        //    catch (Exception ex)
        //    {
        //        MessageBox.Show(ex.Message.ToString());
        //    }
      //  }


        //private void InnerDataDelMain1(DataTable DT1, String OperCode, String RetItemCode)
        //{
        //    try
        //    {

        //        // string VntGrnNo = Convert.ToString(TxtItemcode.Text);
        //        string VntGrnNo = Convert.ToString(txtpartcode.Text);
        //        int j = 0;
        //        j = DT1.Rows.Count;
        //        if ((j > 0))
        //        {
        //            while ((j > 0))
        //            {
        //                if (((DtData6.Rows[j - 1][0].ToString() == VntGrnNo) & (DtData6.Rows[j - 1][1].ToString() == OperCode)) && ((DtData6.Rows[j - 1][2].ToString() == RetItemCode)))


        //                // if ((DtData6.Rows[j - 1][4].ToString() == VntGrnNo & (DtData6.Rows[j - 1][1].ToString() == OperCode)) && (DtData6.Rows[j - 1][0].ToString() == VntGrnNo1 & (DtData6.Rows[j - 1][2].ToString() == RetItemCode)))
        //                {

        //                    DtData6.Rows.Remove(DtData6.Rows[j - 1]);
        //                }
        //                j -= 1;
        //            }
        //        }
        //    }
        //    catch (Exception ex)
        //    {
        //        MessageBox.Show(ex.Message.ToString());
        //    }



        //    try
        //    {

        //     //   string VntGrnNo = Convert.ToString(TxtItemcode.Text);
        //        string VntGrnNo1 = Convert.ToString(txtpartcode.Text);
        //        int j = 0;
        //        j = DT1.Rows.Count;
        //        if ((j > 0))
        //        {
        //            while ((j > 0))
        //            {
        //                // if (( (DtData6.Rows[j - 1][1].ToString() == OperCode)) && ( (DtData6.Rows[j - 1][2].ToString() == RetItemCode)))
        //                if ((DtData6.Rows[j - 1][4].ToString() == VntGrnNo & (DtData6.Rows[j - 1][1].ToString() == OperCode)) && (DtData6.Rows[j - 1][0].ToString() == VntGrnNo1 & (DtData6.Rows[j - 1][2].ToString() == RetItemCode)))
        //                {
        //                    DtData6.Rows.Remove(DtData6.Rows[j - 1]);
        //                }
        //                j -= 1;
        //            }
        //        }
        //    }
        //    catch (Exception ex)
        //    {
              //  MessageBox.Show(ex.Message.ToString());
            //}
       // }


        private void InnerDataDel5(DataTable DT1)
        {
            try
            {
                string VntGrnNo;
                VntGrnNo = Convert.ToString(txtpartcode.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        string OpCode = Convert.ToString(flowgrid.CurrentRow.Cells[0].Value);
                        string RetItmCode = TxtSetupRetItemcode.Text;
                        if ((DtData5.Rows[j - 1][0].ToString() == VntGrnNo & DtData5.Rows[j - 1][1].ToString() == OpCode & DtData5.Rows[j - 1][2].ToString() == RetItmCode))
                        {
                            DtData5.Rows.Remove(DtData5.Rows[j - 1]);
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

        private void InnerDataDelBom(DataTable DT1)
        {
            try
            {
                string VntGrnNo;
                VntGrnNo = Convert.ToString(txtpartcode.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        string OpCode = Convert.ToString(flowgrid.CurrentRow.Cells[0].Value);
                        string RetItmCode = TxtInn2RetItemCode.Text;
                        if ((DtData3.Rows[j - 1][0].ToString() == VntGrnNo & DtData3.Rows[j - 1][1].ToString() == OpCode & DtData3.Rows[j - 1][2].ToString() == RetItmCode))
                        {
                            DtData3.Rows.Remove(DtData3.Rows[j - 1]);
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

        private void btncancel_Click(object sender, EventArgs e)
        {
            try
            {
                InnerPanel.Visible = false;
                MainVisibleStatus("Enable");
                groupBox1.Visible = true;
                groupBox2.Visible = true;
                flowgridinner.Rows.Clear();
                ChkRev.Visible = false;
                LblRevNo.Visible = false;
                LblRevDate.Visible = false;
                lblRevReason.Visible = false;
                LblEffDate.Visible = false;
                txtCustRev.Visible = false;
                txtRevDt.Visible = false;
                txtRevisionReason.Visible = false;
                TxtEffDate.Visible = false;
                DTP1.Visible = false;
                DTP2.Visible = false;
                LblS5.Visible = false;
                LblS6.Visible = false;
                if (StrAction == "Update")
                {
                    ChkRev.Visible = true;
                    if (ChkRev.Checked == true)
                    {
                        LblRevNo.Visible = true;
                        LblRevDate.Visible = true;
                        lblRevReason.Visible = true;
                        LblEffDate.Visible = true;
                        txtCustRev.Visible = true;
                        txtRevDt.Visible = true;
                        txtRevisionReason.Visible = true;
                        TxtEffDate.Visible = true;
                        DTP1.Visible = true;
                        DTP2.Visible = true;
                        LblS5.Visible = true;
                        LblS6.Visible = true;
                    }
                    else
                    {
                        LblRevNo.Visible = false;
                        LblRevDate.Visible = false;
                        lblRevReason.Visible = false;
                        LblEffDate.Visible = false;
                        txtCustRev.Visible = false;
                        txtRevDt.Visible = false;
                        txtRevisionReason.Visible = false;
                        TxtEffDate.Visible = false;
                        DTP1.Visible = false;
                        DTP2.Visible = false;
                        LblS5.Visible = false;
                        LblS6.Visible = false;
                    }
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void txtpartno_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if ((StrAction == "Save") && e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("PartNo");
                        FrmView FrmV = new FrmView(this, "Flow");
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
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void flowgrid_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (MdlAuto.BomApprove == 0)
                {
                    if (Convert.ToString(flowgrid.CurrentRow.Cells[20].Value) != "")
                    {
                        int DHours, Dminute, DSeconds, GHours, Gminute, GSeconds = 0;
                        int Hours = 0, Minutes = 0, Seconds = 0, Hours1 = 0;
                        string GH, GM, GS;


                        //GH = Convert.ToString(flowgrid.CurrentRow.Cells[20].Value);
                        //GM = Convert.ToString(flowgrid.CurrentRow.Cells[20].Value);
                        //GS = Convert.ToString(flowgrid.CurrentRow.Cells[20].Value);
                        //if (GH == "")
                        //{
                        //    GH = "00";
                        //}
                        //if (GM == "")
                        //{
                        //    GM = "00:00";
                        //}
                        //if (GS == "")
                        //{
                        //    GS = "00:00:00";
                        //}
                        DHours = Convert.ToInt32(Convert.ToDateTime(flowgrid.CurrentRow.Cells[20].Value).Hour);
                        //Dminute = Convert.ToInt32(Convert.ToDateTime(Convert.ToString(flowgrid.CurrentRow.Cells[20].Value)).Minute);
                        //DSeconds = Convert.ToInt32(Convert.ToDateTime(Convert.ToString(flowgrid.CurrentRow.Cells[20].Value)).Second);

                        //Hours = (DHours * 3600);
                        //Minutes = (Dminute * 60);
                        //Seconds = (DSeconds);

                        // Hours1 = Hours + Minutes + Seconds;
                        if (DHours > 0)
                        {
                            int NCPH;
                            NCPH = 3600 / DHours;
                            flowgrid.CurrentRow.Cells[21].Value = NCPH.ToString();
                        }

                        //if (Dminute > 0)
                        //{
                        //    Minutes = (DHours * 60) + Dminute;
                        //    if (Minutes > 0)
                        //    {
                        //        int NCPH;
                        //        NCPH = 60 / Minutes;
                        //        flowgrid.CurrentRow.Cells[21].Value = NCPH.ToString();
                        //    }
                        //}
                        //else
                        //{
                        //    Seconds = (DHours * 3600) + DSeconds;
                        //    if (Seconds > 0)
                        //    {
                        //        int NCPH;
                        //        NCPH = 60 / Seconds;
                        //        flowgrid.CurrentRow.Cells[21].Value = NCPH.ToString();
                        //    }
                        //}



                    }
                    if (flowgrid.CurrentCell.ColumnIndex == 0)
                    {
                        LblHelp1.Visible = true;
                    }
                    LblRowIns.Visible = true;
                    if (flowgrid.RowCount > 1)
                    {
                        LblRowDel.Visible = true;
                    }
                    else
                    {
                        LblRowDel.Visible = false;
                    }
                    if (Convert.ToString(flowgrid.CurrentRow.Cells[3].Value) == "Finished")
                    {
                        // flowgrid.CurrentRow.Cells[10].ReadOnly = true;
                        flowgrid.CurrentRow.Cells[10].ReadOnly = false;
                    }
                    else
                    {
                        flowgrid.CurrentRow.Cells[10].ReadOnly = false;
                    }
                    if (allow == "Finished")
                    {
                        int RowCount = flowgrid.RowCount;
                        flowgrid.Rows[RowCount - 1].ReadOnly = true;
                    }
                    if ((Convert.ToString(flowgrid.CurrentRow.Cells[0].Value) != "") && (flowgrid.CurrentRow.Cells[0].Value != null))
                    {
                        flowgrid.CurrentRow.Cells[3].ReadOnly = false;
                        if (flowgrid.CurrentCell.ColumnIndex == 3 && flowgrid.CurrentCell.ColumnIndex == 4)
                        {
                            string final;
                            string Name;
                            string status = Convert.ToString(flowgrid.CurrentRow.Cells[3].Value);
                            if (status == "SemiFinished")
                            {
                                final = txtpartcode.Text + "-" + Convert.ToString(flowgrid.CurrentRow.Cells[0].Value);
                                Name = txtpartname.Text + "-" + Convert.ToString(flowgrid.CurrentRow.Cells[1].Value);
                                flowgrid.CurrentRow.Cells[7].Value = final.ToString();
                                flowgrid.CurrentRow.Cells[8].Value = Name.ToString();
                            }
                            else if (status == "Finished")
                            {
                                final = txtpartcode.Text;
                                Name = txtpartname.Text;
                                flowgrid.CurrentRow.Cells[7].Value = final.ToString();
                                flowgrid.CurrentRow.Cells[8].Value = Name.ToString();
                            }
                        }
                    }
                    else
                    {
                        flowgrid.CurrentRow.Cells[3].ReadOnly = true;
                    }
                    if (Convert.ToString(flowgrid.CurrentRow.Cells[0].Value) == "")
                    {
                        flowgrid.CurrentRow.Cells[2].ReadOnly = true;
                        flowgrid.CurrentRow.Cells[3].ReadOnly = true;
                        flowgrid.CurrentRow.Cells[4].ReadOnly = true;
                        flowgrid.CurrentRow.Cells[11].ReadOnly = true;
                        flowgrid.CurrentRow.Cells[13].ReadOnly = true;
                        flowgrid.CurrentRow.Cells[14].ReadOnly = true;
                        flowgrid.CurrentRow.Cells[15].ReadOnly = true;
                    }
                    else
                    {
                        flowgrid.CurrentRow.Cells[2].ReadOnly = false;
                        flowgrid.CurrentRow.Cells[3].ReadOnly = false;
                        flowgrid.CurrentRow.Cells[4].ReadOnly = false;
                        flowgrid.CurrentRow.Cells[11].ReadOnly = false;
                        flowgrid.CurrentRow.Cells[13].ReadOnly = false;
                        flowgrid.CurrentRow.Cells[14].ReadOnly = false;
                        flowgrid.CurrentRow.Cells[15].ReadOnly = false;
                    }
                }
                //if (flowgrid.RowCount > 1)
                //{
                //    if (flowgrid.CurrentRow.Index > 1)
                //    {
                //        flowgrid.CurrentRow.Cells[31].ReadOnly = true;
                //    }
                //    else
                //    {
                //        flowgrid.CurrentRow.Cells[31].ReadOnly = false;
                //    }
                //}

                BinRequiredQty();
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void flowgrid_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (MdlAuto.BomApprove == 0)
                {
                    int keyCode = (int)Keys.F1;
                    if (e.KeyCode == Keys.Enter)
                    {
                        e.SuppressKeyPress = true;
                        SW.SWGridLastColRowGen(flowgrid, 0, 14);
                    }
                    int ascii = Convert.ToInt16(e.KeyCode);
                    if (ascii != 27)
                    {
                        if ((int)e.KeyCode == keyCode)
                        {
                            if (flowgrid.CurrentCell.ColumnIndex == 0)
                            {
                                if (flowgrid.RowCount > 1)
                                {
                                    if (flowgrid.CurrentCell.RowIndex != 0)
                                    {
                                        int RowCount = flowgrid.CurrentCell.RowIndex;
                                        allow = Convert.ToString(flowgrid.Rows[RowCount - 1].Cells[3].Value);
                                    }
                                }
                                if (allow == "SemiFinished" || allow == "" || allow == null)
                                {
                                    flowgrid.CurrentRow.ReadOnly = false;
                                    Callsearch("OperNo");
                                    FrmView FrmV = new FrmView(this, "Flow");
                                    FrmV.Show(this);
                                }
                            }
                        }
                        if (e.KeyCode == Keys.F2 || e.KeyCode == Keys.F3)
                        {
                            if (e.KeyCode == Keys.F2)
                            {
                                int count = flowgrid.Rows.Count;
                                String OperCode, RetItemCode;
                                OperCode = Convert.ToString(flowgrid.CurrentRow.Cells[0].Value);
                                RetItemCode = Convert.ToString(flowgrid.CurrentRow.Cells[7].Value);
                                SW.STRowDelete(flowgrid);
                                InnerDataDelF2(DtData2, OperCode, RetItemCode);
                                if (flowgrid.Rows.Count < count)
                                {
                                    InnerDataDel(DtData3, OperCode, RetItemCode);
                                }
                            }
                            if (e.KeyCode == Keys.F3)
                            {
                                DataGridViewRow DataGrid = new DataGridViewRow();
                                flowgrid.Rows.Insert(flowgrid.CurrentRow.Index, DataGrid);
                            }
                        }
                        else
                        {
                            if ((allow == "Finished"))
                            {
                                if (flowgrid.CurrentCell.ColumnIndex == 0)
                                {
                                    MessageBox.Show("Process Completed", SW.strCompanyName);
                                    flowgrid.CurrentRow.ReadOnly = true;
                                }
                            }
                        }
                        if (flowgrid.CurrentCell.ColumnIndex == 22)
                        {
                            flowgrid.CurrentRow.ReadOnly = false;
                            Callsearch("WorkCenter");
                            FrmView FrmV = new FrmView(this, "Flow");
                            FrmV.Show(this);
                        }
                        if (flowgrid.CurrentCell.ColumnIndex == 30)
                        {
                            flowgrid.CurrentRow.ReadOnly = false;
                            Callsearch("RHItem");
                            FrmView FrmV = new FrmView(this, "Flow");
                            FrmV.Show(this);
                        }
                    }
                    SW.SWRowHeaderNo(flowgrid);
                }
                if (flowgrid.RowCount > 1)
                {
                    flowgrid.CurrentRow.Cells[31].ReadOnly = true;
                }
                else
                {
                    flowgrid.CurrentRow.Cells[31].ReadOnly = false;
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }


        //private void InnerDataDel(DataTable DT1, String OperCode, String RetItemCode)
        //{
        //    try
        //    {
        //        string VntGrnNo = Convert.ToString(txtpartcode.Text);
        //        int j = 0;
        //        j = DT1.Rows.Count;
        //        if ((j > 0))
        //        {
        //            while ((j > 0))
        //            {
        //                if ((DtData3.Rows[j - 1][0].ToString() == VntGrnNo & (DtData3.Rows[j - 1][1].ToString() == OperCode)) && (DtData3.Rows[j - 1][0].ToString() == VntGrnNo & (DtData3.Rows[j - 1][2].ToString() == RetItemCode)))
        //                {
        //                    DtData3.Rows.Remove(DtData3.Rows[j - 1]);
        //                }
        //                j -= 1;
        //            }
        //        }
        //    }
        //    catch (Exception ex)
        //    {
        //        MessageBox.Show(ex.Message.ToString());
        //    }
        //}




        private void InnerDataDelF2(DataTable DT1, String OperCode, String RetItemCode)
        {
            try
            {
                string VntGrnNo = Convert.ToString(txtpartcode.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData2.Rows[j - 1][0].ToString() == VntGrnNo & (DtData2.Rows[j - 1][1].ToString() == OperCode)) && (DtData2.Rows[j - 1][0].ToString() == VntGrnNo & (DtData2.Rows[j - 1][2].ToString() == RetItemCode)))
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

        //private void InnerDataDelF2Bom(DataTable DT1, String OperCode, String RetItemCode)
        //{
        //    try
        //    {
        //        string VntGrnNo = Convert.ToString(txtpartcode.Text);
        //        int j = 0;
        //        j = DT1.Rows.Count;
        //        if ((j > 0))
        //        {
        //            while ((j > 0))
        //            {
        //                if ((DtData3.Rows[j - 1][0].ToString() == VntGrnNo & (DtData3.Rows[j - 1][1].ToString() == OperCode)) && (DtData3.Rows[j - 1][0].ToString() == VntGrnNo & (DtData3.Rows[j - 1][2].ToString() == RetItemCode)))
        //                {
        //                    DtData3.Rows.Remove(DtData3.Rows[j - 1]);
        //                }
        //                j -= 1;
        //            }
        //        }
        //    }
        //    catch (Exception ex)
        //    {
        //        MessageBox.Show(ex.Message.ToString());
        //    }
        //}

        private void txtpartno_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                Callsearch("PartNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Flow");
                FrmV.Show(this);
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void flowgrid_Enter(object sender, EventArgs e)
        {
            try
            {
                if (MdlAuto.BomApprove == 0)
                {
                    if (flowgrid.RowCount > 1)
                    {
                        LblRowDel.Visible = true;
                    }
                    else
                    {
                        LblRowDel.Visible = false;
                    }
                }
                //if (flowgrid.RowCount > 1)
                //{
                //    if (flowgrid.CurrentRow.Index > 1)
                //    {
                //        flowgrid.CurrentRow.Cells[31].ReadOnly = true;
                //    }
                //    else
                //    {
                //        flowgrid.CurrentRow.Cells[31].ReadOnly = false;
                //    }
                //}
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void flowgrid_Leave(object sender, EventArgs e)
        {
            try
            {
                if (MdlAuto.BomApprove == 0)
                {
                    if (flowgrid.RowCount > 1)
                    {
                        LblRowDel.Visible = true;
                    }

                    else
                    {
                        LblRowDel.Visible = false;
                    }
                }
                if (flowgrid.RowCount > 1)
                {
                    if (flowgrid.CurrentRow.Index > 1)
                    {
                        flowgrid.CurrentRow.Cells[31].ReadOnly = true;
                    }
                    else
                    {
                        flowgrid.CurrentRow.Cells[31].ReadOnly = false;
                    }
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void txtpartno_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(lbls1, LblHelp, 0);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void txtpartno_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHelp.Visible = false;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void flowgridinner_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(flowgridinner, 0, 13);
                }
                if (e.KeyCode == Keys.F1)
                {
                    if (flowgridinner.CurrentCell.ColumnIndex == 1)
                    {
                        Callsearch("Character");
                        FrmView FrmV = new FrmView(this, "Flow");
                        FrmV.Show(this);
                    }
                    else if (flowgridinner.CurrentCell.ColumnIndex == 8)
                    {
                        Callsearch("MethodCheck");
                        FrmView FrmV = new FrmView(this, "Flow");
                        FrmV.Show(this);
                    }
                }
                else if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    flowgridinner.Rows.Insert(flowgridinner.CurrentRow.Index, DataGrid);
                }
                if (e.KeyCode == Keys.F2)
                {
                    SW.STRowDelete(flowgridinner);
                    InnerDataDelF2(DtData2, Convert.ToString(flowgrid.CurrentRow.Cells[0].Value), Convert.ToString(flowgrid.CurrentRow.Cells[7].Value));
                }
                SW.SWRowHeaderNo(flowgridinner);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void txtpartno_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("PartNo");
                FrmView FrmV = new FrmView(this, "Flow");
                FrmV.Show(this);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }
        public void BinRequiredQty()
        {

            Boolean Chk = Convert.ToBoolean(flowgrid.CurrentRow.Cells[25].Value);

            if (Chk == true)
            {

                flowgrid.CurrentRow.Cells[26].ReadOnly = false;

            }
            else if (Chk == false)
            {
                flowgrid.CurrentRow.Cells[26].ReadOnly = true;
            }
            //else
            //{
            //  //  flowgrid.CurrentRow.Cells[25].ReadOnly = true;

            //}


        }

        private void flowgrid_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (MdlAuto.BomApprove == 0)
                {
                    if (Convert.ToString(flowgrid.CurrentRow.Cells[20].Value) != "")
                    {
                        int DHours, Dminute, DSeconds, GHours, Gminute, GSeconds = 0;
                        int Hours = 0, Minutes = 0, Seconds = 0, Hours1 = 0;
                        string GH, GM, GS;


                        //GH = Convert.ToString(flowgrid.CurrentRow.Cells[20].Value);
                        //GM = Convert.ToString(flowgrid.CurrentRow.Cells[20].Value);
                        //GS = Convert.ToString(flowgrid.CurrentRow.Cells[20].Value);
                        //if (GH == "")
                        //{
                        //    GH = "00";
                        //}
                        //if (GM == "")
                        //{
                        //    GM = "00:00";
                        //}
                        //if (GS == "")
                        //{
                        //    GS = "00:00:00";
                        //}
                        DHours = Convert.ToInt32(Convert.ToDateTime(flowgrid.CurrentRow.Cells[20].Value).Hour);
                        //Dminute = Convert.ToInt32(Convert.ToDateTime(Convert.ToString(flowgrid.CurrentRow.Cells[20].Value)).Minute);
                        //DSeconds = Convert.ToInt32(Convert.ToDateTime(Convert.ToString(flowgrid.CurrentRow.Cells[20].Value)).Second);

                        //Hours = (DHours * 3600);
                        //Minutes = (Dminute * 60);
                        //Seconds = (DSeconds);

                        // Hours1 = Hours + Minutes + Seconds;
                        if (DHours > 0)
                        {
                            int NCPH;
                            NCPH = 3600 / DHours;
                            flowgrid.CurrentRow.Cells[21].Value = NCPH.ToString();
                        }

                        //if (Dminute > 0)
                        //{
                        //    Minutes = (DHours * 60) + Dminute;                                   
                        //    if (Minutes > 0)
                        //    {
                        //        int NCPH;
                        //        NCPH = 60 / Minutes;
                        //        flowgrid.CurrentRow.Cells[21].Value = NCPH.ToString();
                        //    }
                        //}
                        //else
                        //{
                        //    Seconds = (DHours * 3600) + DSeconds;
                        //    if (Seconds > 0)
                        //    {
                        //        int NCPH;
                        //        NCPH = 60 / Seconds;
                        //        flowgrid.CurrentRow.Cells[21].Value = NCPH.ToString();
                        //    }
                        //}



                    }
                    if (flowgrid.CurrentCell.ColumnIndex == 0)
                    {
                        LblHelp1.Visible = false;
                    }
                    LblRowIns.Visible = false;
                    if (flowgrid.RowCount > 1)
                    {
                        LblRowDel.Visible = true;
                    }
                    else
                    {
                        LblRowDel.Visible = false;
                    }
                    if (allow == "Finished")
                    {
                        int RowCount = flowgrid.RowCount;
                        flowgrid.Rows[RowCount - 1].ReadOnly = true;
                    }
                    if ((Convert.ToString(flowgrid.CurrentRow.Cells[0].Value) != "") && (flowgrid.CurrentRow.Cells[0].Value != null))
                    {
                        flowgrid.CurrentRow.Cells[3].ReadOnly = false;
                        if (flowgrid.CurrentCell.ColumnIndex == 2 && flowgrid.CurrentCell.ColumnIndex == 3)
                        {
                            string final;
                            string Name;
                            string status = Convert.ToString(flowgrid.CurrentRow.Cells[3].Value);

                            if (status == "SemiFinished")
                            {
                                final = txtpartcode.Text + "-" + Convert.ToString(flowgrid.CurrentRow.Cells[0].Value);
                                Name = txtpartname.Text + "-" + Convert.ToString(flowgrid.CurrentRow.Cells[1].Value);
                                flowgrid.CurrentRow.Cells[7].Value = final.ToString();
                                flowgrid.CurrentRow.Cells[8].Value = Name.ToString();

                            }
                            else if (status == "Finished")
                            {
                                final = txtpartcode.Text;
                                Name = txtpartname.Text;
                                flowgrid.CurrentRow.Cells[7].Value = final.ToString();
                                flowgrid.CurrentRow.Cells[8].Value = Name.ToString();
                            }
                        }
                        if (Convert.ToDouble(flowgrid.CurrentRow.Cells[28].Value) < 1)
                        {
                            flowgrid.CurrentRow.Cells[28].Value = 1.0000;
                        }
                    }
                    else
                    {
                        flowgrid.CurrentRow.Cells[3].ReadOnly = true;
                    }
                }
                BinRequiredQty();

            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void flowgrid_CellValidated(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (MdlAuto.BomApprove == 0)
                {
                    if (flowgrid.Rows.Count > 1)
                    {
                        int r = flowgrid.RowCount;
                        allow = Convert.ToString(flowgrid.Rows[r - 2].Cells[3].Value);
                    }
                    if ((Convert.ToString(flowgrid.CurrentRow.Cells[0].Value) != "") && (flowgrid.CurrentRow.Cells[0].Value != null))
                    {
                        flowgrid.CurrentRow.Cells[3].ReadOnly = false;
                        string status = Convert.ToString(flowgrid.CurrentRow.Cells[3].Value);
                        string final;
                        string Name;
                        string a;

                        if (status == "SemiFinished")
                        {
                            final = txtpartcode.Text + "-" + Convert.ToString(flowgrid.CurrentRow.Cells[0].Value);
                            Name = txtpartname.Text + "-" + Convert.ToString(flowgrid.CurrentRow.Cells[1].Value);
                            flowgrid.CurrentRow.Cells[7].Value = final.ToString();
                            flowgrid.CurrentRow.Cells[8].Value = Name.ToString();
                        }
                        else if (status == "Finished")
                        {
                            final = txtpartcode.Text;
                            Name = txtpartname.Text;
                            a = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", txtpartcode.Text);
                            flowgrid.CurrentRow.Cells[7].Value = final.ToString();
                            flowgrid.CurrentRow.Cells[8].Value = Name.ToString();
                            flowgrid.CurrentRow.Cells[29].Value = a.ToString();


                        }
                    }
                    else
                    {
                        flowgrid.CurrentRow.Cells[3].ReadOnly = true;
                    }
                }


            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void flowgrid_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (MdlAuto.BomApprove == 0)
                {
                    if (flowgrid.RowCount > 1)
                    {
                        if (flowgrid.CurrentCell.RowIndex != 0)
                        {
                            int RowCount = flowgrid.CurrentCell.RowIndex;
                            allow = Convert.ToString(flowgrid.Rows[RowCount - 1].Cells[3].Value);
                        }
                    }
                    if (allow == "SemiFinished" || allow == "" || allow == null)
                    {
                        if (flowgrid.CurrentCell.ColumnIndex == 0)
                        {
                            flowgrid.CurrentRow.ReadOnly = false;
                            Callsearch("OperNo");
                            FrmView FrmV = new FrmView(this, "Flow");
                            FrmV.Show(this);
                        }
                    }
                    else
                    {
                        if ((allow == "Finished"))
                        {
                            if (flowgrid.CurrentCell.ColumnIndex == 0)
                            {
                                MessageBox.Show("Process Completed", SW.strCompanyName);
                                flowgrid.CurrentRow.ReadOnly = true;
                            }
                        }
                    }
                    if (flowgrid.CurrentCell.ColumnIndex == 22)
                    {

                        //flowgrid.CurrentRow.ReadOnly = false;
                        //Callsearch("WorkCenter");
                        //FrmView FrmV = new FrmView(this, "Flow");
                        //FrmV.Show(this);


                        int rowIndex = flowgrid.CurrentCell.RowIndex;

                        string value = Convert.ToString(flowgrid.Rows[rowIndex].Cells[16].Value);

                        if (value=="")
                        {
                            MessageBox.Show("Please Select The Location");
                            return;
                        }
                        else
                        {
                        if (value != "SubContractor")
                        {
                            flowgrid.CurrentRow.ReadOnly = false;
                            Callsearch("WorkCenter");

                            FrmView FrmV = new FrmView(this, "Flow");
                            FrmV.Show(this);
                        }
                        else
                        {
                            flowgrid.CurrentRow.ReadOnly = true;
                        }
                        }
                       
                    }
                    if (flowgrid.CurrentCell.ColumnIndex == 30)
                    {
                        flowgrid.CurrentRow.ReadOnly = false;
                        Callsearch("RHItem");
                        FrmView FrmV = new FrmView(this, "Flow");
                        FrmV.Show(this);
                    }
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void GrdAssemblies_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdAssemblies.CurrentCell.ColumnIndex == 0)
                {
                    Callsearch("BOM");
                    FrmView FrmV = new FrmView(this, "Flow");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }


        private void SubAssembly_Val()
        {
            if (GrdAssemblies.CurrentCell.ColumnIndex > 0)
            {
                String Qty = "";
                double quantity = 0.0;
                for (int i = 0; i < GrdAssemblies.Rows.Count - 1; i++)
                {
                    string materialcode = Convert.ToString(GrdAssemblies.Rows[i].Cells[2].Value);
                    Qty = SW.SWGet_NameTwo("Quantity", "viwflowprocesssub", "MaterialCode", materialcode, "ItemCode", txtpartcode.Text);
                    //if (Qty == "")
                    //{
                    //    return;
                    //}
                    if (Qty != "")
                    {
                        quantity = Convert.ToDouble(Qty);

                        //else quantity = 0.0;
                        if (quantity < Convert.ToDouble(GrdAssemblies.Rows[i].Cells[4].Value))
                        {
                            GrdAssemblies.Rows[i].Cells[4].Value = "0.000000";
                            MessageBox.Show("Available Quantity is :" + quantity + "  ");
                            GrdAssemblies.Rows[i].Cells[4].Selected = true;
                            return;
                        }
                    }

                }
            }
        }

        private void GrdAssemblies_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdAssemblies.CurrentCell.ColumnIndex == 0)
                {
                    LblHelp2.Visible = true;
                }
                LblRowIns2.Visible = true;
                if (flowgrid.RowCount > 1)
                {
                    LblRowDel2.Visible = true;
                }
                else
                {
                    LblRowDel2.Visible = false;
                }
                if (flowgrid.RowCount > 1)
                {
                }
                SubAssembly_Val();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdAssemblies_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdAssemblies.CurrentCell.ColumnIndex == 0)
                {
                    LblHelp2.Visible = false;
                }
                LblRowIns2.Visible = false;
                if (flowgrid.RowCount > 1)
                {
                    LblRowDel2.Visible = true;
                }
                else
                {
                    LblRowDel2.Visible = false;
                }
                SubAssembly_Val();

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdAssemblies_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdAssemblies, 0, 13);
                }
                if ((int)e.KeyCode == keyCode)
                {
                    if (GrdAssemblies.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("BOM");
                        FrmView FrmV = new FrmView(this, "Flow");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }

                if ((int)e.KeyCode == (int)Keys.F2)
                {
                    SW.STRowDelete(GrdAssemblies);
                    InnerDataDelF2Bom(DtData3, Convert.ToString(flowgrid.CurrentRow.Cells[0].Value), Convert.ToString(flowgrid.CurrentRow.Cells[7].Value));
                }
                SW.SWRowHeaderNo(GrdAssemblies);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnAssemOk_Click(object sender, EventArgs e)
        {
            try
            {

                //SubAssembly_Val();
                DataTable_Read2();
                flowgrid.Visible = true;
                GrdAssemblies.Visible = false;
                InnerPanel2.Visible = false;
                MainVisibleStatus("Enable");
                ChkRev.Visible = false;
                LblRevNo.Visible = false;
                LblRevDate.Visible = false;
                lblRevReason.Visible = false;
                LblEffDate.Visible = false;
                txtCustRev.Visible = false;
                txtRevDt.Visible = false;
                txtRevisionReason.Visible = false;
                TxtEffDate.Visible = false;
                DTP1.Visible = false;
                DTP2.Visible = false;
                LblS5.Visible = false;
                LblS6.Visible = false;
                if (StrAction == "Update")
                {
                    ChkRev.Visible = true;
                    if (ChkRev.Checked == true)
                    {
                        LblRevNo.Visible = true;
                        LblRevDate.Visible = true;
                        lblRevReason.Visible = true;
                        LblEffDate.Visible = true;
                        txtCustRev.Visible = true;
                        txtRevDt.Visible = true;
                        txtRevisionReason.Visible = true;
                        TxtEffDate.Visible = true;
                        DTP1.Visible = true;
                        DTP2.Visible = true;
                        LblS5.Visible = true;
                        LblS6.Visible = true;
                    }
                    else
                    {
                        LblRevNo.Visible = false;
                        LblRevDate.Visible = false;
                        lblRevReason.Visible = false;
                        LblEffDate.Visible = false;
                        txtCustRev.Visible = false;
                        txtRevDt.Visible = false;
                        txtRevisionReason.Visible = false;
                        TxtEffDate.Visible = false;
                        DTP1.Visible = false;
                        DTP2.Visible = false;
                        LblS5.Visible = false;
                        LblS6.Visible = false;
                    }

                }


                groupBox1.Visible = true;
                groupBox2.Visible = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void BtnAssemCancle_Click(object sender, EventArgs e)
        {
            try
            {
                InnerPanel2.Visible = false;
                MainVisibleStatus("Enable");
                GrdAssemblies.Rows.Clear();
                ChkRev.Visible = false;
                LblRevNo.Visible = false;
                LblRevDate.Visible = false;
                lblRevReason.Visible = false;
                LblEffDate.Visible = false;
                txtCustRev.Visible = false;
                txtRevDt.Visible = false;
                txtRevisionReason.Visible = false;
                TxtEffDate.Visible = false;
                DTP1.Visible = false;
                DTP2.Visible = false;
                LblS5.Visible = false;
                LblS6.Visible = false;
                if (StrAction == "Update")
                {
                    ChkRev.Visible = true;
                    if (ChkRev.Checked == true)
                    {
                        LblRevNo.Visible = true;
                        LblRevDate.Visible = true;
                        lblRevReason.Visible = true;
                        LblEffDate.Visible = true;
                        txtCustRev.Visible = true;
                        txtRevDt.Visible = true;
                        txtRevisionReason.Visible = true;
                        TxtEffDate.Visible = true;
                        DTP1.Visible = true;
                        DTP2.Visible = true;
                        LblS5.Visible = true;
                        LblS6.Visible = true;
                    }
                    else
                    {
                        LblRevNo.Visible = false;
                        LblRevDate.Visible = false;
                        lblRevReason.Visible = false;
                        LblEffDate.Visible = false;
                        txtCustRev.Visible = false;
                        txtRevDt.Visible = false;
                        txtRevisionReason.Visible = false;
                        TxtEffDate.Visible = false;
                        DTP1.Visible = false;
                        DTP2.Visible = false;
                        LblS5.Visible = false;
                        LblS6.Visible = false;
                    }
                }

                groupBox1.Visible = true;
                groupBox2.Visible = true;

            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        //public void DataTable_Read2()
        //{
        //    try
        //    {
        //        InnerDataDelBom(DtData3);
        //        for (int i = 0; i < GrdAssemblies.RowCount - 1; i++)
        //        {
        //            DRow3 = DtData3.NewRow();
        //            DRow3["ItemCode"] = txtpartcode.Text;
        //            DRow3["OpCode"] = Convert.ToString(flowgrid.CurrentRow.Cells[0].Value);
        //            DRow3["RetItemCode"] = TxtInn2RetItemCode.Text;
        //            DRow3["RetItemName"] = TxtInn2RetItemName.Text;
        //            DRow3["GroupCode"] = Convert.ToString(GrdAssemblies.Rows[i].Cells[0].Value);
        //             DRow3["GroupName"] = Convert.ToString(GrdAssemblies.Rows[i].Cells[1].Value);
        //            DRow3["MaterialCode"] = Convert.ToString(GrdAssemblies.Rows[i].Cells[2].Value);
        //              DRow3["MaterialName"] = Convert.ToString(GrdAssemblies.Rows[i].Cells[3].Value);
        //            DRow3["Quantity"] = Convert.ToDecimal(GrdAssemblies.Rows[i].Cells[4].Value);
        //            DRow3["SINO"] = Convert.ToInt16(i + 1);
        //            DRow3["RowNo"] = Convert.ToInt16(flowgrid.CurrentRow.Index) + 1;
        //            DtData3.Rows.Add(DRow3);
        //            DtAllocate3 = DtData3;
        //        }
        //        if (DtData3.Rows.Count > 0)
        //        {
        //            SW.SWExecuteQuery("truncate table Tbl_SubassemblyTmp");
        //            for (int i = 0; i < DtData3.Rows.Count; i++)
        //            {
        //                SW.SWExecuteQuery("insert into Tbl_SubassemblyTmp(ItemCode,OpCode,RetItemCode,RetItemName,GroupCode,MaterialCode,Quantity,SINO,RowNo)values('" + DtData3.Rows[i]["ItemCode"].ToString() + "','" + DtData3.Rows[i]["OpCode"].ToString() + "','" + DtData3.Rows[i]["RetItemCode"].ToString() + "','" + DtData3.Rows[i]["RetItemName"].ToString() + "','" + DtData3.Rows[i]["GroupCode"].ToString() + "','" + DtData3.Rows[i]["MaterialCode"].ToString() + "','" + DtData3.Rows[i]["Quantity"].ToString() + "','" + DtData3.Rows[i]["SINO"].ToString() + "','" + DtData3.Rows[i]["RowNo"].ToString() + "' )");
        //            }
        //        }
        //        if (DtData3.Rows.Count == 0)
        //        {
        //            SW.SWExecuteQuery("truncate table Tbl_SubassemblyTmp");
        //        }
        //        GrdAssemblies.Rows.Clear();

        //    }
        //    catch (Exception ex)
        //    {
        //        MessageBox.Show(ex.Message.ToString());
        //    }
        //}
        public void DataTable_Read2()
        {
            try
            {
                ////// Step 1: Clear existing subassembly data (before new insert)
                ////InnerDataDelBom(DtData3);

                ////// Step 2: Check if grid has Excel Data
                ////if (GrdAssemblies.DataSource != null && GrdAssemblies.DataSource is DataTable)
                ////{
                ////    DataTable excelData = (DataTable)GrdAssemblies.DataSource;
                ////    DtData3 = excelData.Copy(); // Excel data loaded
                ////}
                ////else
                ////{
                ////    // Step 3: Manual entry (old logic)
                ////    for (int i = 0; i < GrdAssemblies.RowCount - 1; i++)
                ////    {
                ////        DataRow DRow3 = DtData3.NewRow();
                ////        DRow3["ItemCode"] = txtpartcode.Text;
                ////        DRow3["OpCode"] = Convert.ToString(flowgrid.CurrentRow.Cells[0].Value);
                ////        DRow3["RetItemCode"] = TxtInn2RetItemCode.Text;
                ////        DRow3["RetItemName"] = TxtInn2RetItemName.Text;
                ////        DRow3["GroupCode"] = Convert.ToString(GrdAssemblies.Rows[i].Cells[0].Value);
                ////        DRow3["MaterialCode"] = Convert.ToString(GrdAssemblies.Rows[i].Cells[2].Value);
                ////        DRow3["Quantity"] = Convert.ToDecimal(GrdAssemblies.Rows[i].Cells[4].Value);
                ////        DRow3["SINO"] = Convert.ToInt16(i + 1);
                ////        DRow3["RowNo"] = Convert.ToInt16(flowgrid.CurrentRow.Index) + 1;
                ////        DtData3.Rows.Add(DRow3);
                ////        DtAllocate3 = DtData3;
                ////    }
                ////}

                ////// Step 4: Insert into Tbl_SubassemblyTmp
                ////SW.SWExecuteQuery("TRUNCATE TABLE Tbl_SubassemblyTmp");
                ////if (DtData3 != null && DtData3.Rows.Count > 0)
                ////{
                ////    ////for (int i = 0; i < DtData3.Rows.Count; i++)
                ////    ////{
                ////    ////    SW.SWExecuteQuery(
                ////    ////        "INSERT INTO Tbl_SubassemblyTmp(ItemCode,OpCode,RetItemCode,RetItemName,GroupCode,MaterialCode,Quantity,SINO,RowNo)" +
                ////    ////        " VALUES('" + DtData3.Rows[i]["Item Code"].ToString() + "','" +
                ////    ////                      DtData3.Rows[i]["Operation Code"].ToString() + "','" +
                ////    ////                      DtData3.Rows[i]["RetItemCode"].ToString() + "','" +
                ////    ////                      DtData3.Rows[i]["RetItemName"].ToString() + "','" +
                ////    ////                      DtData3.Rows[i]["Group Code"].ToString() + "','" +
                ////    ////                      DtData3.Rows[i]["Material Code"].ToString() + "','" +
                ////    ////                      DtData3.Rows[i]["Quantity"].ToString() + "','" +
                ////    ////                      DtData3.Rows[i]["SINO"].ToString() + "','" +
                ////    ////                      DtData3.Rows[i]["RowNo"].ToString() + "')");
                ////    //// }
                ////    //for (int i = 0; i < DtData3.Rows.Count; i++)
                ////    //{
                ////    //    // 🟩 Read Excel columns safely
                ////    //    string itemCode = DtData3.Rows[i]["ItemCode"].ToString().Trim();
                ////    //    string opCode = DtData3.Rows[i]["OperationCode"].ToString().Trim();
                ////    //    string status = Convert.ToString(flowgrid.Rows[j].Cells[3].Value).Trim();
                ////    //    string retItemName = "";
                ////    //    string retItemCode = "";
                ////    //    if (status == "SemiFinished")
                ////    //    {
                ////    //        // 🔹 Auto-generate RetItemCode
                ////    //         retItemCode = itemCode + "-" + opCode;

                ////    //        // 🔹 Find matching RetItemName from flowgrid

                ////    //        for (int j = 0; j < flowgrid.Rows.Count; j++)
                ////    //        {
                ////    //            // Skip empty rows
                ////    //            if (flowgrid.Rows[j].IsNewRow) continue;

                ////    //            string gridRetItemCode = Convert.ToString(flowgrid.Rows[j].Cells[7].Value).Trim();
                ////    //            if (gridRetItemCode == retItemCode)
                ////    //            {
                ////    //                retItemName = Convert.ToString(flowgrid.Rows[j].Cells[8].Value).Trim();
                ////    //                break;
                ////    //            }
                ////    //        }
                ////    //    }
                ////    //    else 
                ////    //    {
                ////    //        retItemCode =txtpartcode.text;
                ////    //        retItemName = txtpartname.Text;
                ////    //    }

                ////    //    //// 🔹 Fallback if not found
                ////    //    //if (string.IsNullOrEmpty(retItemName))
                ////    //    //    retItemName = TxtInn2RetItemName.Text.Trim();

                ////    //    // 🟦 Other Excel columns
                ////    //    string groupCode = DtData3.Rows[i]["GroupCode"].ToString().Trim();
                ////    //    string materialCode = DtData3.Rows[i]["MaterialCode"].ToString().Trim();
                ////    //    string qty = DtData3.Rows[i]["Quantity"].ToString().Trim();
                ////    //    string sino = DtData3.Rows[i]["SINO"].ToString().Trim();
                ////    //    string rowNo = DtData3.Rows[i]["RowNo"].ToString().Trim();

                ////    //    // 🟧 Prevent SQL errors from single quotes
                ////    //    retItemName = retItemName.Replace("'", "''");
                ////    //    groupCode = groupCode.Replace("'", "''");
                ////    //    materialCode = materialCode.Replace("'", "''");

                ////    //    // 🟩 Insert into table
                ////    //    string sql = "INSERT INTO Tbl_SubassemblyTmp " +
                ////    //                 "(ItemCode, OpCode, RetItemCode, RetItemName, GroupCode, MaterialCode, Quantity, SINO, RowNo) " +
                ////    //                 "VALUES ('" + itemCode + "','" + opCode + "','" + retItemCode + "','" + retItemName + "','" +
                ////    //                 groupCode + "','" + materialCode + "','" + qty + "','" + sino + "','" + rowNo + "')";

                ////    //    SW.SWExecuteQuery(sql);
                ////    //}
                ////    for (int i = 0; i < DtData3.Rows.Count; i++)
                ////    {
                ////        // 🟩 Read Excel columns safely
                ////        string itemCode = DtData3.Rows[i]["ItemCode"].ToString().Trim();
                ////        string opCode = DtData3.Rows[i]["OpCode"].ToString().Trim();

                ////        string retItemName = "";
                ////        string retItemCode = "";

                ////        // 🔹 Loop through flowgrid to determine SemiFinished / Finished
                ////        for (int j = 0; j < flowgrid.Rows.Count; j++)
                ////        {
                ////            if (flowgrid.Rows[j].IsNewRow) continue;

                ////            string status = Convert.ToString(flowgrid.Rows[j].Cells[3].Value).Trim();
                ////            string gridRetItemCode = Convert.ToString(flowgrid.Rows[j].Cells[7].Value).Trim();

                ////            if (status == "SemiFinished")
                ////            {
                ////                retItemCode = itemCode + "-" + opCode;

                ////                if (gridRetItemCode == retItemCode)
                ////                {
                ////                    retItemName = Convert.ToString(flowgrid.Rows[j].Cells[8].Value).Trim();
                ////                    break;
                ////                }
                ////            }
                ////            else if (status == "Finished")
                ////            {
                ////                retItemCode = txtpartcode.Text.Trim();
                ////                retItemName = txtpartname.Text.Trim();
                ////                break;
                ////            }
                ////        }

                ////        // 🔹 Fallback if not found
                ////        if (string.IsNullOrEmpty(retItemName))
                ////            retItemName = TxtInn2RetItemName.Text.Trim();

                ////        // 🟦 Other Excel columns
                ////        string groupCode = DtData3.Rows[i]["GroupCode"].ToString().Trim();
                ////        string materialCode = DtData3.Rows[i]["MaterialCode"].ToString().Trim();
                ////        string qty = DtData3.Rows[i]["Quantity"].ToString().Trim();
                ////        string sino = DtData3.Rows[i]["SINO"].ToString().Trim();
                ////        string rowNo = DtData3.Rows[i]["RowNo"].ToString().Trim();

                ////        // 🟧 Prevent SQL errors from single quotes
                ////        retItemName = retItemName.Replace("'", "''");
                ////        groupCode = groupCode.Replace("'", "''");
                ////        materialCode = materialCode.Replace("'", "''");

                ////        // 🟩 Insert into table
                ////        string sql = "INSERT INTO Tbl_SubassemblyTmp " +
                ////                     "(ItemCode, OpCode, RetItemCode, RetItemName, GroupCode, MaterialCode, Quantity, SINO, RowNo) " +
                ////                     "VALUES ('" + itemCode + "','" + opCode + "','" + retItemCode + "','" + retItemName + "','" +
                ////                     groupCode + "','" + materialCode + "','" + qty + "','" + sino + "','" + rowNo + "')";

                ////        SW.SWExecuteQuery(sql);
                ////    }


                ////}
                //// 🟩 Step 1: Check selection
                //if (flowgrid.CurrentRow == null) return;

                //// 🟦 Use DIFFERENT variable name ✅
                //int rowIndex = flowgrid.CurrentRow.Index;

                //// 🟦 Get Main Grid row
                //DataGridViewRow fgRow = flowgrid.Rows[rowIndex];

                //if (fgRow.IsNewRow) return;

                //// 🟩 Main Grid values
                //string itemCode = txtpartcode.Text.Trim();
                //string opCode = Convert.ToString(fgRow.Cells[0].Value).Trim();
                //string status = Convert.ToString(fgRow.Cells[3].Value).Trim();
                //string rowNo = (rowIndex + 1).ToString();

                //// 🟩 Delete only this OpCode
                //string delSql = "DELETE FROM Tbl_SubassemblyTmp WHERE OpCode = '" + opCode + "'";
                //SW.SWExecuteQuery(delSql);

                //// 🟩 LOOP INNER GRID
                //for (int j = 0; j < GrdAssemblies.Rows.Count; j++)
                //{
                //    DataGridViewRow gRow = GrdAssemblies.Rows[j];

                //    if (gRow.IsNewRow) continue;

                //    string groupCode = Convert.ToString(gRow.Cells[0].Value).Trim();
                //    string materialCode = Convert.ToString(gRow.Cells[2].Value).Trim();
                //    string qty = Convert.ToString(gRow.Cells[4].Value).Trim();

                //    if (string.IsNullOrEmpty(qty)) qty = "0";

                //    string sino = (j + 1).ToString();

                //    // Ret logic
                //    string retItemCode = itemCode + "-" + opCode;
                //    string retItemName = TxtInn2RetItemName.Text.Trim();

                //    if (status == "SemiFinished")
                //    {
                //        string gridRetItemCode = Convert.ToString(fgRow.Cells[7].Value).Trim();

                //        if (gridRetItemCode == retItemCode)
                //        {
                //            retItemName = Convert.ToString(fgRow.Cells[8].Value).Trim();
                //        }
                //    }
                //    else if (status == "Finished")
                //    {
                //        retItemCode = txtpartcode.Text.Trim();
                //        retItemName = txtpartname.Text.Trim();
                //    }

                //    // Escape
                //    retItemName = retItemName.Replace("'", "''");
                //    groupCode = groupCode.Replace("'", "''");
                //    materialCode = materialCode.Replace("'", "''");

                //    // Insert
                //    string sql = "INSERT INTO Tbl_SubassemblyTmp " +
                //                 "(ItemCode, OpCode, RetItemCode, RetItemName, GroupCode, MaterialCode, Quantity, SINO, RowNo) " +
                //                 "VALUES ('" + itemCode + "','" + opCode + "','" + retItemCode + "','" + retItemName + "','" +
                //                 groupCode + "','" + materialCode + "','" + qty + "','" + sino + "','" + rowNo + "')";

                //    SW.SWExecuteQuery(sql);
                //}

                //// 🟩 Step 0: Prepare DataTable (only once)
                //if (DtAllocate3 == null || DtAllocate3.Columns.Count == 0)
                //{
                //    DtAllocate3 = new DataTable();
                //    DtAllocate3.Columns.Add("ItemCode");
                //    DtAllocate3.Columns.Add("OpCode");
                //    DtAllocate3.Columns.Add("RetItemCode");
                //    DtAllocate3.Columns.Add("RetItemName");
                //    DtAllocate3.Columns.Add("GroupCode");
                //    DtAllocate3.Columns.Add("MaterialCode");
                //    DtAllocate3.Columns.Add("Quantity", typeof(decimal));
                //    DtAllocate3.Columns.Add("SINO", typeof(int));    // Int32
                //    DtAllocate3.Columns.Add("RowNo", typeof(int));   // Int32
                //}

                //// ✅ FIX 1: Don't Clear here — only clear if you intend to fully reset
                //// DtAllocate3.Rows.Clear();  // <-- REMOVE or move this to a deliberate reset button

                //if (flowgrid.CurrentRow == null) return;

                //int rowIndex = flowgrid.CurrentRow.Index;
                //DataGridViewRow fgRow = flowgrid.Rows[rowIndex];

                //if (fgRow.IsNewRow) return;

                //string itemCode = txtpartcode.Text.Trim();
                //string opCode = Convert.ToString(fgRow.Cells[0].Value).Trim();
                //string status = Convert.ToString(fgRow.Cells[3].Value).Trim();
                //int rowNo = rowIndex + 1;

                //string delSql = "DELETE FROM Tbl_SubassemblyTmp WHERE OpCode = '" + opCode + "'";
                //SW.SWExecuteQuery(delSql);

                //// ✅ FIX 2: Remove old rows for this OpCode only (instead of clearing all)
                //var oldRows = DtAllocate3.Select("OpCode = '" + opCode + "'");
                //foreach (var old in oldRows)
                //    DtAllocate3.Rows.Remove(old);

                //for (int j = 0; j < GrdAssemblies.Rows.Count; j++)
                //{
                //    DataGridViewRow gRow = GrdAssemblies.Rows[j];
                //    if (gRow.IsNewRow) continue;

                //    string groupCode = Convert.ToString(gRow.Cells[0].Value).Trim();
                //    string materialCode = Convert.ToString(gRow.Cells[2].Value).Trim();
                //    string qtyStr = Convert.ToString(gRow.Cells[4].Value).Trim();

                //    // ✅ FIX 3: Safe decimal parse
                //    decimal qty = 0;
                //    decimal.TryParse(qtyStr, out qty);

                //    int sino = j + 1;

                //    string retItemCode = itemCode + "-" + opCode;
                //    string retItemName = TxtInn2RetItemName.Text.Trim();

                //    if (status == "SemiFinished")
                //    {
                //        string gridRetItemCode = Convert.ToString(fgRow.Cells[7].Value).Trim();
                //        if (gridRetItemCode == retItemCode)
                //            retItemName = Convert.ToString(fgRow.Cells[8].Value).Trim();
                //    }
                //    else if (status == "Finished")
                //    {
                //        retItemCode = txtpartcode.Text.Trim();
                //        retItemName = txtpartname.Text.Trim();
                //    }

                //    string dbRetItemName = retItemName.Replace("'", "''");
                //    string dbGroupCode = groupCode.Replace("'", "''");
                //    string dbMaterialCode = materialCode.Replace("'", "''");

                //    string sql = "INSERT INTO Tbl_SubassemblyTmp " +
                //                 "(ItemCode, OpCode, RetItemCode, RetItemName, GroupCode, MaterialCode, Quantity, SINO, RowNo) " +
                //                 "VALUES ('" + itemCode + "','" + opCode + "','" + retItemCode + "','" + dbRetItemName + "','" +
                //                 dbGroupCode + "','" + dbMaterialCode + "','" + qty + "','" + sino + "','" + rowNo + "')";
                //    SW.SWExecuteQuery(sql);

                //    // ✅ FIX 4: Use correct types — int not Int16
                //    DataRow dr = DtAllocate3.NewRow();
                //    dr["ItemCode"] = itemCode;
                //    dr["OpCode"] = opCode;
                //    dr["RetItemCode"] = retItemCode;
                //    dr["RetItemName"] = retItemName;
                //    dr["GroupCode"] = groupCode;
                //    dr["MaterialCode"] = materialCode;
                //    dr["Quantity"] = qty;
                //    dr["SINO"] = sino;        // already int
                //    dr["RowNo"] = rowNo;      // already int
                //    DtAllocate3.Rows.Add(dr);
                //}
                // 🟩 Step 0: Prepare DataTable (only once)
                if (DtAllocate3 == null || DtAllocate3.Columns.Count == 0)
                {
                    DtAllocate3 = new DataTable();
                    DtAllocate3.Columns.Add("ItemCode");
                    DtAllocate3.Columns.Add("OpCode");
                    DtAllocate3.Columns.Add("RetItemCode");
                    DtAllocate3.Columns.Add("RetItemName");
                    DtAllocate3.Columns.Add("GroupCode");
                    DtAllocate3.Columns.Add("MaterialCode");
                    DtAllocate3.Columns.Add("Quantity", typeof(decimal));
                    DtAllocate3.Columns.Add("SINO", typeof(int));
                    DtAllocate3.Columns.Add("RowNo", typeof(int));

                    // ✅ Merge DtData3 existing saved rows into DtAllocate3 on first load
                    if (DtData3 != null && DtData3.Rows.Count > 0)
                    {
                        foreach (DataRow savedRow in DtData3.Rows)
                        {
                            DataRow dr = DtAllocate3.NewRow();
                            dr["ItemCode"] = savedRow["ItemCode"];
                            dr["OpCode"] = savedRow["OpCode"];
                            dr["RetItemCode"] = savedRow["RetItemCode"];
                            dr["RetItemName"] = savedRow["RetItemName"];
                            dr["GroupCode"] = savedRow["GroupCode"];
                            dr["MaterialCode"] = savedRow["MaterialCode"];
                            dr["Quantity"] = savedRow["Quantity"];
                            dr["SINO"] = savedRow["SINO"];
                            dr["RowNo"] = savedRow["RowNo"];
                            DtAllocate3.Rows.Add(dr);
                        }
                    }
                }

                // 🟩 Step 1: Prepare DtData3 (only once)
                if (DtData3 == null || DtData3.Columns.Count == 0)
                {
                    DtData3 = new DataTable();
                    DtData3.Columns.Add("ItemCode");
                    DtData3.Columns.Add("OpCode");
                    DtData3.Columns.Add("RetItemCode");
                    DtData3.Columns.Add("RetItemName");
                    DtData3.Columns.Add("GroupCode");
                    DtData3.Columns.Add("MaterialCode");
                    DtData3.Columns.Add("Quantity", typeof(decimal));
                    DtData3.Columns.Add("SINO", typeof(int));
                    DtData3.Columns.Add("RowNo", typeof(int));
                }

                if (flowgrid.CurrentRow == null) return;

                int rowIndex = flowgrid.CurrentRow.Index;
                DataGridViewRow fgRow = flowgrid.Rows[rowIndex];

                if (fgRow.IsNewRow) return;

                string itemCode = txtpartcode.Text.Trim();
                string opCode = Convert.ToString(fgRow.Cells[0].Value).Trim();
                string status = Convert.ToString(fgRow.Cells[3].Value).Trim();
                int rowNo = rowIndex + 1;

                // 🟩 Step 2: Delete from DB for this OpCode
                string delSql = "DELETE FROM Tbl_SubassemblyTmp WHERE OpCode = '" + opCode + "'";
                SW.SWExecuteQuery(delSql);

                // 🟩 Step 3: Remove old rows for this OpCode from BOTH DataTables
                var oldRows = DtAllocate3.Select("OpCode = '" + opCode + "'");
                foreach (var old in oldRows)
                    DtAllocate3.Rows.Remove(old);

                var oldData3Rows = DtData3.Select("OpCode = '" + opCode + "'");
                foreach (var old in oldData3Rows)
                    DtData3.Rows.Remove(old);

                // 🟩 Step 4: Loop through GrdAssemblies and insert new rows
                for (int j = 0; j < GrdAssemblies.Rows.Count; j++)
                {
                    DataGridViewRow gRow = GrdAssemblies.Rows[j];
                    if (gRow.IsNewRow) continue;

                    string groupCode = Convert.ToString(gRow.Cells[0].Value).Trim();
                    string materialCode = Convert.ToString(gRow.Cells[2].Value).Trim();
                    string qtyStr = Convert.ToString(gRow.Cells[4].Value).Trim();

                    // ✅ Safe decimal parse
                    decimal qty = 0;
                    decimal.TryParse(qtyStr, out qty);

                    int sino = j + 1;

                    string retItemCode = itemCode + "-" + opCode;
                    string retItemName = TxtInn2RetItemName.Text.Trim();

                    if (status == "SemiFinished")
                    {
                        string gridRetItemCode = Convert.ToString(fgRow.Cells[7].Value).Trim();
                        if (gridRetItemCode == retItemCode)
                            retItemName = Convert.ToString(fgRow.Cells[8].Value).Trim();
                    }
                    else if (status == "Finished")
                    {
                        retItemCode = txtpartcode.Text.Trim();
                        retItemName = txtpartname.Text.Trim();
                    }

                    string dbRetItemName = retItemName.Replace("'", "''");
                    string dbGroupCode = groupCode.Replace("'", "''");
                    string dbMaterialCode = materialCode.Replace("'", "''");

                    // ✅ Insert into DB
                    string sql = "INSERT INTO Tbl_SubassemblyTmp " +
                                 "(ItemCode, OpCode, RetItemCode, RetItemName, GroupCode, MaterialCode, Quantity, SINO, RowNo) " +
                                 "VALUES ('" + itemCode + "','" + opCode + "','" + retItemCode + "','" + dbRetItemName + "','" +
                                 dbGroupCode + "','" + dbMaterialCode + "','" + qty + "','" + sino + "','" + rowNo + "')";
                    SW.SWExecuteQuery(sql);

                    // ✅ Add to DtAllocate3
                    DataRow dr = DtAllocate3.NewRow();
                    dr["ItemCode"] = itemCode;
                    dr["OpCode"] = opCode;
                    dr["RetItemCode"] = retItemCode;
                    dr["RetItemName"] = retItemName;
                    dr["GroupCode"] = groupCode;
                    dr["MaterialCode"] = materialCode;
                    dr["Quantity"] = qty;
                    dr["SINO"] = sino;
                    dr["RowNo"] = rowNo;
                    DtAllocate3.Rows.Add(dr);

                    // ✅ Mirror same row into DtData3
                    DataRow dr3 = DtData3.NewRow();
                    dr3["ItemCode"] = itemCode;
                    dr3["OpCode"] = opCode;
                    dr3["RetItemCode"] = retItemCode;
                    dr3["RetItemName"] = retItemName;
                    dr3["GroupCode"] = groupCode;
                    dr3["MaterialCode"] = materialCode;
                    dr3["Quantity"] = qty;
                    dr3["SINO"] = sino;
                    dr3["RowNo"] = rowNo;
                    DtData3.Rows.Add(dr3);
                }
        

                // Step 5: Handle second temp table Tbl_SubassemblyTmp2
                DtData8 = new DataTable();
                DtData8.Columns.Add("ItemCode");
                DtData8.Columns.Add("OpCode");
                DtData8.Columns.Add("RetItemCode");
                DtData8.Columns.Add("RetItemName");
                DtData8.Columns.Add("SINO", typeof(int));
                DtData8.Columns.Add("RowNo", typeof(int));

                for (int i = 0; i < flowgrid.RowCount - 1; i++)
                {
                    DataRow DRow8 = DtData8.NewRow();
                    DRow8["ItemCode"] = txtpartcode.Text;
                    DRow8["OpCode"] = Convert.ToString(flowgrid.Rows[i].Cells[0].Value);
                    DRow8["RetItemCode"] = Convert.ToString(flowgrid.Rows[i].Cells[7].Value);
                    DRow8["RetItemName"] = Convert.ToString(flowgrid.Rows[i].Cells[8].Value);
                    DRow8["SINO"] = i + 1;
                    DRow8["RowNo"] = i + 1;
                    DtData8.Rows.Add(DRow8);
                }

                if (DtData8.Rows.Count > 0)
                {
                    // Remove duplicates
                    DtData8 = DtData8.AsEnumerable()
                        .GroupBy(row => new
                        {
                            ItemCode = row.Field<string>("ItemCode"),
                            OpCode = row.Field<string>("OpCode"),
                            RetItemCode = row.Field<string>("RetItemCode")
                        })
                        .Select(g => g.First())
                        .CopyToDataTable();

                    // Refill Tbl_SubassemblyTmp2
                    SW.SWExecuteQuery("TRUNCATE TABLE Tbl_SubassemblyTmp2");

                    for (int i = 0; i < DtData8.Rows.Count; i++)
                    {
                        SW.SWExecuteQuery(
                            "INSERT INTO Tbl_SubassemblyTmp2(ItemCode,OpCode,RetItemCode,RetItemName,SINO,RowNo)" +
                            " VALUES('" + DtData8.Rows[i]["ItemCode"].ToString() + "','" +
                                          DtData8.Rows[i]["OpCode"].ToString() + "','" +
                                          DtData8.Rows[i]["RetItemCode"].ToString() + "','" +
                                          DtData8.Rows[i]["RetItemName"].ToString() + "','" +
                                          DtData8.Rows[i]["SINO"].ToString() + "','" +
                                          DtData8.Rows[i]["RowNo"].ToString() + "')");
                    }
                }
                else
                {
                    SW.SWExecuteQuery("TRUNCATE TABLE Tbl_SubassemblyTmp2");
                }

                // Step 6: Post processing
                InnerDataDelBom8(DtData8);

                // Step 7: Highlight rows in flowgrid if subassembly present
                if (DtData3.Rows.Count > 0)
                {
                    foreach (DataGridViewRow row in flowgrid.Rows)
                    {
                        if (!row.IsNewRow)
                        {
                            string RetitemCode = Convert.ToString(row.Cells[7].Value);
                            if (RetitemCode == TxtInn2RetItemCode.Text)
                            {
                                row.DefaultCellStyle.BackColor = Color.LightGreen;
                                row.DefaultCellStyle.ForeColor = Color.Black;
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
        private void InnerDataDelBom8(DataTable DT1)
        {
            //try
            //{
            //    string VntGrnNo;
            //    VntGrnNo = Convert.ToString(txtpartcode.Text);
            //    int j = 0;
            //    j = DT1.Rows.Count;
            //    if ((j > 0))
            //    {
            //        while ((j > 0))
            //        {
            //            string OpCode = Convert.ToString(flowgrid.CurrentRow.Cells[0].Value);
            //            string RetItmCode = TxtInn2RetItemCode.Text;
            //            if ((DtData8.Rows[j - 1][0].ToString() == VntGrnNo & DtData8.Rows[j - 1][1].ToString() == OpCode & DtData8.Rows[j - 1][2].ToString() == RetItmCode))
            //            {
            //                DtData8.Rows.Remove(DtData8.Rows[j - 1]);
            //            }
            //            j -= 1;
            //        }
            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}

            //new
            try
            {
                string itemCode = txtpartcode.Text;
                string opCode = Convert.ToString(flowgrid.CurrentRow.Cells[0].Value);
                string retItemCode = TxtInn2RetItemCode.Text;

                for (int i = DT1.Rows.Count - 1; i >= 0; i--)
                {
                    if (DT1.Rows[i]["ItemCode"].ToString() == itemCode &&
                        DT1.Rows[i]["OpCode"].ToString() == opCode &&
                        DT1.Rows[i]["RetItemCode"].ToString() == retItemCode)
                    {
                        DT1.Rows.RemoveAt(i);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Error in InnerDataDelBom8: " + ex.Message);
            }
        }


        private void ChkRev_CheckedChanged(object sender, EventArgs e)
        {
            try
            {
                if (StrAction == "Update")
                {

                    DataTable dtH = new DataTable();
                    dtH = BL.FlowDetails("ApprovalPending", txtpartcode.Text, 0, "", "");
                    if (dtH.Rows.Count > 0)
                    {
                        if (Convert.ToString(dtH.Rows[0]["ItemCount"]) == "1")
                        {
                            MessageBox.Show("This Item Approval Pending", SW.strCompanyName);
                            ChkRev.Checked = false;
                            return;
                        }
                    }

                    if (ChkRev.Checked == true)
                    {


                        LblRevNo.Visible = true;
                        LblRevDate.Visible = true;
                        lblRevReason.Visible = true;
                        LblEffDate.Visible = true;
                        txtCustRev.Visible = true;
                        txtRevDt.Visible = true;
                        txtRevisionReason.Visible = true;
                        TxtEffDate.Visible = true;
                        DTP1.Visible = true;
                        DTP2.Visible = true;
                        LblS5.Visible = true;
                        LblS6.Visible = true;

                      
                        int count = 0;
                        SqlConnection con;
                        con = SW.SwotConnection();
                        con.Open();
                        DataSet DS = new DataSet();
                        SqlDataAdapter SDA = new SqlDataAdapter("select MAX(CONVERT(numeric(18,0),RevNo)) as 'RevNo' from Tbl_FlowProcessRev where ItemCode='" + txtpartcode.Text + "'", con);
                        SDA.Fill(DS, "Tbl_FlowProcessRev");
                        int row = DS.Tables[0].Rows.Count;
                        for (int i = 0; i < row; i++)
                        {
                            if (DS.Tables[0].Rows[i]["RevNo"] == DBNull.Value)
                            {
                                count = 1;
                            }
                            else
                            {
                                count = Convert.ToInt32(DS.Tables[0].Rows[i]["RevNo"].ToString());
                                count += 1;
                            }
                        }
                        txtCustRev.Text = count.ToString();
                        con.Close();
                        txtRevDt.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");

                        DataTable Dt2 = BL.BOMSelect(txtpartcode.Text, "PendingJobCard", 0, "", "");
                        if (Dt2.Rows.Count > 0)
                        {
                            PopUp PP = new PopUp();
                            PP.Data(Dt2, this, "FlowProcess", null);
                            PP.Text = "Pending Jobcard For Previous Flowprocess";
                            PP.ShowDialog();
                        }
                    }
                    else
                    {
                        LblRevNo.Visible = false;
                        LblRevDate.Visible = false;
                        lblRevReason.Visible = false;
                        LblEffDate.Visible = false;
                        txtCustRev.Visible = false;
                        txtRevDt.Visible = false;
                        txtRevisionReason.Visible = false;
                        TxtEffDate.Visible = false;
                        DTP1.Visible = false;
                        DTP2.Visible = false;
                        LblS5.Visible = false;
                        LblS6.Visible = false;
                        //int count = 0;
                        SqlConnection con;
                        con = SW.SwotConnection();
                        con.Open();
                        DataSet DS = new DataSet();
                        SqlDataAdapter SDA = new SqlDataAdapter("select max(RevNo) as 'RevNo' from Tbl_FlowProcessRev where ItemCode='" + txtpartcode.Text + "'", con);
                        SDA.Fill(DS, "Tbl_FlowProcessRev");
                        int row = DS.Tables[0].Rows.Count;
                        for (int i = 0; i < row; i++)
                        {
                            if (DS.Tables[0].Rows[i]["RevNo"] != DBNull.Value)
                            {
                                txtCustRev.Text = DS.Tables[0].Rows[i]["RevNo"].ToString();
                            }
                            else
                            {
                                txtCustRev.Text = "";
                            }
                        }
                        txtCustRev.Text = "";
                        txtRevDt.Text = "";
                        con.Close();
                    }
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        public void DisplayDtRevTable(string PartCode)
        {
            try
            {
                flowgrid.Rows.Clear();
                DataTable Dt = new DataTable();
                Dt = BL.FlowDetails("SelectRevDt", PartCode, 0, "", "");
                if (Dt.Rows.Count > 0)
                {
                    for (int i = 0; i <= Dt.Rows.Count - 1; i++)
                    {
                        txtCustRev.Text = Dt.Rows[i]["RevNo"].ToString();
                        if (Convert.ToString(Dt.Rows[i]["RevDate"]) == "")
                        {
                            txtRevDt.Text = "";
                        }
                        else
                        {
                            txtRevDt.Text = (Convert.ToDateTime(Dt.Rows[i]["RevDate"]).ToString("dd/MM/yyyy"));
                        }
                        txtRevisionReason.Text = Dt.Rows[i]["RevReason"].ToString();
                        if (Convert.ToString(Dt.Rows[i]["EffDate"]) == "")
                        {
                            TxtEffDate.Text = "";
                        }
                        else
                        {
                            TxtEffDate.Text = (Convert.ToDateTime(Dt.Rows[i]["EffDate"]).ToString("dd/MM/yyyy"));
                        }
                        if (Convert.ToString(Dt.Rows[i]["RevFlag"]) == "1")
                        {
                            ChkRev.Checked = true;
                        }
                        else
                        {
                            ChkRev.Checked = false;
                        }
                        ChkRev.Enabled = false;
                        flowgrid.Rows.Add();
                        flowgrid.Rows[i].Cells[0].Value = Dt.Rows[i]["OpCode"].ToString();
                        flowgrid.Rows[i].Cells[1].Value = SW.SWGet_Name("OperationName", "tbl_Operation", "OperationCode", Convert.ToString(flowgrid.Rows[i].Cells[0].Value));
                        flowgrid.Rows[i].Cells[2].Value = Dt.Rows[i]["OpCategory"].ToString();
                        flowgrid.Rows[i].Cells[3].Value = Dt.Rows[i]["Status"].ToString();
                        flowgrid.Rows[i].Cells[4].Value = Dt.Rows[i]["DrawNo"].ToString();

                        flowgrid.Rows[i].Cells[7].Value = Dt.Rows[i]["RetItemCode"].ToString();
                        flowgrid.Rows[i].Cells[8].Value = Dt.Rows[i]["RetItemName"].ToString();
                        if (Convert.ToString(Dt.Rows[i]["InprocessInspection"]).ToString() == "1")
                        {
                            flowgrid.Rows[i].Cells[10].Value = true;
                        }
                        else
                        {
                            flowgrid.Rows[i].Cells[10].Value = false;
                        }
                        flowgrid.Rows[i].Cells[14].Value = Dt.Rows[i]["SetupTime"].ToString();
                        flowgrid.Rows[i].Cells[15].Value = Dt.Rows[i]["Weight"].ToString();
                        flowgrid.Rows[i].Cells[16].Value = Dt.Rows[i]["Location"].ToString();
                        flowgrid.Rows[i].Cells[17].Value = Dt.Rows[i]["Wiprate"].ToString();
                        flowgrid.Rows[i].Cells[19].Value = Dt.Rows[i]["DrawingNoPath"].ToString();
                        if (Convert.ToString(Dt.Rows[i]["BinRequired"]).ToString() == "1")
                        {
                            flowgrid.Rows[i].Cells[25].Value = true;
                        }
                        else
                        {
                            flowgrid.Rows[i].Cells[25].Value = false;
                        }
                        flowgrid.Rows[i].Cells[26].Value = Dt.Rows[i]["BinQty"].ToString();
                        if (Convert.ToString(Dt.Rows[i]["BarCodeRequired"]).ToString() == "1")
                        {
                            flowgrid.Rows[i].Cells[25].Value = true;
                        }
                        else
                        {
                            flowgrid.Rows[i].Cells[25].Value = false;
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtRevDt_Enter(object sender, EventArgs e)
        {
            try
            {
                if (StrAction == "Update")
                {
                    SW.VisibleF1Hlp(LblS5, lbldate, 0);
                    lbldate.Visible = true;
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void txtRevDt_Leave(object sender, EventArgs e)
        {
            try
            {
                lbldate.Visible = false;
                if (txtRevDt.Text.Length < 10)
                {
                    SW.IsDate(txtRevDt.Text);
                    txtRevDt.Clear();
                    txtRevDt.Focus();
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtEffDate_Enter(object sender, EventArgs e)
        {
            try
            {
                if (StrAction == "Update")
                {
                    SW.VisibleF1Hlp(LblS6, lbldate, 0);
                    lbldate.Visible = true;
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtEffDate_Leave(object sender, EventArgs e)
        {
            try
            {
                lbldate.Visible = false;
                if (TxtEffDate.Text.Length < 10)
                {
                    SW.IsDate(TxtEffDate.Text);
                    TxtEffDate.Clear();
                    TxtEffDate.Focus();
                }
                else if (TxtEffDate.Text != "")
                {
                    if (Convert.ToString(TxtEffDate.Text) != "" && Convert.ToString(txtRevDt.Text) != "")
                    {
                        if (SW.EntryDtChk("Effective Date", Convert.ToDateTime(txtRevDt.Text), Convert.ToDateTime(TxtEffDate.Text), "Revision Date") == false)
                        {
                            TxtEffDate.Clear();
                            TxtEffDate.Focus();
                        }
                    }
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtEffDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (StrAction == "Update")
                {
                    int keyascii = 0;
                    keyascii = Convert.ToInt32(e.KeyChar);
                    if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                    {
                        if (SW.SWDateChar(keyascii) != 0)
                        {
                            e.Handled = true;
                            SW.SWDate(keyascii, TxtEffDate);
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
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP2_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtEffDate.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                txtRevDt.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FillInnerGridInsp(DataTable DataTab, String st)
        {
            try
            {
                //if (flowgrid.CurrentRow.Cells[0].Value != String.Empty && flowgrid.CurrentRow.Cells[5].Value != String.Empty)
                if (!string.IsNullOrEmpty(Convert.ToString(flowgrid.CurrentRow.Cells[0].Value)) || !string.IsNullOrEmpty(Convert.ToString(flowgrid.CurrentRow.Cells[7].Value)))
                {
                    String str = null;
                    str = DataTab.ToString();

                    if (st == "DtData2")
                    {
                        flowgridinner.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;

                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ((DtData2.Rows[inti]["ItemCode"].ToString() == txtpartcode.Text & (DtData2.Rows[inti]["OpCode"].ToString() == Convert.ToString(flowgrid.CurrentRow.Cells[0].Value)) & (DtData2.Rows[inti]["RetItemCode"].ToString() == Convert.ToString(flowgrid.CurrentRow.Cells[7].Value))))
                            {
                                flowgridinner.Rows.Add();
                                flowgridinner.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["Type"].ToString();
                                flowgridinner.Rows[intr].Cells[1].Value = DataTab.Rows[inti]["Characters"].ToString();
                                flowgridinner.Rows[intr].Cells[2].Value = DataTab.Rows[inti]["Specification"].ToString();
                                flowgridinner.Rows[intr].Cells[3].Value = DataTab.Rows[inti]["TMinSign"].ToString();
                                flowgridinner.Rows[intr].Cells[4].Value = DataTab.Rows[inti]["TolMinimum"].ToString();
                                flowgridinner.Rows[intr].Cells[5].Value = DataTab.Rows[inti]["TMaxSign"].ToString();
                                flowgridinner.Rows[intr].Cells[6].Value = DataTab.Rows[inti]["TolMaximum"].ToString();
                                flowgridinner.Rows[intr].Cells[7].Value = DataTab.Rows[inti]["Classification"].ToString();
                                flowgridinner.Rows[intr].Cells[8].Value = DataTab.Rows[inti]["MethOfCheck"].ToString();
                                intr += 1;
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

        private void FillInnerGridSetup(DataTable DataTab, String st)
        {
            try
            {
                //if (flowgrid.CurrentRow.Cells[0].Value != String.Empty && flowgrid.CurrentRow.Cells[5].Value != String.Empty)
                if (!string.IsNullOrEmpty(Convert.ToString(flowgrid.CurrentRow.Cells[0].Value)) || !string.IsNullOrEmpty(Convert.ToString(flowgrid.CurrentRow.Cells[7].Value)))
                {
                    String str = null;
                    str = DataTab.ToString();

                    if (st == "DtData5")
                    {
                        GrdSetupParameters.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;

                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ((DtData5.Rows[inti]["ItemCode"].ToString() == txtpartcode.Text & (DtData5.Rows[inti]["OpCode"].ToString() == Convert.ToString(flowgrid.CurrentRow.Cells[0].Value)) & (DtData5.Rows[inti]["RetItemCode"].ToString() == Convert.ToString(flowgrid.CurrentRow.Cells[7].Value))))
                            {
                                GrdSetupParameters.Rows.Add();
                                GrdSetupParameters.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["Type"].ToString();
                                GrdSetupParameters.Rows[intr].Cells[1].Value = DataTab.Rows[inti]["Characters"].ToString();
                                GrdSetupParameters.Rows[intr].Cells[2].Value = DataTab.Rows[inti]["Specification"].ToString();
                                GrdSetupParameters.Rows[intr].Cells[3].Value = DataTab.Rows[inti]["TMinSign"].ToString();
                                GrdSetupParameters.Rows[intr].Cells[4].Value = DataTab.Rows[inti]["TolMinimum"].ToString();
                                GrdSetupParameters.Rows[intr].Cells[5].Value = DataTab.Rows[inti]["TMaxSign"].ToString();
                                GrdSetupParameters.Rows[intr].Cells[6].Value = DataTab.Rows[inti]["TolMaximum"].ToString();
                                GrdSetupParameters.Rows[intr].Cells[7].Value = DataTab.Rows[inti]["Classification"].ToString();
                                GrdSetupParameters.Rows[intr].Cells[8].Value = DataTab.Rows[inti]["MethOfCheck"].ToString();
                                intr += 1;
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

        private void FillInnerGridAss(DataTable DataTab, String st)
        {
            try
            {
                if (!string.IsNullOrEmpty(Convert.ToString(flowgrid.CurrentRow.Cells[0].Value)) && !string.IsNullOrEmpty(Convert.ToString(flowgrid.CurrentRow.Cells[7].Value)))
                {
                    String str = null;
                    str = DataTab.ToString();

                    if (st == "DtData3")
                    {
                        GrdAssemblies.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;

                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ((DtData3.Rows[inti]["ItemCode"].ToString() == txtpartcode.Text & (DtData3.Rows[inti]["OpCode"].ToString() == Convert.ToString(flowgrid.CurrentRow.Cells[0].Value)) & (DtData3.Rows[inti]["RetItemCode"].ToString() == Convert.ToString(flowgrid.CurrentRow.Cells[7].Value))))
                            {
                                GrdAssemblies.Rows.Add();
                                if (DataTab.Rows[inti]["GroupCode"].ToString() == "SF")
                                {
                                    GrdAssemblies.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["GroupCode"].ToString();
                                    GrdAssemblies.Rows[intr].Cells[1].Value = "SEMI FINISHED";
                                    GrdAssemblies.Rows[intr].Cells[2].Value = DataTab.Rows[inti]["MaterialCode"].ToString();
                                    GrdAssemblies.Rows[intr].Cells[3].Value = SW.SWGet_Name("RetItemName", "tbl_flowprocessdt", "RetItemCode", DataTab.Rows[inti]["MaterialCode"].ToString());
                                    GrdAssemblies.Rows[intr].Cells[4].Value = DataTab.Rows[inti]["Quantity"].ToString();
                                }
                                else
                                {
                                    GrdAssemblies.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["GroupCode"].ToString();
                                    GrdAssemblies.Rows[intr].Cells[1].Value = SW.SWGet_Name("MainGroupName", "Tbl_MainGroup", "MainGroupCode", DataTab.Rows[inti]["GroupCode"].ToString());
                                    GrdAssemblies.Rows[intr].Cells[2].Value = DataTab.Rows[inti]["MaterialCode"].ToString();
                                    GrdAssemblies.Rows[intr].Cells[3].Value = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", DataTab.Rows[inti]["MaterialCode"].ToString());
                                    GrdAssemblies.Rows[intr].Cells[4].Value = DataTab.Rows[inti]["Quantity"].ToString();
                                }
                                intr += 1;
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

        private void txtRevDt_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (StrAction == "Udpate")
                {
                    int keyascii = 0;
                    keyascii = Convert.ToInt32(e.KeyChar);
                    if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                    {
                        if (SW.SWDateChar(keyascii) != 0)
                        {
                            e.Handled = true;
                            SW.SWDate(keyascii, txtRevDt);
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
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void flowgrid_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                if (MdlAuto.BomApprove == 0)
                {
                    SW.SWRowHeaderNo(flowgrid);
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void GrdAssemblies_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                if (MdlAuto.BomApprove == 0)
                {
                    SW.SWRowHeaderNo(GrdAssemblies);
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void flowgridinner_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(flowgridinner);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void frmFlowProcess_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                if (MdlAuto.ModuleName == "Production")
                {
                    SW.SetFunctionalrights("Production", "Flow Process");
                }
                SW.SWExecuteQuery("truncate table Tbl_SubassemblyTmp");
                SW.SWExecuteQuery("truncate table Tbl_SubassemblyTmp1");
                SW.SWExecuteQuery("truncate table Tbl_SubassemblyTmp2");
                e.Cancel = true;
                SW.SWCallSave(this, "EXIT");
                SW.SWFormButtonStatus(this, "Exit");
                MdlAuto.BomApprove = 0;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void flowgridinner_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (flowgridinner.CurrentCell.ColumnIndex == 1)
                {
                    Callsearch("Character");
                    FrmView FrmV = new FrmView(this, "Flow");
                    FrmV.Show(this);
                }
                else if (flowgridinner.CurrentCell.ColumnIndex == 8)
                {
                    Callsearch("MethodCheck");
                    FrmView FrmV = new FrmView(this, "Flow");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void flowgridinner_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (flowgridinner.CurrentCell.ColumnIndex == 1)
                {
                    lblhelp3.Visible = true;
                }
                else if (flowgridinner.CurrentCell.ColumnIndex == 8)
                {
                    lblhelp3.Visible = true;
                }
                if (flowgridinner.RowCount > 1)
                {
                    LblRowDel1.Visible = true;
                }
                else
                {
                    LblRowDel1.Visible = false;
                }
                LblRowIns1.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void flowgridinner_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (flowgridinner.RowCount > 1)
                {
                    LblRowDel1.Visible = true;
                }
                else
                {
                    LblRowDel1.Visible = false;
                }
                LblRowIns1.Visible = false;
                lblhelp3.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GridTool_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GridTool.CurrentCell.ColumnIndex == 1 && Convert.ToString(GridTool.CurrentRow.Cells[0].Value) != "")
                {
                    Callsearch("Type");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Flow");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GridTool_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                lblThelp.Visible = true;
                if (StrAction == "Update")
                {
                    if ((Convert.ToString(GridTool.CurrentRow.Cells[0].Value) == "") && (Convert.ToString(GridTool.CurrentRow.Cells[1].Value) == ""))
                    {
                        GridTool.CurrentRow.Cells[0].ReadOnly = false;
                    }
                }
                if (GridTool.RowCount > 1)
                {
                    lblTDelRow.Visible = true;
                }

                else
                {
                    lblTDelRow.Visible = false;
                }
                lblTInsRow.Visible = true;
                if (Convert.ToString(GridTool.CurrentRow.Cells[0].Value) == "")
                {
                    GridTool.CurrentRow.Cells[1].ReadOnly = true;
                    GridTool.CurrentRow.Cells[2].ReadOnly = true;
                }
                else
                {
                    GridTool.CurrentRow.Cells[1].ReadOnly = false;
                    GridTool.CurrentRow.Cells[2].ReadOnly = false;
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void GridTool_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GridTool.CurrentCell.ColumnIndex == 1)
                {
                    lblThelp.Visible = false;
                }
                if (GridTool.RowCount > 1)
                {
                    lblTDelRow.Visible = true;
                }
                else
                {
                    lblTDelRow.Visible = false;
                }
                lblTInsRow.Visible = false;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void GridTool_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GridTool, 0, 13);
                }
                if ((int)e.KeyCode == keyCode)
                {
                    if (GridTool.CurrentCell.ColumnIndex == 1 && Convert.ToString(GridTool.CurrentRow.Cells[0].Value) != "")
                    {
                        Callsearch("Type");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Flow");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
                else if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GridTool.Rows.Insert(GridTool.CurrentRow.Index, DataGrid);
                }

                if (e.KeyCode == Keys.F2)
                {
                    String OperCode = Convert.ToString(flowgrid.CurrentRow.Cells[0].Value);
                    String RetItemCode = Convert.ToString(flowgrid.CurrentRow.Cells[7].Value);
                    SW.STRowDelete(GridTool);
                    InnerToolDelF2(DtData4, OperCode, RetItemCode);
                }
                SW.SWRowHeaderNo(GridTool);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void GridTool_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GridTool);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void BtnokTool_Click(object sender, EventArgs e)
        {
            try
            {
                DataTool_Read();
                flowgrid.Visible = true;
                flowgridinner.Visible = false;
                groupBox1.Visible = true;
                groupBox2.Visible = true;
                ToolPanel.Visible = false;
                MainVisibleStatus("Enable");
                ChkRev.Visible = false;
                LblRevNo.Visible = false;
                LblRevDate.Visible = false;
                lblRevReason.Visible = false;
                LblEffDate.Visible = false;
                txtCustRev.Visible = false;
                txtRevDt.Visible = false;
                txtRevisionReason.Visible = false;
                TxtEffDate.Visible = false;
                DTP1.Visible = false;
                DTP2.Visible = false;
                LblS5.Visible = false;
                LblS6.Visible = false;
                if (StrAction == "Update")
                {
                    ChkRev.Visible = true;
                    if (ChkRev.Checked == true)
                    {
                        LblRevNo.Visible = true;
                        LblRevDate.Visible = true;
                        lblRevReason.Visible = true;
                        LblEffDate.Visible = true;
                        txtCustRev.Visible = true;
                        txtRevDt.Visible = true;
                        txtRevisionReason.Visible = true;
                        TxtEffDate.Visible = true;
                        DTP1.Visible = true;
                        DTP2.Visible = true;
                        LblS5.Visible = true;
                        LblS6.Visible = true;
                    }
                    else
                    {
                        LblRevNo.Visible = false;
                        LblRevDate.Visible = false;
                        lblRevReason.Visible = false;
                        LblEffDate.Visible = false;
                        txtCustRev.Visible = false;
                        txtRevDt.Visible = false;
                        txtRevisionReason.Visible = false;
                        TxtEffDate.Visible = false;
                        DTP1.Visible = false;
                        DTP2.Visible = false;
                        LblS5.Visible = false;
                        LblS6.Visible = false;
                    }
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void BtnCancelTool_Click(object sender, EventArgs e)
        {
            try
            {
                ToolPanel.Visible = false;
                MainVisibleStatus("Enable");
                GridTool.Rows.Clear();
                groupBox1.Visible = true;
                groupBox2.Visible = true;
                ChkRev.Visible = false;
                LblRevNo.Visible = false;
                LblRevDate.Visible = false;
                lblRevReason.Visible = false;
                LblEffDate.Visible = false;
                txtCustRev.Visible = false;
                txtRevDt.Visible = false;
                txtRevisionReason.Visible = false;
                TxtEffDate.Visible = false;
                DTP1.Visible = false;
                DTP2.Visible = false;
                LblS5.Visible = false;
                LblS6.Visible = false;
                if (StrAction == "Update")
                {
                    ChkRev.Visible = true;
                    if (ChkRev.Checked == true)
                    {
                        LblRevNo.Visible = true;
                        LblRevDate.Visible = true;
                        lblRevReason.Visible = true;
                        LblEffDate.Visible = true;
                        txtCustRev.Visible = true;
                        txtRevDt.Visible = true;
                        txtRevisionReason.Visible = true;
                        TxtEffDate.Visible = true;
                        DTP1.Visible = true;
                        DTP2.Visible = true;
                        LblS5.Visible = true;
                        LblS6.Visible = true;
                    }
                    else
                    {
                        LblRevNo.Visible = false;
                        LblRevDate.Visible = false;
                        lblRevReason.Visible = false;
                        LblEffDate.Visible = false;
                        txtCustRev.Visible = false;
                        txtRevDt.Visible = false;
                        txtRevisionReason.Visible = false;
                        TxtEffDate.Visible = false;
                        DTP1.Visible = false;
                        DTP2.Visible = false;
                        LblS5.Visible = false;
                        LblS6.Visible = false;
                    }
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        public void DataTool_Read()
        {
            try
            {
                InnerToolDel(DtData4);
                for (int i = 0; i < GridTool.RowCount - 1; i++)
                {
                    DRow4 = DtData4.NewRow();
                    DRow4["Partcode"] = txtpartcode.Text;
                    DRow4["OpCode"] = Convert.ToString(flowgrid.CurrentRow.Cells[0].Value);
                    DRow4["RetItemCode"] = TxtTRetCode.Text;
                    DRow4["Type"] = Convert.ToString(GridTool.Rows[i].Cells[0].Value);
                    DRow4["ToolCode"] = Convert.ToString(GridTool.Rows[i].Cells[1].Value);
                    DRow4["ToolName"] = Convert.ToString(GridTool.Rows[i].Cells[2].Value);
                    DRow4["Qty"] = Convert.ToString(GridTool.Rows[i].Cells[4].Value);
                    DRow4["SINo"] = Convert.ToInt16(i + 1);
                    DRow4["RowNo"] = Convert.ToInt16(flowgrid.CurrentRow.Index) + 1;
                    DtData4.Rows.Add(DRow4);
                    DtAllocate4 = DtData4;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void InnerToolDel(DataTable DT1)
        {
            try
            {
                string VntGrnNo;
                VntGrnNo = Convert.ToString(txtpartcode.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        string OpCode = Convert.ToString(flowgrid.CurrentRow.Cells[0].Value);
                        string RetItmCode = TxtTRetCode.Text;
                        if ((DtData4.Rows[j - 1][0].ToString() == VntGrnNo & DtData4.Rows[j - 1][1].ToString() == OpCode & DtData4.Rows[j - 1][2].ToString() == RetItmCode))
                        {
                            DtData4.Rows.Remove(DtData4.Rows[j - 1]);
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

        private void InnerToolDelF2(DataTable DT1, String OperCode, String RetItemCode)
        {
            try
            {
                string VntGrnNo = Convert.ToString(txtpartcode.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData4.Rows[j - 1][0].ToString() == VntGrnNo & (DtData4.Rows[j - 1][1].ToString() == OperCode)) && (DtData4.Rows[j - 1][0].ToString() == VntGrnNo & (DtData4.Rows[j - 1][2].ToString() == RetItemCode)))
                        {
                            DtData4.Rows.Remove(DtData4.Rows[j - 1]);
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

        private void FillInnerGridTool(DataTable DataTab, String st)
        {
            try
            {
                if (!string.IsNullOrEmpty(Convert.ToString(flowgrid.CurrentRow.Cells[0].Value)) && !string.IsNullOrEmpty(Convert.ToString(flowgrid.CurrentRow.Cells[7].Value)))
                {
                    String str = null;
                    str = DataTab.ToString();

                    if (st == "DtData4")
                    {
                        GridTool.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;

                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ((DtData4.Rows[inti]["Partcode"].ToString() == txtpartcode.Text & (DtData4.Rows[inti]["OpCode"].ToString() == Convert.ToString(flowgrid.CurrentRow.Cells[0].Value)) & (DtData4.Rows[inti]["RetItemCode"].ToString() == Convert.ToString(flowgrid.CurrentRow.Cells[7].Value))))
                            {
                                GridTool.Rows.Add();
                                GridTool.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["Type"].ToString();
                                GridTool.Rows[intr].Cells[1].Value = DataTab.Rows[inti]["ToolCode"].ToString();
                                GridTool.Rows[intr].Cells[2].Value = DataTab.Rows[inti]["ToolName"].ToString();
                                GridTool.Rows[intr].Cells[3].Value = SW.SWGet_Name("CustomerPartNo", "Tbl_itemhd", "ItemCode", DataTab.Rows[inti]["ToolCode"].ToString());
                                GridTool.Rows[intr].Cells[4].Value = DataTab.Rows[inti]["Qty"].ToString();
                                intr += 1;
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

        private void DTP2_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtEffDate.Text != "")
                {
                    if (SW.EntryDtChk("Effective Date", Convert.ToDateTime(txtRevDt.Text), Convert.ToDateTime(TxtEffDate.Text), "Revision Date") == false)
                    {
                        TxtEffDate.Clear();
                        TxtEffDate.Focus();
                    }
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        public void revfalse()
        {
            ChkRev.Visible = false;
            txtRevDt.Visible = false;
            txtCustRev.Visible = false;
            txtRevisionReason.Visible = false;

            LblRevNo.Visible = false;
            lblRevReason.Visible = false;
            TxtEffDate.Visible = false;
            LblEffDate.Visible = false;
            DTP1.Visible = false;
            DTP2.Visible = false;
            LblRevDate.Visible = false;
            LblS5.Visible = false;
            LblS6.Visible = false;
        }

        private bool check()
        {
            bool BoolFlag = true;
            for (int i = 0; i < flowgrid.RowCount - 1; i++)
            {
                String sBinRequired = Convert.ToString(flowgrid.Rows[i].Cells[25].Value);
                String chkBinRequired;
                if (sBinRequired == "True")
                {
                    chkBinRequired = "1";
                }
                else
                {
                    chkBinRequired = "0";
                }
                if (chkBinRequired == "1")
                {
                    if (Convert.ToDouble(flowgrid.Rows[i].Cells[26].Value) == 0.00)
                    {
                        BoolFlag = false;
                        flowgrid.Rows[i].Cells[26].Selected = true;
                        break;
                    }
                }
            }
            return BoolFlag;
        }




     /*   private void BtnSubmit_Click(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    StrAction = "Save";

                    if (allow == "Finished")
                    {
                        if (CheckPrimary() == true)
                        {
                            MessageBox.Show("First & Last Should be Primary ", SW.strCompanyName);
                            return;
                        }

                        ////if (Convert.ToString(flowgrid.Rows[0].Cells[14].Value) == "Both")
                        ////{
                        ////    MessageBox.Show("First Stage Location Should Be Must  Inhouse Or Subcontractor", SW.strCompanyName);
                        ////    return;
                        ////}


                        if (check() == false)
                        {
                            MessageBox.Show("Bin Qty shouldn't be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                            return;
                        }

                        if (SW.ValidateForm(this))
                        {
                            if (SW.SWGridValidate(flowgrid))
                            {


                                if (DtData3.Rows.Count == 0)
                                {
                                    if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                    {
                                        ChangeRecord(StrAction);
                                        SW.SWExecuteQuery("truncate table Tbl_SubassemblyTmp");
                                        SW.SWExecuteQuery("truncate table Tbl_SubassemblyTmp1");
                                        SW.SWExecuteQuery("truncate table Tbl_SubassemblyTmp2");
                                    }
                                }
                                else
                                {
                                    DataTable T1 = new DataTable();
                                    T1 = BL.FlowDetails("FillInner", txtpartcode.Text, 0, "", "");
                                    var InnerDt = from row in DtData3.AsEnumerable()
                                                  group row by new { MaterialCode = row.Field<string>("MaterialCode") } into grp
                                                  select new
                                                  {
                                                      MaterialCode = grp.Key.MaterialCode,
                                                      Quantity = grp.Sum(r => r.Field<decimal>("Quantity")),
                                                  };

                                    DataTable T2 = new DataTable();
                                    T2.Columns.Add("ItemCode", typeof(string));
                                    T2.Columns.Add("Quantity", typeof(decimal));

                                    foreach (var item in InnerDt)
                                    {
                                        T2.Rows.Add(item.MaterialCode, item.Quantity);
                                    }
                                    for (int i = 0; i < T2.Rows.Count; i++)
                                    {
                                        String Item = T2.Rows[i]["ItemCode"].ToString();
                                        String Qty = T2.Rows[i]["Quantity"].ToString();
                                        if (T1.Rows.Count > 0)
                                        {
                                            for (int j = 0; j < T2.Rows.Count; j++)
                                            {
                                                if (Convert.ToString(Item) == Convert.ToString(T1.Rows[j]["MaterialCode"]))
                                                {
                                                    if (Convert.ToDouble(Qty) != Convert.ToDouble(T1.Rows[j]["Quantity"]))
                                                    {
                                                        MessageBox.Show("Item : " + Item + " Qty in BOM is " + Convert.ToDouble(T1.Rows[j]["Quantity"]).ToString() + " Qty Mismatch");
                                                        return;
                                                    }
                                                }
                                            }
                                        }
                                    }
                                    if (T2.Rows.Count == T1.Rows.Count)
                                    {
                                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                        {
                                            ChangeRecord(StrAction);
                                            SW.SWExecuteQuery("truncate table Tbl_SubassemblyTmp");
                                            SW.SWExecuteQuery("truncate table Tbl_SubassemblyTmp1");
                                            SW.SWExecuteQuery("truncate table Tbl_SubassemblyTmp2");
                                        }
                                    }
                                    else
                                    {
                                        MessageBox.Show("SubAssembly items doesn't match the BOM items");
                                    }
                                  

                                }

                            }
                        }
                    }
                    else
                    {
                        MessageBox.Show("Last Operation should be must Finished", SW.strCompanyName);
                        return;

                    }


                }
                else
                {

                    StrAction = "Update";

                    if (CheckPrimary() == true)
                    {
                        MessageBox.Show("First & Last Should be Primary ", SW.strCompanyName);
                        return;
                    }
                    if (allow == "Finished")
                    {

                        //Uncomment after done checking
                        if (SW.ChkReverseData("This Item ", "Tbl_FlowProApproval", "ItemCode", txtpartcode.Text, "RevNo", txtCustRev.Text, "FlowProcess Approval") == false)
                        {
                            return;
                        }
                        if (ChkRev.Checked == true && txtRevisionReason.Text == "")
                        {
                            MessageBox.Show("Revision Reason Should Be Must", SW.strCompanyName);
                            txtRevisionReason.Focus();
                            return;
                        }


                        StrAction = "Update";

                        if (CheckPrimary() == true)
                        {
                            MessageBox.Show("First & Last Should be Primary ", SW.strCompanyName);
                            return;
                        }


                        if (check() == false)
                        {
                            MessageBox.Show("Bin Qty shouldn't be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                            return;
                        }

                        //if (Convert.ToString(flowgrid.Rows[0].Cells[14].Value) == "Both")
                        //{
                        //    MessageBox.Show("First Stage Location Should Be  Inhouse Or Subcontractor", SW.strCompanyName);
                        //    return;
                        //}

                        if (SW.ValidateForm(this))
                        {
                            if (SW.SWGridValidate(flowgrid))
                            {


                                if (DtData3.Rows.Count == 0)
                                {

                                    if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                    {
                                        ChangeRecord(StrAction);
                                        SW.SWExecuteQuery("truncate table Tbl_SubassemblyTmp");
                                        SW.SWExecuteQuery("truncate table Tbl_SubassemblyTmp1");
                                        SW.SWExecuteQuery("truncate table Tbl_SubassemblyTmp2");
                                    }
                                }
                                else
                                {
                                    DataTable T1 = new DataTable();
                                    T1 = BL.FlowDetails("FillInner", txtpartcode.Text, 0, "", "");
                                    var InnerDt1 = from row in DtData3.AsEnumerable()
                                                   group row by new { MaterialCode = row.Field<string>("MaterialCode") } into grp
                                                   select new
                                                   {
                                                       MaterialCode = grp.Key.MaterialCode,
                                                       Quantity = grp.Sum(r => r.Field<decimal>("Quantity")),
                                                   };

                                    DataTable T2 = new DataTable();
                                    T2.Columns.Add("ItemCode", typeof(string));
                                    T2.Columns.Add("Quantity", typeof(decimal));

                                    foreach (var item in InnerDt1)
                                    {
                                        T2.Rows.Add(item.MaterialCode, item.Quantity);
                                    }
                                    for (int i = 0; i < T2.Rows.Count; i++)
                                    {
                                        String Item = T2.Rows[i]["ItemCode"].ToString();
                                        String Qty = T2.Rows[i]["Quantity"].ToString();
                                        if (T1.Rows.Count > 0)
                                        {
                                            for (int j = 0; j < T2.Rows.Count; j++)
                                            {
                                                if (Convert.ToString(Item) == Convert.ToString(T1.Rows[j]["MaterialCode"]))
                                                {
                                                    if (Convert.ToDouble(Qty) != Convert.ToDouble(T1.Rows[j]["Quantity"]))
                                                    {
                                                        MessageBox.Show("Item : " + Item + " Qty in BOM is " + Convert.ToDouble(T1.Rows[j]["Quantity"]).ToString() + " Qty Mismatch");
                                                        return;
                                                    }
                                                }
                                            }
                                        }
                                    }
                                    if (T2.Rows.Count == T1.Rows.Count)
                                    {
                                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                        {
                                            ChangeRecord(StrAction);
                                            SW.SWExecuteQuery("truncate table Tbl_SubassemblyTmp");
                                            SW.SWExecuteQuery("truncate table Tbl_SubassemblyTmp1");
                                            SW.SWExecuteQuery("truncate table Tbl_SubassemblyTmp2");
                                        }
                                    }
                                    else
                                    {
                                        MessageBox.Show("SubAssembly items doesn't match the BOM items");
                                    }


                                }




                            }
                        }

                    }
                    else
                    {
                        MessageBox.Show(" shoule be must Finished", SW.strCompanyName);
                        return;

                    }
                }

            }

            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        */


        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    StrAction = "Save";

                    if (allow == "Finished")
                    {
                        if (CheckPrimary() == true)
                        {
                            MessageBox.Show("First & Last Should be Primary ", SW.strCompanyName);
                            return;
                        }

                        ////if (Convert.ToString(flowgrid.Rows[0].Cells[14].Value) == "Both")
                        ////{
                        ////    MessageBox.Show("First Stage Location Should Be Must  Inhouse Or Subcontractor", SW.strCompanyName);
                        ////    return;
                        ////}


                        if (check() == false)
                        {
                            MessageBox.Show("Bin Qty shouldn't be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                            return;
                        }

                        if (SW.ValidateForm(this))
                        {
                            if (SW.SWGridValidate(flowgrid))
                            {


                                if (DtData3.Rows.Count == 0)
                                {
                                    if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                    {
                                        ChangeRecord(StrAction);
                                        SW.SWExecuteQuery("truncate table Tbl_SubassemblyTmp");
                                    }
                                }
                                else
                                {
                                    //DataTable T1 = new DataTable();
                                    //T1 = BL.FlowDetails("FillInner", txtpartcode.Text, 0, "", "");
                                    //var InnerDt = from row in DtData3.AsEnumerable()
                                    //              group row by new { MaterialCode = row.Field<string>("MaterialCode") } into grp
                                    //              select new
                                    //              {
                                    //                  MaterialCode = grp.Key.MaterialCode,
                                    //                  Quantity = grp.Sum(r => r.Field<decimal>("Quantity")),
                                    //              };

                                    //DataTable T2 = new DataTable();
                                    //T2.Columns.Add("ItemCode", typeof(string));
                                    //T2.Columns.Add("Quantity", typeof(decimal));

                                    //foreach (var item in InnerDt)
                                    //{
                                    //    T2.Rows.Add(item.MaterialCode, item.Quantity);
                                    //}
                                    //for (int i = 0; i < T2.Rows.Count; i++)
                                    //{
                                    //    String Item = T2.Rows[i]["ItemCode"].ToString();
                                    //    String Qty = T2.Rows[i]["Quantity"].ToString();
                                    //    if (T1.Rows.Count > 0)
                                    //    {
                                    //        for (int j = 0; j < T2.Rows.Count; j++)
                                    //        {
                                    //            if (Convert.ToString(Item) == Convert.ToString(T1.Rows[j]["MaterialCode"]))
                                    //            {
                                    //                if (Convert.ToDouble(Qty) != Convert.ToDouble(T1.Rows[j]["Quantity"]))
                                    //                {
                                    //                    MessageBox.Show("Item : " + Item + " Qty in BOM is " + Convert.ToDouble(T1.Rows[j]["Quantity"]).ToString() + " Qty Mismatch");
                                    //                    return;
                                    //                }
                                    //            }
                                    //        }
                                    //    }
                                    //}
                                    //if (T2.Rows.Count == T1.Rows.Count)
                                    //{
                                    //    if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                    //    {
                                    //        ChangeRecord(StrAction);
                                    //        SW.SWExecuteQuery("truncate table Tbl_SubassemblyTmp");
                                    //    }
                                    //}
                                    //else
                                    //{
                                    //    MessageBox.Show("SubAssembly items doesn't match the BOM items");
                                    //}

                                  // Get BOM data
                                  DataTable T1 = BL.FlowDetails("FillInner", txtpartcode.Text, 0, "", "");
                                  
                                  // Group SubAssembly data
                                  var InnerDt = DtData3.AsEnumerable()
                                      .GroupBy(r => r.Field<string>("MaterialCode"))
                                      .Select(g => new
                                      {
                                          MaterialCode = g.Key,
                                          Quantity = g.Sum(x => x.Field<decimal>("Quantity"))
                                      });
                                  
                                  // Create SubAssembly table
                                  DataTable T2 = new DataTable();
                                  T2.Columns.Add("ItemCode", typeof(string));
                                  T2.Columns.Add("Quantity", typeof(decimal));
                                  
                                  foreach (var item in InnerDt)
                                  {
                                      T2.Rows.Add(item.MaterialCode, item.Quantity);
                                  }
                                  
                                  // ================= BOM VALIDATION ONLY =================
                                  foreach (DataRow bomRow in T1.Rows)
                                  {
                                      string bomItem = bomRow["MaterialCode"].ToString();
                                      decimal bomQty = Convert.ToDecimal(bomRow["Quantity"]);
                                  
                                      DataRow subRow = T2.AsEnumerable()
                                          .FirstOrDefault(r => r.Field<string>("ItemCode") == bomItem);
                                  
                                      if (subRow == null)
                                      {
                                          MessageBox.Show(
                                              "BOM Item {bomItem} not found in SubAssembly",
                                              "Validation Error",
                                              MessageBoxButtons.OK,
                                              MessageBoxIcon.Error);
                                          return;
                                      }
                                  
                                      decimal subQty = subRow.Field<decimal>("Quantity");
                                  
                                      if (bomQty != subQty)
                                      {
                                          MessageBox.Show(
                                              "Item : {bomItem}\n" + "Qty in BOM : {bomQty}\n" + "Qty in SubAssembly : {subQty}\n\n" + "Quantity Mismatch","Validation Error",
                                              MessageBoxButtons.OK,MessageBoxIcon.Error);
                                           return;
                                      }
                                  }
                                  
                                  // ================= SAVE =================
                                  if (MessageBox.Show(
                                          "Do you want to " + StrAction + " the details?",
                                          SW.strCompanyName,
                                          MessageBoxButtons.YesNo) == DialogResult.Yes)
                                  {
                                      ChangeRecord(StrAction);
                                      SW.SWExecuteQuery("truncate table Tbl_SubassemblyTmp");
                                  }


                                }

                            }
                        }
                    }
                    else
                    {
                        MessageBox.Show("Last Operation should be must Finished", SW.strCompanyName);
                        return;

                    }


                }
                else
                {

                    StrAction = "Update";

                    if (CheckPrimary() == true)
                    {
                        MessageBox.Show("First & Last Should be Primary ", SW.strCompanyName);
                        return;
                    }
                    if (allow == "Finished")
                    {

                        //Uncomment after done checking
                        if (SW.ChkReverseData("This Item ", "Tbl_FlowProApproval", "ItemCode", txtpartcode.Text, "RevNo", txtCustRev.Text, "FlowProcess Approval") == false)
                        {
                            return;
                        }
                        if (ChkRev.Checked == true && txtRevisionReason.Text == "")
                        {
                            MessageBox.Show("Revision Reason Should Be Must", SW.strCompanyName);
                            txtRevisionReason.Focus();
                            return;
                        }


                        StrAction = "Update";

                        if (CheckPrimary() == true)
                        {
                            MessageBox.Show("First & Last Should be Primary ", SW.strCompanyName);
                            return;
                        }


                        if (check() == false)
                        {
                            MessageBox.Show("Bin Qty shouldn't be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                            return;
                        }

                        //if (Convert.ToString(flowgrid.Rows[0].Cells[14].Value) == "Both")
                        //{
                        //    MessageBox.Show("First Stage Location Should Be  Inhouse Or Subcontractor", SW.strCompanyName);
                        //    return;
                        //}

                        if (SW.ValidateForm(this))
                        {
                            if (SW.SWGridValidate(flowgrid))
                            {


                                if (DtData3.Rows.Count == 0)
                                {

                                    if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                    {
                                        ChangeRecord(StrAction);
                                        SW.SWExecuteQuery("truncate table Tbl_SubassemblyTmp");
                                    }
                                }
                                else
                                {
                                    //DataTable T1 = new DataTable();
                                    //T1 = BL.FlowDetails("FillInner", txtpartcode.Text, 0, "", "");
                                    //var InnerDt1 = from row in DtData3.AsEnumerable()
                                    //               group row by new { MaterialCode = row.Field<string>("MaterialCode") } into grp
                                    //               select new
                                    //               {
                                    //                   MaterialCode = grp.Key.MaterialCode,
                                    //                   Quantity = grp.Sum(r => r.Field<decimal>("Quantity")),
                                    //               };

                                    //DataTable T2 = new DataTable();
                                    //T2.Columns.Add("ItemCode", typeof(string));
                                    //T2.Columns.Add("Quantity", typeof(decimal));

                                    //foreach (var item in InnerDt1)
                                    //{
                                    //    T2.Rows.Add(item.MaterialCode, item.Quantity);
                                    //}
                                    //for (int i = 0; i < T2.Rows.Count; i++)
                                    //{
                                    //    String Item = T2.Rows[i]["ItemCode"].ToString();
                                    //    String Qty = T2.Rows[i]["Quantity"].ToString();
                                    //    if (T1.Rows.Count > 0)
                                    //    {
                                    //        for (int j = 0; j < T2.Rows.Count; j++)
                                    //        {
                                    //            if (Convert.ToString(Item) == Convert.ToString(T1.Rows[j]["MaterialCode"]))
                                    //            {
                                    //                if (Convert.ToDouble(Qty) != Convert.ToDouble(T1.Rows[j]["Quantity"]))
                                    //                {
                                    //                    MessageBox.Show("Item : " + Item + " Qty in BOM is " + Convert.ToDouble(T1.Rows[j]["Quantity"]).ToString() + " Qty Mismatch");
                                    //                    return;
                                    //                }
                                    //            }
                                    //        }
                                    //    }
                                    //}
                                    //if (T2.Rows.Count == T1.Rows.Count)
                                    //{
                                    //    if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                    //    {
                                    //        ChangeRecord(StrAction);
                                    //        SW.SWExecuteQuery("truncate table Tbl_SubassemblyTmp");
                                    //    }
                                    //}
                                    //else
                                    //{
                                    //    MessageBox.Show("SubAssembly items doesn't match the BOM items");
                                    //}

                                    DataTable T1 = BL.FlowDetails("FillInner", txtpartcode.Text, 0, "", "");

                                    // Group SubAssembly data
                                    var InnerDt = DtData3.AsEnumerable()
                                        .GroupBy(r => r.Field<string>("MaterialCode"))
                                        .Select(g => new
                                        {
                                            MaterialCode = g.Key,
                                            Quantity = g.Sum(x => x.Field<decimal>("Quantity"))
                                        });

                                    // Create SubAssembly table
                                    DataTable T2 = new DataTable();
                                    T2.Columns.Add("ItemCode", typeof(string));
                                    T2.Columns.Add("Quantity", typeof(decimal));

                                    foreach (var item in InnerDt)
                                    {
                                        T2.Rows.Add(item.MaterialCode, item.Quantity);
                                    }

                                    // ================= BOM VALIDATION ONLY =================
                                    foreach (DataRow bomRow in T1.Rows)
                                    {
                                        string bomItem = bomRow["MaterialCode"].ToString();
                                        decimal bomQty = Convert.ToDecimal(bomRow["Quantity"]);

                                        DataRow subRow = T2.AsEnumerable()
                                            .FirstOrDefault(r => r.Field<string>("ItemCode") == bomItem);

                                        if (subRow == null)
                                        {
                                            MessageBox.Show(
                                                "BOM Item {bomItem} not found in SubAssembly",
                                                "Validation Error",
                                                MessageBoxButtons.OK,
                                                MessageBoxIcon.Error);
                                            return;
                                        }

                                        decimal subQty = subRow.Field<decimal>("Quantity");

                                        if (bomQty != subQty)
                                        {
                                            MessageBox.Show(
                                                "Item : {bomItem}\n" + "Qty in BOM : {bomQty}\n" + "Qty in SubAssembly : {subQty}\n\n" + "Quantity Mismatch", "Validation Error",
                                                MessageBoxButtons.OK, MessageBoxIcon.Error);
                                            return;
                                        }
                                    }

                                    // ================= SAVE =================
                                    if (MessageBox.Show(
                                            "Do you want to " + StrAction + " the details?",
                                            SW.strCompanyName,
                                            MessageBoxButtons.YesNo) == DialogResult.Yes)
                                    {
                                        ChangeRecord(StrAction);
                                        SW.SWExecuteQuery("truncate table Tbl_SubassemblyTmp");
                                    }

                                }




                            }
                        }

                    }
                    else
                    {
                        MessageBox.Show(" shoule be must Finished", SW.strCompanyName);
                        return;

                    }
                }

            }

            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnCan_Click(object sender, EventArgs e)
        {
            try
            {
                if (MdlAuto.ModuleName == "Production")
                {
                    SW.SetFunctionalrights("Production", "Flow Process");
                }

                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    ChkRev.Visible = false;
                    SW.SWFormButtonStatus(this, StrAction);
                    DtData2.Rows.Clear();
                    DtData3.Rows.Clear();
                    DtData4.Rows.Clear();
                    flowgridinner.Rows.Clear();
                    GrdAssemblies.Rows.Clear();
                    GridTool.Rows.Clear();
                    flowgrid.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    InnerPanel.Visible = false;
                    InnerPanel2.Visible = false;
                    ToolPanel.Visible = false;
                    flowgrid.Visible = true;
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                    txtpartcode.Focus();
                    allow = "";
                    revfalse();
                    label26.Visible = true;
                    TxtCustomerPartNo.Visible = true;
                }
                SW.SWExecuteQuery("truncate table Tbl_SubassemblyTmp");
                SW.SWExecuteQuery("truncate table Tbl_SubassemblyTmp1");
                SW.SWExecuteQuery("truncate table Tbl_SubassemblyTmp2");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void flowgrid_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(flowgrid);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void flowgridinner_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(flowgridinner);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void flowgrid_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (MdlAuto.BomApprove == 0)
                {
                    if (flowgrid.CurrentCell.ColumnIndex == 0 && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                    {
                        if (flowgrid.RowCount > 1)
                        {
                            if (flowgrid.CurrentCell.RowIndex != 0)
                            {
                                int RowCount = flowgrid.CurrentCell.RowIndex;
                                allow = Convert.ToString(flowgrid.Rows[RowCount - 1].Cells[3].Value);
                            }
                        }
                        if (allow == "SemiFinished" || allow == "" || allow == null)
                        {
                            flowgrid.CurrentRow.ReadOnly = false;
                            Callsearch("OperNo");
                            FrmView FrmV = new FrmView(this, "Flow");
                            FrmV.Show(this);
                        }
                    }
                    if (flowgrid.CurrentCell.ColumnIndex == 22)
                    {
                        flowgrid.CurrentRow.ReadOnly = false;
                        Callsearch("WorkCenter");
                        FrmView FrmV = new FrmView(this, "Flow");
                        FrmV.Show(this);
                    }
                    if (flowgrid.CurrentCell.ColumnIndex == 30)
                    {
                        flowgrid.CurrentRow.ReadOnly = false;
                        Callsearch("RHItem");
                        FrmView FrmV = new FrmView(this, "Flow");
                        FrmV.Show(this);
                    }
                }
                if (flowgrid.RowCount > 1)
                {
                    flowgrid.CurrentRow.Cells[31].ReadOnly = true;
                }
                else
                {
                    flowgrid.CurrentRow.Cells[31].ReadOnly = false;
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TpFlowProcess_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {



                if (TpFlowProcess.SelectedTab.Text == "Edit")
                {

                    SW.SWCntrlsClear(this);
                    flowgrid.Rows.Clear();
                    StrAction = "Save";
                    FillGrid();
                    StrAction = "Cancel";
                    ChkRev.Visible = false;
                    revfalse();
                    if (MdlAuto.ModuleName == "Production")
                    {
                        SW.SetFunctionalrights("Production", "Flow Process");
                    }

                    SW.SWFormButtonStatus(this, "Cancel");
                    SW.SWExecuteQuery("truncate table Tbl_SubassemblyTmp");
                    SW.SWExecuteQuery("truncate table Tbl_SubassemblyTmp1");
                    SW.SWExecuteQuery("truncate table Tbl_SubassemblyTmp2");
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        SW.SWCntrlsClear(this);
                        flowgrid.Rows.Clear();
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        allow = "";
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

        private void TxtSpartCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("FlowPartNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Flow");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSpartCode_Enter(object sender, EventArgs e)
        {
            try
            {
                LblEditF1.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSpartCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("FlowPartNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Flow");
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

        private void TxtSpartCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("FlowPartNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Flow");
                    FrmV.Show(this);
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSpartCode_Leave(object sender, EventArgs e)
        {
            try
            {
                LblEditF1.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSpartCode_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSpartCode.Text != "")
                {
                    //GrdSFlowProcess.Rows.Clear();
                    DataTable Dt = new DataTable();
                    Dt = BL.FlowDetails("FillGrid", FrmView.listvar, 0, "", "");

                    if (Dt.Rows.Count > 0)
                    {
                        GrdSFlowProcess.AutoGenerateColumns = false;
                        GrdSFlowProcess.DataSource = Dt;
                        SW.SWRowHeaderNo(GrdSFlowProcess);
                    }
                    else
                    {
                        GrdSFlowProcess.DataSource = Dt;
                        GrdSFlowProcess.Refresh();
                    }
                    /*for (int i = 0; i <= Dt.Rows.Count - 1; i++)
                    {
                        GrdSFlowProcess.Rows.Add();
                        GrdSFlowProcess.Rows[i].Cells[0].Value = Dt.Rows[i]["ItemCode"].ToString();
                        GrdSFlowProcess.Rows[i].Cells[1].Value = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", Convert.ToString(GrdSFlowProcess.Rows[i].Cells[0].Value));
                        GrdSFlowProcess.Rows[i].Cells[2].Value = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", Convert.ToString(GrdSFlowProcess.Rows[i].Cells[0].Value));
                        GrdSFlowProcess.Rows[i].Cells[3].Value = Dt.Rows[i]["RevNo"].ToString();
                    }*/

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
                TxtSpartCode.Clear();
                FillGrid1();
                TxtSpartCode.Focus();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void DisplayUploadTable(string Type, string PartCode, int RevNo)
        {
            DtData7.Rows.Clear();
            DataTable dt = new DataTable();
            dt = BL.FlowDetails(Type, PartCode, RevNo, "", "");
            int row = dt.Rows.Count;
            FlexDwgExcel.Rows.Count = 1;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    DtData7 = dt.Copy();

                }
            }
        }


        private void GrdSFlowProcess_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdSFlowProcess.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdSFlowProcess.CurrentCell.ColumnIndex == 4)
                    {
                        if (MdlAuto.ModuleName == "Production")
                        {
                            SW.SetFunctionalrights("Production", "Flow Process");
                        }

                        //frmFlowProcess_Activated("", e);
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        txtpartcode.Text = Convert.ToString(GrdSFlowProcess.CurrentRow.Cells[0].Value);
                        txtpartname.Text = Convert.ToString(GrdSFlowProcess.CurrentRow.Cells[1].Value);
                        TxtCustomerPartNo.Text = Convert.ToString(GrdSFlowProcess.CurrentRow.Cells[2].Value);
                        DisplayHeaderTable("SelectHd", txtpartcode.Text, Convert.ToInt32(GrdSFlowProcess.CurrentRow.Cells[3].Value));
                        DisplayDtTable("SelectDt", txtpartcode.Text, Convert.ToInt32(GrdSFlowProcess.CurrentRow.Cells[3].Value));
                        DisplayInner("SelectInner", txtpartcode.Text, Convert.ToInt32(GrdSFlowProcess.CurrentRow.Cells[3].Value));
                        DisplayInnerSetup("SelectInnerSetup", txtpartcode.Text, Convert.ToInt32(GrdSFlowProcess.CurrentRow.Cells[3].Value));
                        DisplayInnerAssem("SelectAssem", txtpartcode.Text, Convert.ToInt32(GrdSFlowProcess.CurrentRow.Cells[3].Value));
                        DisplayInnerTool("SelectTool", txtpartcode.Text, Convert.ToInt32(GrdSFlowProcess.CurrentRow.Cells[3].Value));
                        DisplayUploadTable("SelectUpload", txtpartcode.Text, Convert.ToInt32(GrdSFlowProcess.CurrentRow.Cells[3].Value));
                        TpFlowProcess.SelectedTab = Add;
                        flowgrid.Focus();
                        label26.Visible = true;
                        TxtCustomerPartNo.Visible = true;
                        TxtCustomerPartNo.Enabled = false;
                        SW.SWFormButtonStatus(this, "Update");

                    }
                    else if (GrdSFlowProcess.CurrentCell.ColumnIndex == 5)
                    {
                        if (MdlAuto.ModuleName == "Production")
                        {
                            SW.SetFunctionalrights("Production", "Flow Process");
                        }

                        //frmFlowProcess_Activated("", e);
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allow", CompanyName);
                            return;
                        }
                        if (SW.ChkReverseData("This Item ", "Tbl_FlowProApproval", "ItemCode", (Convert.ToString(GrdSFlowProcess.CurrentRow.Cells[0].Value)), "RevNo", (Convert.ToString(GrdSFlowProcess.CurrentRow.Cells[3].Value)), "FlowProcess Approval") == true)
                        {

                            if (SW.ChkReverseData("This Item ", "ViwJobCard", "SubItemCode", (Convert.ToString(GrdSFlowProcess.CurrentRow.Cells[0].Value)), "ProcessRevisionNo", (Convert.ToString(GrdSFlowProcess.CurrentRow.Cells[3].Value)), "JobCard Screen") == true)
                            {

                                if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                {
                                    String StrDeleteErrorResult;
                                    txtpartcode.Text = Convert.ToString(GrdSFlowProcess.CurrentRow.Cells[0].Value);
                                    txtpartname.Text = Convert.ToString(GrdSFlowProcess.CurrentRow.Cells[1].Value);
                                    DisplayHeaderTable("SelectHd", txtpartcode.Text, Convert.ToInt32(GrdSFlowProcess.CurrentRow.Cells[3].Value));
                                    DisplayDtTable("SelectDt", txtpartcode.Text, Convert.ToInt32(GrdSFlowProcess.CurrentRow.Cells[3].Value));
                                    if (Convert.ToString(GrdSFlowProcess.CurrentRow.Cells[0].Value) != "")
                                    {
                                        for (int i = 0; i < flowgrid.RowCount - 1; i++)
                                        {
                                            if (Convert.ToString(flowgrid.Rows[i].Cells[19].Value) != "")
                                            {
                                                if (txtCustRev.Text == "")
                                                {
                                                    txtCustRev.Text = "0";
                                                }

                                                string sp1 = Convert.ToString(flowgrid.Rows[i].Cells[19].Value);
                                                string[] sps1;
                                                sps1 = sp1.Split(".".ToCharArray());
                                                string fileName = txtpartcode.Text + Convert.ToString(Convert.ToString(flowgrid.Rows[i].Cells[7].Value) + txtCustRev.Text);
                                                //+ FileExtension;
                                                string ExsitFile = System.IO.Path.GetDirectoryName(System.Reflection.Assembly.GetExecutingAssembly().Location) + "\\FlowProcessDrawingNo\\" + fileName + "." + sps1.Last();
                                                try
                                                {
                                                    System.IO.File.Delete(ExsitFile);
                                                }
                                                catch (System.IO.IOException e1)
                                                {
                                                    Console.WriteLine(e1.Message);
                                                    return;
                                                }
                                            }
                                        }


                                    }

                                    DataTable DeleteDtData = new DataTable();
                                    DeleteDtData = BL.FlowDetails("Delete", Convert.ToString(GrdSFlowProcess.CurrentRow.Cells[0].Value), Convert.ToInt32(GrdSFlowProcess.CurrentRow.Cells[3].Value), "", "");
                                    StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                    if (StrDeleteErrorResult == "547")
                                    {
                                        MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                    }
                                    else if (StrDeleteErrorResult == "No Error")
                                    {
                                        MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                        TxtSpartCode.Clear();
                                        FillGrid();
                                        flowgrid.Rows.Clear();
                                        SW.SWCntrlsClear(this);
                                        BtnSubmit.Text = "&Submit";
                                        StrAction = "Save";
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

        private void GrdSFlowProcess_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSFlowProcess);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSFlowProcess_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSFlowProcess);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void frmFlowProcess_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                //  Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAdmin", "Parent", "Flow Process", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "1";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                // Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAdmin", "Parent", "Flow Process", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp1 == "")
                {
                    MdlAuto.StrDelete = "1";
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


        private void DisplayBomDetailshd()
        {
            DataTable DT = new DataTable();
            DT = BL.FlowProApprovalSelect("FillFlowProcess", MdlAuto.BomPart, MdlAuto.RevNo, "", "");
            if (DT.Rows.Count > 0)
            {
                txtpartcode.Text = DT.Rows[0]["ItemCode"].ToString();
                txtpartname.Text = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", txtpartcode.Text);
                TxtDrawingNo.Text = DT.Rows[0]["DrawingNo"].ToString();
                txtCustRev.Text = MdlAuto.RevNo.ToString();
                txtRevisionReason.Text = DT.Rows[0]["RevReason"].ToString();
                if (DT.Rows[0]["RevDate"].ToString() != "")
                {
                    txtRevDt.Text = Convert.ToString(Convert.ToDateTime(DT.Rows[0]["RevDate"].ToString()).ToString("dd/MM/yyyy"));
                }
                else
                {
                    txtRevDt.Text = "";
                }
                if (txtCustRev.Text == "0")
                {
                    ChkRev.Checked = false;
                    txtRevDt.Visible = false;
                    txtRevisionReason.Visible = false;
                    txtCustRev.Visible = false;
                    DTP1.Visible = false;
                    label7.Visible = false;
                    lbldate.Visible = false;
                    LblRevNo.Visible = false;
                    lblRevReason.Visible = false;
                    LblRevDate.Visible = false;
                }
                else
                {
                    ChkRev.Checked = true;
                    txtRevDt.Visible = true;
                    txtRevisionReason.Visible = true;
                    txtCustRev.Visible = true;
                    DTP1.Visible = true;
                    label7.Visible = true;
                    lbldate.Visible = true;
                    LblRevNo.Visible = true;
                    lblRevReason.Visible = true;
                    LblRevDate.Visible = true;

                }
            }
        }



        private void DisplayBomDetailsDt()
        {

            DataTable DT = new DataTable();
            DT = BL.FlowProApprovalSelect("FillFlowProcess", MdlAuto.BomPart, MdlAuto.RevNo, "", "");
            if (DT.Rows.Count > 0)
            {

                flowgrid.Rows.Clear();


                for (int i = 0; i <= DT.Rows.Count - 1; i++)
                {
                    flowgrid.Rows.Add();
                    flowgrid.Rows[i].Cells[0].Value = DT.Rows[i]["OpCode"].ToString();
                    flowgrid.Rows[i].Cells[1].Value = SW.SWGet_Name("OperationName", "Tbl_Operation", "OperationCode", Convert.ToString(flowgrid.Rows[i].Cells[0].Value));
                    flowgrid.Rows[i].Cells[2].Value = DT.Rows[i]["OpCategory"].ToString();
                    flowgrid.Rows[i].Cells[3].Value = DT.Rows[i]["Status"].ToString();
                    flowgrid.Rows[i].Cells[4].Value = DT.Rows[i]["DrawNo"].ToString();
                    flowgrid.Rows[i].Cells[7].Value = DT.Rows[i]["RetItemCode"].ToString();
                    flowgrid.Rows[i].Cells[8].Value = DT.Rows[i]["RetItemName"].ToString();
                    if (Convert.ToString(DT.Rows[i]["InprocessInspection"]).ToString() == "1")
                    {
                        flowgrid.Rows[i].Cells[10].Value = true;
                    }
                    else
                    {
                        flowgrid.Rows[i].Cells[10].Value = false;
                    }
                    flowgrid.Rows[i].Cells[14].Value = DT.Rows[i]["SetupTime"].ToString();
                    flowgrid.Rows[i].Cells[15].Value = DT.Rows[i]["Weight"].ToString();
                    flowgrid.Rows[i].Cells[16].Value = DT.Rows[i]["Location"].ToString();
                    flowgrid.Rows[i].Cells[17].Value = DT.Rows[i]["Wiprate"].ToString();
                    flowgrid.Rows[i].Cells[19].Value = DT.Rows[i]["DrawingNoPath"].ToString();
                    ChkRev.Visible = true;

                }
            }

        }

        private void flowgrid_CellBeginEdit(object sender, DataGridViewCellCancelEventArgs e)
        {
            if (MdlAuto.BomApprove == 1)
            {
                e.Cancel = true;
            }
        }

        private void BtnGet_Click(object sender, EventArgs e)
        {
            DataTable DS = new DataTable();
            DS = BL.FlowDetails("SelectDt", TxtRepeatPart.Text, 0, "", "");
            int row = DS.Rows.Count;
            if (row > 0)
            {
                flowgrid.Rows.Clear();
                for (int i = 0; i < row; i++)
                {
                    flowgrid.Rows.Add();
                    flowgrid.Rows[i].Cells[0].Value = DS.Rows[i]["OpCode"].ToString();
                    flowgrid.Rows[i].Cells[1].Value = SW.SWGet_Name("OperationName", "Tbl_Operation", "OperationCode", DS.Rows[i]["OpCode"].ToString());
                    flowgrid.Rows[i].Cells[2].Value = DS.Rows[i]["OpCategory"].ToString();
                    flowgrid.Rows[i].Cells[3].Value = DS.Rows[i]["Status"].ToString();
                    flowgrid.Rows[i].Cells[4].Value = DS.Rows[i]["DrawNo"].ToString();
                    //flowgrid.Rows[i].Cells[5].Value = DS.Rows[i]["RetItemCode"].ToString();
                    //flowgrid.Rows[i].Cells[6].Value = DS.Rows[i]["RetItemName"].ToString();                    
                    flowgrid.Rows[i].Cells[10].Value = (DS.Rows[i]["InprocessInspection"].ToString() == "0") ? false : true;
                    flowgrid.Rows[i].Cells[14].Value = DS.Rows[i]["SetupTime"].ToString();
                    flowgrid.Rows[i].Cells[15].Value = DS.Rows[i]["Weight"].ToString();
                    flowgrid.Rows[i].Cells[16].Value = DS.Rows[i]["Location"].ToString();
                    flowgrid.Rows[i].Cells[17].Value = DS.Rows[i]["Wiprate"].ToString();
                }
                allow = "Finished";
            }
        }

        private void TxtRepeatPart_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("RepeatPart");
                FrmView FrmV = new FrmView(this, "Flow");
                FrmV.Show(this);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtRepeatPart_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if ((StrAction == "Save") && e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("RepeatPart");
                        FrmView FrmV = new FrmView(this, "Flow");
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
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtRepeatPart_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                Callsearch("RepeatPart");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Flow");
                FrmV.Show(this);
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void ChkRepeated_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkRepeated.Checked == true)
            {
                TxtRepeatPart.Visible = true;
                BtnGet.Visible = true;
            }
            else
            {
                TxtRepeatPart.Visible = false;
                BtnGet.Visible = false;
            }
        }

        private void FileCopy1(string filepath, string Item)
        {
            try
            {

                DataSet DS = new DataSet();
                DS = BL.Salessettingscreen("Selecthd", "");
                int row = DS.Tables[0].Rows.Count;
                if (row > 0)
                {
                    if (Convert.ToString(DS.Tables[0].Rows[0]["AttchDoc"]) == "1")
                    {
                        if (Convert.ToString(filepath) != "")
                        {
                            string com = txtpartcode.Text;
                            string sp = filepath;
                            string[] sps;
                            sps = sp.Split(".".ToCharArray());
                            if (txtCustRev.Text == "")
                            {
                                txtCustRev.Text = "0";
                            }
                            string fileName = com + Convert.ToString(Convert.ToString(Item) + txtCustRev.Text);
                            //       +FileExtension;
                            string sourcePath = filepath;
                            string targetPath = MdlAuto.IMAGEPATH;
                            string sourceFile = System.IO.Path.Combine(sourcePath);
                            UplodeFile = System.IO.Path.Combine(sourcePath);
                            string destFile = System.IO.Path.Combine(targetPath, fileName + "." + sps.Last());
                            if (!System.IO.Directory.Exists(targetPath))
                            {
                                System.IO.Directory.CreateDirectory(targetPath);
                            }
                            UplodeFile = destFile;
                            string ExsitFile = MdlAuto.IMAGEPATH + fileName + "." + sps.Last();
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
                    else
                    {
                        if (Convert.ToString(filepath) != "")
                        {
                            string com = txtpartcode.Text;
                            string sp = filepath;
                            string[] sps;
                            sps = sp.Split(".".ToCharArray());
                            if (txtCustRev.Text == "")
                            {
                                txtCustRev.Text = "0";
                            }
                            string fileName = com + Convert.ToString(Convert.ToString(Item) + txtCustRev.Text);
                            //       +FileExtension;
                            string sourcePath = filepath;
                            string targetPath = System.IO.Path.GetDirectoryName(System.Reflection.Assembly.GetExecutingAssembly().Location) + "\\FlowProcessDrawingNo";

                            string sourceFile = System.IO.Path.Combine(sourcePath);
                            UplodeFile = System.IO.Path.Combine(sourcePath);
                            string destFile = System.IO.Path.Combine(targetPath, fileName + "." + sps.Last());

                            if (!System.IO.Directory.Exists(targetPath))
                            {
                                System.IO.Directory.CreateDirectory(targetPath);
                            }
                            UplodeFile = destFile;
                            // flowgrid.Rows[i].Cells[18].Value = UplodeFile;
                            string ExsitFile = System.IO.Path.GetDirectoryName(System.Reflection.Assembly.GetExecutingAssembly().Location) + "\\FlowProcessDrawingNo\\" + fileName + "." + sps.Last();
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
                }
                else
                {

                    if (Convert.ToString(filepath) != "")
                    {
                        string com = txtpartcode.Text;
                        string sp = filepath;
                        string[] sps;
                        sps = sp.Split(".".ToCharArray());
                        if (txtCustRev.Text == "")
                        {
                            txtCustRev.Text = "0";
                        }
                        string fileName = com + Convert.ToString(Convert.ToString(Item) + txtCustRev.Text);
                        //       +FileExtension;
                        string sourcePath = filepath;
                        string targetPath = System.IO.Path.GetDirectoryName(System.Reflection.Assembly.GetExecutingAssembly().Location) + "\\FlowProcessDrawingNo";

                        string sourceFile = System.IO.Path.Combine(sourcePath);
                        UplodeFile = System.IO.Path.Combine(sourcePath);
                        string destFile = System.IO.Path.Combine(targetPath, fileName + "." + sps.Last());

                        if (!System.IO.Directory.Exists(targetPath))
                        {
                            System.IO.Directory.CreateDirectory(targetPath);
                        }
                        UplodeFile = destFile;
                        // flowgrid.Rows[i].Cells[18].Value = UplodeFile;
                        string ExsitFile = System.IO.Path.GetDirectoryName(System.Reflection.Assembly.GetExecutingAssembly().Location) + "\\FlowProcessDrawingNo\\" + fileName + "." + sps.Last();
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

            }
            catch (System.IO.IOException e)
            {
                Console.WriteLine(e.Message);
                return;
            }
        }
        private bool CheckPrimary()
        {
            bool BoolFlag = true;
            int i = flowgrid.RowCount - 2;
            if (Convert.ToString(flowgrid.Rows[0].Cells[2].Value) != "")
            {
                if (Convert.ToString(flowgrid.Rows[0].Cells[2].Value) == "Primary")
                {
                    if (Convert.ToString(flowgrid.Rows[i].Cells[2].Value) == "Primary")
                    {
                        BoolFlag = false;
                    }
                }
            }
            return BoolFlag;
        }

        private void BtnBrowse_Click(object sender, EventArgs e)
        {
            if (Convert.ToString(txtpartcode.Text) != "")
            {
                DialogResult result = openFileDialog1.ShowDialog(); // Show the dialog.
                if (result == DialogResult.OK) // Test result.
                {
                    string file = openFileDialog1.FileName;
                    String filename = DialogResult.ToString();
                    TxtDrawing.Text = file;
                    FileExtension = Path.GetExtension(Convert.ToString(TxtDrawing.Text));
                }
            }
        }

        private void BtnPreview_Click(object sender, EventArgs e)
        {
            if (Convert.ToString(txtpartcode.Text) != "")
            {
                if (Convert.ToString(TxtDrawing.Text) != "")
                {
                    DataSet DS = new DataSet();
                    DS = BL.Salessettingscreen("Selecthd", "");
                    int row = DS.Tables[0].Rows.Count;
                    if (row > 0)
                    {
                        if (Convert.ToString(DS.Tables[0].Rows[0]["AttchDoc"]) == "1")
                        {
                            if (Convert.ToString(TxtDrawing.Text) != "")
                            {
                                string PAth = Convert.ToString(TxtDrawing.Text);
                                string targetURL = "http:" + PAth;
                                System.Diagnostics.Process.Start(targetURL);
                                //System.Diagnostics.Process.Start(Convert.ToString(GrdFeasibilityRev.CurrentRow.Cells[4].Value));
                            }
                        }
                        else
                        {
                            System.Diagnostics.Process.Start(Convert.ToString(TxtDrawing.Text));
                        }
                    }
                    else
                    {
                        System.Diagnostics.Process.Start(Convert.ToString(TxtDrawing.Text));
                    }

                }
            }
        }

        private void BtnUpload_Click(object sender, EventArgs e)
        {
            if (TxtDrawing.Text != "")
            {
                //Blayer BL = new Blayer();
                //System.Data.DataSet DtAllocate = new System.Data.DataSet();
                //System.IO.FileInfo VarFile = new System.IO.FileInfo(TxtDrawing.Text);
                //FileExtension = Path.GetExtension(Convert.ToString(TxtDrawing.Text));
                //string StrFolderPath = Path.GetDirectoryName(Application.ExecutablePath) + "\\FlowProcessDrawingNo\\";
                //string StrFileName = txtpartcode.Text;
                //File.Copy(TxtDrawing.Text, StrFolderPath + StrFileName + FileExtension);
                //DrawingPath = StrFolderPath + StrFileName;
                String Path = Convert.ToString(TxtDrawing.Text);
                string item = Convert.ToString(txtpartcode.Text);
                FileCopy2(Path, item);
                TxtDrawing.Text = Convert.ToString(UplodeFile);
                MessageBox.Show("File Uploaded Successfully", SW.strCompanyName);
            }
        }

        private void FileCopy2(string filepath, string Item)
        {
            try
            {
                DataSet DS = new DataSet();
                DS = BL.Salessettingscreen("Selecthd", "");
                int row = DS.Tables[0].Rows.Count;
                if (row > 0)
                {
                    if (Convert.ToString(DS.Tables[0].Rows[0]["AttchDoc"]) == "1")
                    {
                        if (Convert.ToString(filepath) != "")
                        {
                            string com = txtpartcode.Text;
                            string sp = filepath;
                            string[] sps;
                            sps = sp.Split(".".ToCharArray());
                            if (txtCustRev.Text == "")
                            {
                                txtCustRev.Text = "0";
                            }
                            string fileName = com + Convert.ToString(txtCustRev.Text);

                            string sourcePath = filepath;
                            string targetPath = MdlAuto.IMAGEPATH;
                            string sourceFile = System.IO.Path.Combine(sourcePath);
                            UplodeFile = System.IO.Path.Combine(sourcePath);
                            string destFile = System.IO.Path.Combine(targetPath, fileName + "." + sps.Last());
                            if (!System.IO.Directory.Exists(targetPath))
                            {
                                System.IO.Directory.CreateDirectory(targetPath);
                            }
                            UplodeFile = destFile;
                            string ExsitFile = MdlAuto.IMAGEPATH + fileName + "." + sps.Last();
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
                    else
                    {
                        if (Convert.ToString(filepath) != "")
                        {
                            string com = txtpartcode.Text;
                            string sp = filepath;
                            string[] sps;
                            sps = sp.Split(".".ToCharArray());
                            if (txtCustRev.Text == "")
                            {
                                txtCustRev.Text = "0";
                            }
                            string fileName = com + Convert.ToString(txtCustRev.Text);

                            string sourcePath = filepath;
                            string targetPath = System.IO.Path.GetDirectoryName(System.Reflection.Assembly.GetExecutingAssembly().Location) + "\\FlowProcessDrawingNo";

                            string sourceFile = System.IO.Path.Combine(sourcePath);
                            UplodeFile = System.IO.Path.Combine(sourcePath);
                            string destFile = System.IO.Path.Combine(targetPath, fileName + "." + sps.Last());

                            if (!System.IO.Directory.Exists(targetPath))
                            {
                                System.IO.Directory.CreateDirectory(targetPath);
                            }
                            UplodeFile = destFile;

                            string ExsitFile = System.IO.Path.GetDirectoryName(System.Reflection.Assembly.GetExecutingAssembly().Location) + "\\FlowProcessDrawingNo\\" + fileName + "." + sps.Last();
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
                }
                else
                {

                    if (Convert.ToString(filepath) != "")
                    {
                        string com = txtpartcode.Text;
                        string sp = filepath;
                        string[] sps;
                        sps = sp.Split(".".ToCharArray());
                        if (txtCustRev.Text == "")
                        {
                            txtCustRev.Text = "0";
                        }
                        string fileName = com + Convert.ToString(txtCustRev.Text);

                        string sourcePath = filepath;
                        string targetPath = System.IO.Path.GetDirectoryName(System.Reflection.Assembly.GetExecutingAssembly().Location) + "\\FlowProcessDrawingNo";

                        string sourceFile = System.IO.Path.Combine(sourcePath);
                        UplodeFile = System.IO.Path.Combine(sourcePath);
                        string destFile = System.IO.Path.Combine(targetPath, fileName + "." + sps.Last());

                        if (!System.IO.Directory.Exists(targetPath))
                        {
                            System.IO.Directory.CreateDirectory(targetPath);
                        }
                        UplodeFile = destFile;

                        string ExsitFile = System.IO.Path.GetDirectoryName(System.Reflection.Assembly.GetExecutingAssembly().Location) + "\\FlowProcessDrawingNo\\" + fileName + "." + sps.Last();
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
            }
            catch (System.IO.IOException e)
            {
                Console.WriteLine(e.Message);
                return;
            }
        }

        private void TxtFlowItem_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Flow");
                FrmView FrmV = new FrmView(this, "Flow");
                FrmV.Show(this);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtFlowItem_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if ((StrAction == "Save") && e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Flow");
                        FrmView FrmV = new FrmView(this, "Flow");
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
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtFlowItem_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                Callsearch("Flow");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Flow");
                FrmV.Show(this);
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void BtnFlow_Click(object sender, EventArgs e)
        {

            try
            {
                flowgridinner.Rows.Clear();
                DataTable Dt = new DataTable();
                Dt = BL.SelectFlowInner("FlowFill", TxtFlowItem.Text, TxtOpCode.Text, "", 0);
                if (Dt.Rows.Count > 0)
                {
                    for (int i = 0; i <= Dt.Rows.Count - 1; i++)
                    {
                        flowgridinner.Rows.Add();
                        flowgridinner.Rows[i].Cells[0].Value = Dt.Rows[i]["Type"].ToString();
                        flowgridinner.Rows[i].Cells[1].Value = Dt.Rows[i]["Characters"].ToString();
                        flowgridinner.Rows[i].Cells[2].Value = Dt.Rows[i]["Specification"].ToString();
                        flowgridinner.Rows[i].Cells[3].Value = Dt.Rows[i]["TMinSign"].ToString();
                        flowgridinner.Rows[i].Cells[4].Value = Dt.Rows[i]["TolMinimum"].ToString();
                        flowgridinner.Rows[i].Cells[5].Value = Dt.Rows[i]["TMaxSign"].ToString();
                        flowgridinner.Rows[i].Cells[6].Value = Dt.Rows[i]["TolMaximum"].ToString();
                        flowgridinner.Rows[i].Cells[7].Value = Dt.Rows[i]["Classification"].ToString();
                        flowgridinner.Rows[i].Cells[8].Value = Dt.Rows[i]["MethOfCheck"].ToString();
                    }
                }
                BtnFlow.Enabled = false;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }


        }

        private void TxtFlowItem_TextChanged(object sender, EventArgs e)
        {
            if (TxtFlowItem.Text == "")
            {
                BtnFlow.Enabled = false;
            }
            else
            {
                BtnFlow.Enabled = true;
            }
        }

        private void flowgrid_Validated(object sender, EventArgs e)
        {
            finalallow = "";

            for (int i = 0; i < flowgrid.RowCount - 1; i++)
            {

                String Binreqired = Convert.ToString(flowgrid.Rows[i].Cells[25].Value);
                //String BinQty = Convert.ToString(flowgrid.Rows[i].Cells[25].Value);
                //String chkBinRequired;

                if ((Convert.ToString(flowgrid.Rows[i].Cells[3].Value) == "Finished") && (finalallow == "Finished"))
                {
                    finalallow = "Finished";
                    allow = "SemiFinished";
                }
                if (Convert.ToString(flowgrid.CurrentRow.Cells[3].Value) == "Finished")
                {
                    finalallow = "Finished";
                    allow = "Finished";

                }


                if (Binreqired == "True")
                {
                    flowgrid.Rows[i].Cells[26].ReadOnly = true;
                }
                else
                {
                    flowgrid.Rows[i].Cells[26].ReadOnly = false;
                }
            }
        }

        private void flowgridinner_CellDoubleClick_1(object sender, DataGridViewCellEventArgs e)
        {

        }

        private void GrdSetupParameters_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdSetupParameters.CurrentCell.ColumnIndex == 1)
                {
                    Callsearch("Character1");
                    FrmView FrmV = new FrmView(this, "Flow");
                    FrmV.Show(this);
                }
                else if (GrdSetupParameters.CurrentCell.ColumnIndex == 8)
                {
                    Callsearch("MethodCheck1");
                    FrmView FrmV = new FrmView(this, "Flow");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSetupParameters_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdSetupParameters.CurrentCell.ColumnIndex == 1)
                {
                    label3.Visible = true;
                }
                else if (GrdSetupParameters.CurrentCell.ColumnIndex == 8)
                {
                    label3.Visible = true;
                }
                if (GrdSetupParameters.RowCount > 1)
                {
                    label18.Visible = true;
                }
                else
                {
                    label18.Visible = false;
                }
                label16.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSetupParameters_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdSetupParameters.RowCount > 1)
                {
                    label18.Visible = true;
                }
                else
                {
                    label18.Visible = false;
                }
                label16.Visible = false;
                label3.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSetupParameters_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdSetupParameters, 0, 13);
                }
                if (e.KeyCode == Keys.F1)
                {
                    if (GrdSetupParameters.CurrentCell.ColumnIndex == 1)
                    {
                        Callsearch("Character1");
                        FrmView FrmV = new FrmView(this, "Flow");
                        FrmV.Show(this);
                    }
                    else if (GrdSetupParameters.CurrentCell.ColumnIndex == 8)
                    {
                        Callsearch("MethodCheck1");
                        FrmView FrmV = new FrmView(this, "Flow");
                        FrmV.Show(this);
                    }
                }
                else if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdSetupParameters.Rows.Insert(GrdSetupParameters.CurrentRow.Index, DataGrid);
                }
                if (e.KeyCode == Keys.F2)
                {
                    SW.STRowDelete(GrdSetupParameters);
                    InnerDataDelF2(DtData5, Convert.ToString(GrdSetupParameters.CurrentRow.Cells[0].Value), Convert.ToString(GrdSetupParameters.CurrentRow.Cells[7].Value));
                }
                SW.SWRowHeaderNo(GrdSetupParameters);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void GrdSetupParameters_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSetupParameters);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void GrdSetupParameters_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSetupParameters);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void BtnSetupOk_Click(object sender, EventArgs e)
        {
            try
            {
                DataTable_Read5();
                groupBox1.Visible = true;
                groupBox2.Visible = true;
                flowgrid.Visible = true;
                PnlSetUp.Visible = false;
                InnerPanel.Visible = false;
                MainVisibleStatus("Enable");
                ChkRev.Visible = false;
                LblRevNo.Visible = false;
                LblRevDate.Visible = false;
                lblRevReason.Visible = false;
                LblEffDate.Visible = false;
                txtCustRev.Visible = false;
                txtRevDt.Visible = false;
                txtRevisionReason.Visible = false;
                TxtEffDate.Visible = false;
                DTP1.Visible = false;
                DTP2.Visible = false;
                LblS5.Visible = false;
                LblS6.Visible = false;
                if (StrAction == "Update")
                {
                    ChkRev.Visible = true;
                    if (ChkRev.Checked == true)
                    {
                        LblRevNo.Visible = true;
                        LblRevDate.Visible = true;
                        lblRevReason.Visible = true;
                        LblEffDate.Visible = true;
                        txtCustRev.Visible = true;
                        txtRevDt.Visible = true;
                        txtRevisionReason.Visible = true;
                        TxtEffDate.Visible = true;
                        DTP1.Visible = true;
                        DTP2.Visible = true;
                        LblS5.Visible = true;
                        LblS6.Visible = true;
                    }
                    else
                    {
                        LblRevNo.Visible = false;
                        LblRevDate.Visible = false;
                        lblRevReason.Visible = false;
                        LblEffDate.Visible = false;
                        txtCustRev.Visible = false;
                        txtRevDt.Visible = false;
                        txtRevisionReason.Visible = false;
                        TxtEffDate.Visible = false;
                        DTP1.Visible = false;
                        DTP2.Visible = false;
                        LblS5.Visible = false;
                        LblS6.Visible = false;
                    }
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void BtnSetupCancel_Click(object sender, EventArgs e)
        {
            try
            {
                PnlSetUp.Visible = false;
                MainVisibleStatus("Enable");
                groupBox1.Visible = true;
                groupBox2.Visible = true;
                GrdSetupParameters.Rows.Clear();
                ChkRev.Visible = false;
                LblRevNo.Visible = false;
                LblRevDate.Visible = false;
                lblRevReason.Visible = false;
                LblEffDate.Visible = false;
                txtCustRev.Visible = false;
                txtRevDt.Visible = false;
                txtRevisionReason.Visible = false;
                TxtEffDate.Visible = false;
                DTP1.Visible = false;
                DTP2.Visible = false;
                LblS5.Visible = false;
                LblS6.Visible = false;
                if (StrAction == "Update")
                {
                    ChkRev.Visible = true;
                    if (ChkRev.Checked == true)
                    {
                        LblRevNo.Visible = true;
                        LblRevDate.Visible = true;
                        lblRevReason.Visible = true;
                        LblEffDate.Visible = true;
                        txtCustRev.Visible = true;
                        txtRevDt.Visible = true;
                        txtRevisionReason.Visible = true;
                        TxtEffDate.Visible = true;
                        DTP1.Visible = true;
                        DTP2.Visible = true;
                        LblS5.Visible = true;
                        LblS6.Visible = true;
                    }
                    else
                    {
                        LblRevNo.Visible = false;
                        LblRevDate.Visible = false;
                        lblRevReason.Visible = false;
                        LblEffDate.Visible = false;
                        txtCustRev.Visible = false;
                        txtRevDt.Visible = false;
                        txtRevisionReason.Visible = false;
                        TxtEffDate.Visible = false;
                        DTP1.Visible = false;
                        DTP2.Visible = false;
                        LblS5.Visible = false;
                        LblS6.Visible = false;
                    }
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void flowgrid_DataError(object sender, DataGridViewDataErrorEventArgs e)
        {
            e.ThrowException = false;
        }

        private void flowgrid_MouseClick(object sender, MouseEventArgs e)
        {
            if (flowgrid.RowCount > 1)
            {
                if (flowgrid.CurrentRow.Index == 0)
                {
                    flowgrid.CurrentRow.Cells[31].ReadOnly = false;
                }
                else
                {
                    flowgrid.CurrentRow.Cells[31].ReadOnly = true;
                }
            }
        }

        private void TxtScrapCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("ScrapCode");
                FrmView FrmV = new FrmView(this, "Flow");
                FrmV.Show(this);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtScrapCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if ((StrAction == "Save") && e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("ScrapCode");
                        FrmView FrmV = new FrmView(this, "Flow");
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
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtScrapCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                Callsearch("ScrapCode");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Flow");
                FrmV.Show(this);
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtScrapCode_Leave(object sender, EventArgs e)
        {
            label25.Visible = false;
        }

        private void TxtScrapCode_Enter(object sender, EventArgs e)
        {
            try
            {
                label25.Visible = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }

        }

        private void GrdAssemblies_CellMouseLeave(object sender, DataGridViewCellEventArgs e)
        {

        }

        private void GrdAssemblies_CellEndEdit(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                SubAssembly_Val();
            }
            catch
            {
            }
        }

        private void GrdAssemblies_Leave(object sender, EventArgs e)
        {
            try
            {
                SubAssembly_Val();
            }
            catch
            {
            }
        }

        private void FlexDwgExcel_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F2)
            {
                if (FlexDwgExcel.Rows.Count > 1)
                {
                    SW.C1RowDelete(FlexDwgExcel);
                    //SW.SWRowHeaderNocomp(FlexUpload);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(FlexDwgExcel);
                //SW.SWRowHeaderNocomp(FlexUpload);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FlexDwgExcel, FlexDwgExcel.Cols.Count, 13);
            }
        }

        private void FillInnerGrid(DataTable DataTab, string st)
        {
            try
            {


                string str = null;
                str = DataTab.ToString();
                if (st == "DtData7")
                {
                    FlexDwgExcel.Rows.Count = 1;
                    int inti = 0;
                    int intj = 0;
                    intj = DataTab.Rows.Count;
                    int intr = 0;
                    intr = 0;
                    for (inti = 0; inti <= intj - 1; inti++)
                    {
                        if (((DtData7.Rows[inti]["PartCode"].ToString() == txtpartcode.Text)))
                        {
                            FlexDwgExcel.Rows.Count += 1;
                            FlexDwgExcel[FlexDwgExcel.Rows.Count - 1, 1] = Convert.ToString(DataTab.Rows[inti]["Type"]);
                            FlexDwgExcel[FlexDwgExcel.Rows.Count - 1, 2] = Convert.ToString(DataTab.Rows[inti]["DrawingNo"]);
                            FlexDwgExcel[FlexDwgExcel.Rows.Count - 1, 10] = Convert.ToString(DataTab.Rows[inti]["Path"]);
                            FlexDwgExcel[FlexDwgExcel.Rows.Count - 1, 3] = Convert.ToString(DataTab.Rows[inti]["DrawingRevisionNo"]);
                            if (Convert.ToString(DataTab.Rows[inti]["DrawingRevisionDate"]) != "")
                            {
                                FlexDwgExcel[FlexDwgExcel.Rows.Count - 1, 4] = Convert.ToDateTime(DataTab.Rows[inti]["DrawingRevisionDate"]).ToString("dd/MM/yyyy");
                            }
                            else
                            {
                                FlexDwgExcel[FlexDwgExcel.Rows.Count - 1, 4] = "";
                            }
                            if (Convert.ToString(DataTab.Rows[inti]["CreatedDate"]) != "")
                            {
                                FlexDwgExcel[FlexDwgExcel.Rows.Count - 1, 5] = Convert.ToDateTime(DataTab.Rows[inti]["CreatedDate"]).ToString("dd/MM/yyyy");
                            }
                            else
                            {
                                FlexDwgExcel[FlexDwgExcel.Rows.Count - 1, 5] = "";
                            }
                            //FlexDwgExcel[FlexDwgExcel.Rows.Count - 1, 3] = Convert.ToDateTime(DataTab.Rows[inti]["CreatedDate"]).ToString("dd/MM/yyyy");
                            FlexDwgExcel[FlexDwgExcel.Rows.Count - 1, 6] = Convert.ToString(DataTab.Rows[inti]["DrawingOwner"]);
                            FlexDwgExcel[FlexDwgExcel.Rows.Count - 1, 7] = Convert.ToString(DataTab.Rows[inti]["DrawingBy"]);
                            intr += 1;
                        }
                    }
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void btnatch_Click(object sender, EventArgs e)
        {
            TxtInnPartCode.Text = txtpartcode.Text;
            TxtInnEnq.Text = txtpartname.Text;
            PalExcel.Visible = true;
            FlexDwgExcel.Visible = true;
            PalExcel.BringToFront();
            FlexDwgExcel.BringToFront();

            if (BtnSubmit.Text == "&Submit")
            {
                if (DtData7.Rows.Count >= 1)
                {
                    FillInnerGrid(DtData7, "DtData7");
                    if (FlexDwgExcel.Rows.Count == 1)
                    {
                        FlexDwgExcel.Rows.Count = 1;
                        FlexDwgExcel.Rows.Count = 2;
                    }
                }
                else
                {
                    if (FlexDwgExcel.Rows.Count == 1)
                    {
                        FlexDwgExcel.Rows.Count = 1;
                        FlexDwgExcel.Rows.Count = 2;
                    }
                }
            }
            else
            {
                if (DtData7.Rows.Count >= 1)
                {
                    FillInnerGrid(DtData7, "DtData7");
                    if (FlexDwgExcel.Rows.Count == 1)
                    {
                        FlexDwgExcel.Rows.Count = 1;
                        FlexDwgExcel.Rows.Count = 2;
                    }
                }
                else
                {
                    if (FlexDwgExcel.Rows.Count == 1)
                    {
                        FlexDwgExcel.Rows.Count = 1;
                        FlexDwgExcel.Rows.Count = 2;
                    }
                }
            }
            SW.SWRowHeaderNocomp(FlexDwgExcel);
        }
        private void FileCopy(string filepath, string Item)
        {
            try
            {
                DataSet DS = new DataSet();
                DS = BL.Salessettingscreen("Selecthd", "");
                int row = DS.Tables[0].Rows.Count;
                if (row > 0)
                {
                    if (Convert.ToString(DS.Tables[0].Rows[0]["AttchDoc"]) == "1")
                    {
                        if (Convert.ToString(filepath) != "")
                        {
                            string sp = filepath;
                            string[] sps;
                            sps = sp.Split(".".ToCharArray());
                            string fileName = Item;
                            fileName = fileName.Replace("/", "-");
                            string sourcePath = filepath;
                            string targetPath = MdlAuto.IMAGEPATH;
                            string sourceFile = System.IO.Path.Combine(sourcePath);
                            UplodeFile = System.IO.Path.Combine(sourcePath);
                            string destFile = System.IO.Path.Combine(targetPath, fileName + "." + sps.Last());
                            if (!System.IO.Directory.Exists(targetPath))
                            {
                                System.IO.Directory.CreateDirectory(targetPath);
                            }
                            UplodeFile = destFile;
                            string ExsitFile = MdlAuto.IMAGEPATH + fileName + "." + sps.Last();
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
                    else
                    {
                        if (filepath != "")
                        {
                            string sp = filepath;
                            string[] sps;
                            sps = sp.Split(".".ToCharArray());
                            string fileName = Item;
                            fileName = fileName.Replace("/", "-");

                            string sourcePath = filepath;
                            string targetPath = System.IO.Path.GetDirectoryName(Application.StartupPath).Replace("bin", "") + "Attached Documents\\FLowProcess";

                            string sourceFile = System.IO.Path.Combine(sourcePath);
                            UplodeFile = System.IO.Path.Combine(sourcePath);
                            string destFile = System.IO.Path.Combine(targetPath, fileName + "." + sps.Last());

                            if (!System.IO.Directory.Exists(targetPath))
                            {
                                System.IO.Directory.CreateDirectory(targetPath);
                            }
                            UplodeFile = destFile;

                            string ExsitFile = System.IO.Path.GetDirectoryName(Application.StartupPath).Replace("bin", "") + "Attached Documents\\FLowProcess\\" + fileName + "." + sps.Last();
                            string File = System.IO.Path.GetFileName(ExsitFile);

                            //if (File == fileName + "." + sps.Last())
                            //{
                            //    try
                            //    {
                            //        System.IO.File.Delete(ExsitFile);
                            //    }
                            //    catch (IOException iox)
                            //    {
                            //        Console.WriteLine(iox.Message);
                            //    }
                            //}
                            System.IO.File.Copy(sourceFile, destFile, true);
                        }
                    }
                }
                else
                {

                    if (filepath != "")
                    {
                        string sp = filepath;
                        string[] sps;
                        sps = sp.Split(".".ToCharArray());
                        string fileName = Item;
                        fileName = fileName.Replace("/", "-");

                        string sourcePath = filepath;
                        string targetPath = System.IO.Path.GetDirectoryName(Application.StartupPath).Replace("bin", "") + "Attached Documents\\FLowProcess";

                        string sourceFile = System.IO.Path.Combine(sourcePath);
                        UplodeFile = System.IO.Path.Combine(sourcePath);
                        string destFile = System.IO.Path.Combine(targetPath, fileName + "." + sps.Last());

                        if (!System.IO.Directory.Exists(targetPath))
                        {
                            System.IO.Directory.CreateDirectory(targetPath);
                        }
                        UplodeFile = destFile;

                        string ExsitFile = System.IO.Path.GetDirectoryName(Application.StartupPath).Replace("bin", "") + "Attached Documents\\FLowProcess\\" + fileName + "." + sps.Last();
                        string File = System.IO.Path.GetFileName(ExsitFile);

                        //if (File == fileName + "." + sps.Last())
                        //{
                        //    try
                        //    {
                        //        System.IO.File.Delete(ExsitFile);
                        //    }
                        //    catch (IOException iox)
                        //    {
                        //        Console.WriteLine(iox.Message);
                        //    }
                        //}
                        System.IO.File.Copy(sourceFile, destFile, true);
                    }
                }
            }
            catch (System.IO.IOException e)
            {
                Console.WriteLine(e.Message);
                return;
            }
        }
        private void InnerDataDelUpload(DataTable DT1)
        {
            try
            {

                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        string PartCode = TxtInnPartCode.Text;
                        if ((
                            DtData7.Rows[j - 1]["PartCode"].ToString() == PartCode
                           ))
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

        private void button1_Click(object sender, EventArgs e)
        {
            for (int i = 1; i < FlexDwgExcel.Rows.Count; i++)
            {
                String Path = Convert.ToString(FlexDwgExcel[i, 10]);
                String Type = Convert.ToString(FlexDwgExcel[i, 1]);
                string item = TxtInnPartCode.Text + "-" + Type + "-" + i;
                FileCopy(Path, item);
                FlexDwgExcel[i, 10] = Convert.ToString(UplodeFile);
            }

            int SelectedRow = FlexDwgExcel.Row;
            InnerDataDelUpload(DtData7);
            DataRow DRowUpload = null;
            for (int i = 1; i < FlexDwgExcel.Rows.Count; i++)
            {
                DRow7 = DtData7.NewRow();
                DRow7["PartCode"] = txtpartcode.Text;
                DRow7["Type"] = Convert.ToString(FlexDwgExcel[i, 1]);
                DRow7["DrawingNo"] = Convert.ToString(FlexDwgExcel[i, 2]);
                DRow7["Path"] = Convert.ToString(FlexDwgExcel[i, 10]);
                DRow7["DrawingRevisionNo"] = Convert.ToString(FlexDwgExcel[i, 3]);
                // DRow7["CreatedDate"] = SW.SWDateNow();

                if (Convert.ToString(FlexDwgExcel[i, 4]) != "")
                {
                    DRow7["DrawingRevisionDate"] = Convert.ToDateTime(FlexDwgExcel[i, 4]).ToString("dd/MM/yyyy");
                }
                else
                {
                    DRow7["DrawingRevisionDate"] = SW.SWDateNow();
                }

                if (Convert.ToString(FlexDwgExcel[i, 5]) != "")
                {
                    DRow7["CreatedDate"] = Convert.ToDateTime(FlexDwgExcel[i, 5]).ToString("dd/MM/yyyy");
                }
                else
                {
                    DRow7["CreatedDate"] = SW.SWDateNow();
                }

                DRow7["DrawingOwner"] = Convert.ToString(FlexDwgExcel[i, 6]);
                DRow7["DrawingBy"] = Convert.ToString(FlexDwgExcel[i, 7]);
                DRow7["SINo"] = Convert.ToInt32(i);
                DtData7.Rows.Add(DRow7);
                DtAllocate7 = DtData7;
            }
            MessageBox.Show("File Uploaded Successfully", SW.strCompanyName);
            PalExcel.Visible = false;
        }

        private void FlexDwgExcel_Click(object sender, EventArgs e)
        {

            int selectedRow = FlexDwgExcel.Row;
            if (FlexDwgExcel.ColSel == 8)
            {
                DialogResult result = openFileDialog1.ShowDialog(); // Show the dialog.
                if (result == DialogResult.OK) // Test result.
                {
                    string file = openFileDialog1.FileName;
                    String filename = DialogResult.ToString();
                    FlexDwgExcel[selectedRow, 10] = file;
                    FileExtension = System.IO.Path.GetExtension(Convert.ToString(FlexDwgExcel[selectedRow, 10]));
                }

            }
            else if (FlexDwgExcel.ColSel == 9)
            {

                if (Convert.ToString(FlexDwgExcel[selectedRow, 10]) != "")
                {
                    DataSet DS = new DataSet();
                    DS = BL.Salessettingscreen("Selecthd", "");
                    int row = DS.Tables[0].Rows.Count;
                    if (row > 0)
                    {
                        if (Convert.ToString(DS.Tables[0].Rows[0]["AttchDoc"]) == "1")
                        {
                            if (Convert.ToString(FlexDwgExcel[selectedRow, 10]) != "")
                            {
                                string PAth = Convert.ToString(FlexDwgExcel[selectedRow, 10]);
                                string targetURL = "http:" + PAth;
                                System.Diagnostics.Process.Start(targetURL);
                                //System.Diagnostics.Process.Start(Convert.ToString(GrdFeasibilityRev.CurrentRow.Cells[4].Value));
                            }
                        }
                        else
                        {
                            System.Diagnostics.Process.Start(Convert.ToString(FlexDwgExcel[selectedRow, 10]));
                        }
                    }
                    else
                    {
                        System.Diagnostics.Process.Start(Convert.ToString(FlexDwgExcel[selectedRow, 10]));
                    }


                }
            }
        }

        private void button2_Click(object sender, EventArgs e)
        {
            PalExcel.Visible = false;
            PalExcel.SendToBack();
            FlexDwgExcel.Visible = false;
        }

        private void groupBox1_Enter(object sender, EventArgs e)
        {

        }

        private void TxtDrawing_TextChanged(object sender, EventArgs e)
        {

        }

        private void GridTool_CellEndEdit(object sender, DataGridViewCellEventArgs e)
        {

        }

        private void ChkRm_CheckedChanged(object sender, EventArgs e)
        {
            //TxtScrapCode.Clear();
            //TxtScrapName.Clear();
        }
    }
}
