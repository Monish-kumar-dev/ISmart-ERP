using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using C1.Win.C1FlexGrid;

namespace SWOT_MFG
{
    public partial class FrmOperationStageWiseReport : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        public FrmOperationStageWiseReport()
        {
            InitializeComponent();
        }

        private void FrmOperationStageWiseReport_Load(object sender, EventArgs e)
        {
            //Process();
        }
        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                //**//  
                case "Jobcard":
                    SW.SWComSearch("OperationStageCallsearch", "Jobcard", "Jobcard", TxtItemCode.Text,TxtJobcardNo.Text, "", "", "", "", "", "", "");
                    break;
                case "ItemCode":
                    SW.SWComSearch("OperationStageCallsearch", "ItemCode", "ItemCode", TxtItemCode.Text, TxtJobcardNo.Text, "", "", "", "", "", "", "");
                    break;
            }
        }
        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "Jobcard":
                    TxtJobcardNo.Text = FrmViewNew.listvar;
                    break;
                case "ItemCode":
                    TxtItemCode.Text = FrmViewNew.listvar;
                    TxtItemName.Text = SW.SWGet_Name("ItemName","Tbl_ItemHd","ItemCode",FrmViewNew.listvar);
                    break;
            }
        }
        private void Process()
        {
            DataSet DS = new DataSet();
            String JobcardNo = TxtJobcardNo.Text.Substring(0,14);
            if (TxtItemCode.Text != "")
            {
                DS = BL.SelectStagewiseDetails(JobcardNo,TxtItemCode.Text, "", "DetaileditemC");
            }
            else
            {
                DS = BL.SelectStagewiseDetails(JobcardNo, TxtItemCode.Text, "", "Detailed");
            }
            if (DS.Tables[0].Rows.Count > 0)
            {
                C1FlexStage.Rows = 1;
                C1FlexStage.Cols = 10;
                C1FlexStage.FrozenCols = 2;
                C1FlexStage[0, 0] = "Item Code";
                C1FlexStage[0, 1] = "Item Name";
                C1FlexStage[0, 2] = "Type";
                C1FlexStage[0, 3] = "Operation Code";
                C1FlexStage[0, 4] = "Operation Name";
                C1FlexStage[0, 5] = "Location";
                //C1FlexStage[0, 5] = "Produced Qty";
                //C1FlexStage[0, 6] = "Production Qty";
                //C1FlexStage[0, 7] = "Yet be Produced";
                C1FlexStage[0, 6] = "Jobcard Qty";
                C1FlexStage[0, 7] = "Production Qty";
                C1FlexStage[0, 8] = "Yet be Produced";
                C1FlexStage[0, 9] = "Status";
                C1FlexStage.OutlineCol = 0;
                C1FlexStage.set_ColWidth(0, 220);


                for (int i = 0; i < DS.Tables[0].Rows.Count; i++)
                {
                    Cursor.Current = Cursors.WaitCursor;
                    C1FlexStage.Rows = C1FlexStage.Rows + 1;

                    C1FlexStage.set_IsSubtotal(C1FlexStage.Rows - 1, true);
                    C1FlexStage.set_RowOutlineLevel(C1FlexStage.Rows - 1, 0);

                    C1FlexStage[C1FlexStage.Rows - 1, 0] = DS.Tables[0].Rows[i]["ItemCode"].ToString();
                    C1FlexStage[C1FlexStage.Rows - 1, 1] = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", DS.Tables[0].Rows[i]["ItemCode"].ToString());
                    C1FlexStage[C1FlexStage.Rows - 1, 2] = DS.Tables[0].Rows[i]["CategoryCode"].ToString();

                    String ItemCode,MatissuePnd,Req,ReqCheck = "";
                    ItemCode = DS.Tables[0].Rows[i]["ItemCode"].ToString();
                    //MatissuePnd = SW.SWGet_Name("ItemCode", "ViWOpStageWiseRpt", "ItemCode", ItemCode);
                    MatissuePnd = SW.SWGet_Name("ItemCode", "Tbl_MatissDt", "ItemCode", ItemCode);
                    ReqCheck = SW.SWGet_Name("ItemCode", "Tbl_MatReqDt", "ItemCode", ItemCode);
                    if (MatissuePnd == "")
                    {
                        C1FlexStage[C1FlexStage.Rows - 1, 9] = "Issue not Completed";
                        C1FlexStage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, C1FlexStage.Rows - 1, 0, C1FlexStage.Rows - 1, C1FlexStage.Cols - 1, Color.LightPink);
                    }
                    else if (ReqCheck == "")
                    {
                        //Req = SW.SWGet_Name("ItemCode", "Tbl_MatReqDt", "ItemCode", DS.Tables[0].Rows[i]["ItemCode"].ToString());
                        C1FlexStage[C1FlexStage.Rows - 1, 9] = "Request not Completed";
                        C1FlexStage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, C1FlexStage.Rows - 1, 0, C1FlexStage.Rows - 1, C1FlexStage.Cols - 1, Color.LightBlue);
                    }
                    else
                    {
                        String IssuenoReq = "";
                        IssuenoReq = SW.SWGet_Name("ItemCode", "Tbl_MatIssDt", "ItemCode", ItemCode);
                        if (IssuenoReq != "")
                        {
                            C1FlexStage[C1FlexStage.Rows - 1, 9] = "Request/Issue Completed";
                            C1FlexStage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, C1FlexStage.Rows - 1, 0, C1FlexStage.Rows - 1, C1FlexStage.Cols - 1, Color.Orange);
                        }
                    }


                     
                    if (DS.Tables[1].Rows.Count > 0)
                    {
                        for (int j = 0; j < DS.Tables[1].Rows.Count; j++)
                        {
                            if (DS.Tables[0].Rows[i]["ItemCode"].ToString() == DS.Tables[1].Rows[j]["ItemCode"].ToString())
                            {

                                C1FlexStage.Rows = C1FlexStage.Rows + 1;
                                C1FlexStage.set_IsSubtotal(C1FlexStage.Rows - 1, false);
                                C1FlexStage[C1FlexStage.Rows - 1, 3] = DS.Tables[1].Rows[j]["OperationCode"].ToString();
                                C1FlexStage[C1FlexStage.Rows - 1, 4] = SW.SWGet_Name("OperationName", "Tbl_Operation", "OperationCode", DS.Tables[1].Rows[j]["OperationCode"].ToString());
                                C1FlexStage[C1FlexStage.Rows - 1, 5] = DS.Tables[1].Rows[j]["LocationCode"].ToString();

                                C1FlexStage[C1FlexStage.Rows - 1, 6] = SW.SWGet_NameThree("Quantity", "ViwProductionNEW", "OperationCode", DS.Tables[1].Rows[j]["OperationCode"].ToString(), "itemcode", DS.Tables[0].Rows[i]["ItemCode"].ToString(),"JobCardNo",TxtJobcardNo.Text);
                                C1FlexStage[C1FlexStage.Rows - 1, 7] = Convert.ToDouble(DS.Tables[1].Rows[j]["PrdQty"]).ToString("F2");

                                String PendQty, PrdQty = ""; Double PendQtyS, PrdQtyS = 0; Double YetToBeReduce = 0;
                                PendQty = SW.SWGet_NameThree("Quantity", "ViwProductionNEW", "OperationCode", DS.Tables[1].Rows[j]["OperationCode"].ToString(), "itemcode", DS.Tables[0].Rows[i]["ItemCode"].ToString(), "JobCardNo", TxtJobcardNo.Text);
                                PrdQty = DS.Tables[1].Rows[j]["PrdQty"].ToString();
                                if (!String.IsNullOrEmpty(PendQty))
                                {
                                    PendQtyS = Convert.ToDouble(PendQty);
                                }
                                else
                                {
                                    PendQtyS = 0;
                                }
                                if (!String.IsNullOrEmpty(PrdQty))
                                {
                                    PrdQtyS = Convert.ToDouble(PrdQty);
                                }
                                else
                                {
                                    PrdQtyS = 0;
                                }
                                YetToBeReduce = (PendQtyS - PrdQtyS);
                                C1FlexStage[C1FlexStage.Rows - 1, 8] = YetToBeReduce;
                            }
                        }
                    }
                }
                C1FlexStage.set_RowOutlineLevel(C1FlexStage.Rows - 1, 0);
                C1FlexStage.AutoSizeCols();
              
            }
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            Process();
        }

        private void BtnExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";
            if (sfd.ShowDialog() == DialogResult.OK)
            {
                C1FlexStage.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            SW.SWCntrlsClear(this);
            C1FlexStage.Rows = 1;
        }

        private void TxtJobcardNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                Callsearch("Jobcard");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "OperationStage");
                FrmV.ShowDialog(this);

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtJobcardNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                
                    if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("Jobcard");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "OperationStage");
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

        private void TxtJobcardNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                  if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Jobcard");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "OperationStage");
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

        private void TxtJobcardNo_DockChanged(object sender, EventArgs e)
        {

        }

        private void TxtItemCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                Callsearch("ItemCode");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "OperationStage");
                FrmV.ShowDialog(this);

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

                if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("ItemCode");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "OperationStage");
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

        private void TxtItemCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("ItemCode");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "OperationStage");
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

        private void C1FlexStage_Click(object sender, EventArgs e)
        {

        }
    }
}
