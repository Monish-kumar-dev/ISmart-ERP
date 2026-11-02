using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;

namespace SWOT_MFG
{
    public partial class FrmScheduleApproval : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        public FrmScheduleApproval()
        {
            InitializeComponent();
        }
        public void DisplayPurchaseBill()
        {
            FlxScheduleApproval.DataSource = null;
            FlxScheduleApproval.Rows.Count = 1;

            if (CmbType.Text == "Schedule" && CmbVendor.Text == "Supplier")
            {
                FlxScheduleApproval.Rows.Count = 1;
                DataTable DT = BL.ScheduleApproval(TxtschNo.Text, "", "", "", "", "", "SupplierSchedule");
                if (DT.Rows.Count > 0)
                {
                    for (int i = 0; i < DT.Rows.Count; i++)
                    {
                        FlxScheduleApproval.DataSource = DT;
                        FlxScheduleApproval.AutoSizeCols();
                        FlxScheduleApproval.Cols[FlxScheduleApproval.Cols.Count - 1].DataType = typeof(Boolean);
                        FlxScheduleApproval[0, 0] = "SL.No";
                        SW.SWRowHeaderNocomp(FlxScheduleApproval);
                        FlxScheduleApproval.AutoSizeCols();

                    }

                }
            }
            else if (CmbType.Text == "Schedule" && CmbVendor.Text == "SubContractor")
            {
                FlxScheduleApproval.Rows.Count = 1;
                DataTable DT1 = BL.ScheduleApproval("", "", "", "", "", "", "SubContractorSchedule");
                if (DT1.Rows.Count > 0)
                {
                    for (int i = 0; i < DT1.Rows.Count; i++)
                    {
                        FlxScheduleApproval.DataSource = DT1;
                        FlxScheduleApproval.Cols[FlxScheduleApproval.Cols.Count - 1].DataType = typeof(Boolean);
                        FlxScheduleApproval.AutoSizeCols();
                        FlxScheduleApproval[0, 0] = "SL.No";
                        SW.SWRowHeaderNocomp(FlxScheduleApproval);
                        FlxScheduleApproval.AutoSizeCols();

                    }

                }
            }
            else if (CmbType.Text == "Schedule Amendment" && CmbVendor.Text == "Supplier")
            {
                FlxScheduleApproval.Rows.Count = 1;
                DataTable DT2 = BL.ScheduleApproval(TxtschNo.Text, "", "", "", "", "", "SupplierScheduleAmd");
                if (DT2.Rows.Count > 0)
                {
                    for (int i = 0; i < DT2.Rows.Count; i++)
                    {
                        FlxScheduleApproval.DataSource = DT2;
                        FlxScheduleApproval.Cols[FlxScheduleApproval.Cols.Count - 1].DataType = typeof(Boolean);
                        FlxScheduleApproval.AutoSizeCols();
                        FlxScheduleApproval[0, 0] = "SL.No";
                        SW.SWRowHeaderNocomp(FlxScheduleApproval);
                        FlxScheduleApproval.AutoSizeCols();

                    }

                }
            }
            else if (CmbType.Text == "Schedule Amendment" && CmbVendor.Text == "SubContractor")
            {
                FlxScheduleApproval.Rows.Count = 1;
                DataTable DT3 = BL.ScheduleApproval("", "", "", "", "", "", "SubContractorScheduleAmd");
                if (DT3.Rows.Count > 0)
                {
                    for (int i = 0; i < DT3.Rows.Count; i++)
                    {
                        FlxScheduleApproval.DataSource = DT3;
                        FlxScheduleApproval.Cols[FlxScheduleApproval.Cols.Count - 1].DataType = typeof(Boolean);
                        FlxScheduleApproval.AutoSizeCols();
                        FlxScheduleApproval[0, 0] = "SL.No";
                        SW.SWRowHeaderNocomp(FlxScheduleApproval);
                        FlxScheduleApproval.AutoSizeCols();
                    }
                }
            }
            else if (CmbType.Text == "" && CmbVendor.Text == "SubContractor")
            {
                FlxScheduleApproval.Rows.Count = 1;
                DataTable DT3 = BL.ScheduleApproval("", "", "", "", "", "", "SubContractorAll");
                if (DT3.Rows.Count > 0)
                {
                    for (int i = 0; i < DT3.Rows.Count; i++)
                    {
                        FlxScheduleApproval.DataSource = DT3;
                        FlxScheduleApproval.AutoSizeCols();
                        FlxScheduleApproval.Cols[FlxScheduleApproval.Cols.Count - 1].DataType = typeof(Boolean);
                        FlxScheduleApproval[0, 0] = "SL.No";
                        SW.SWRowHeaderNocomp(FlxScheduleApproval);
                        FlxScheduleApproval.AutoSizeCols();
                    }
                }
            }
            else if (CmbType.Text == "" && CmbVendor.Text == "SupplierAll")
            {
                FlxScheduleApproval.Rows.Count = 1;
                DataTable DT3 = BL.ScheduleApproval("", "", "", "", "", "", "SubContractorAll");
                if (DT3.Rows.Count > 0)
                {
                    for (int i = 0; i < DT3.Rows.Count; i++)
                    {
                        FlxScheduleApproval.DataSource = DT3;
                        FlxScheduleApproval.AutoSizeCols();
                        FlxScheduleApproval.Cols[FlxScheduleApproval.Cols.Count - 1].DataType = typeof(Boolean);
                        FlxScheduleApproval[0, 0] = "SL.No";
                        SW.SWRowHeaderNocomp(FlxScheduleApproval);
                        FlxScheduleApproval.AutoSizeCols();
                    }
                }
            }

            else if (CmbType.Text == "Both")
            {
                FlxScheduleApproval.Rows.Count = 1;
                DataTable DT = BL.ScheduleApproval(TxtschNo.Text, "", "", "", "", "", "SupplierAll");
                if (DT.Rows.Count > 0)
                {
                    for (int i = 0; i < DT.Rows.Count; i++)
                    {
                        FlxScheduleApproval.DataSource = DT;
                        FlxScheduleApproval.AutoSizeCols();
                        FlxScheduleApproval.Cols[FlxScheduleApproval.Cols.Count - 1].DataType = typeof(Boolean);
                        FlxScheduleApproval[0, 0] = "SL.No";
                        SW.SWRowHeaderNocomp(FlxScheduleApproval);
                        FlxScheduleApproval.AutoSizeCols();

                    }

                }
            }
        }

        private void CmbType_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void CmbType_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void CmbType_SelectedIndexChanged(object sender, EventArgs e)
        {
            TxtschNo.Clear();
            //try
            //{
            //    FlxScheduleApproval.Clear();
            //    DisplayPurchaseBill();

            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void CmbVendor_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void CmbVendor_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void CmbVendor_SelectedIndexChanged(object sender, EventArgs e)
        {
            //try
            //{
            //    FlxScheduleApproval.Clear();
            //    DisplayPurchaseBill();

            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void FlxScheduleApproval_MouseClick(object sender, MouseEventArgs e)
        {
            try
            {
                if (FlxScheduleApproval.MouseRow > 0)
                {
                    int selectedRow = FlxScheduleApproval.Row;
                    if (selectedRow >= 1)
                    {

                        String Type = "";
                        if (FlxScheduleApproval.ColSel == 9)
                        {
                            Type = Convert.ToString(FlxScheduleApproval[selectedRow, 8]);
                            if (Type == "SupplierSchedule")
                            {

                                String ScheduleNo = Convert.ToString(FlxScheduleApproval[selectedRow, 1]);
                                FrmSupSch SupSch = new FrmSupSch(ScheduleNo);
                                SupSch.Dock = DockStyle.None;
                                SupSch.Location = new Point(1, 0);
                                SupSch.StartPosition = FormStartPosition.CenterParent;
                                SupSch.ShowDialog();
                                SupSch.BringToFront();
                                //this.Close();
                                DisplayPurchaseBill();
                                Fill();


                            }

                            else if (Type == "SupplierScheduleAmd")
                            {

                                String ScheduleNo = Convert.ToString(FlxScheduleApproval[selectedRow, 1]);
                                FrmSupSchPOAmd SupSchAmd = new FrmSupSchPOAmd(ScheduleNo);
                                SupSchAmd.Dock = DockStyle.None;
                                SupSchAmd.Location = new Point(1, 0);
                                SupSchAmd.StartPosition = FormStartPosition.CenterParent;
                                SupSchAmd.ShowDialog();
                                SupSchAmd.BringToFront();
                                // this.Close();
                                DisplayPurchaseBill();
                                Fill();


                            }

                            else if (Type == "SubContractorSchedule")
                            {

                                String ScheduleNo = Convert.ToString(FlxScheduleApproval[selectedRow, 1]);
                                FrmSubConPoSch SupSchAmd = new FrmSubConPoSch(ScheduleNo);
                                SupSchAmd.Dock = DockStyle.None;
                                SupSchAmd.Location = new Point(1, 0);
                                SupSchAmd.StartPosition = FormStartPosition.CenterParent;
                                SupSchAmd.ShowDialog();
                                SupSchAmd.BringToFront();
                                //this.Close();
                                DisplayPurchaseBill();
                                Fill();

                            }
                            else if (Type == "SubContractorScheduleAmd")
                            {

                                String ScheduleNo = Convert.ToString(FlxScheduleApproval[selectedRow, 1]);
                                FrmSubConPoSchAmd SupSchAmd = new FrmSubConPoSchAmd(ScheduleNo);
                                SupSchAmd.Dock = DockStyle.None;
                                SupSchAmd.Location = new Point(1, 0);
                                SupSchAmd.StartPosition = FormStartPosition.CenterParent;
                                SupSchAmd.ShowDialog();
                                SupSchAmd.BringToFront();
                                DisplayPurchaseBill();
                                Fill();
                                // this.Close();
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

        private void FrmScheduleApproval_Load(object sender, EventArgs e)
        {
            FlxScheduleApproval.DataSource = null;
            SW.SetFunctionalrights("Purchase", "Purchase Schedule Approval");
            if (MdlAuto.Approval == 1)
            {
                SW.SetFunctionalrights("Purchase", "Purchase Schedule Approval");
                CmbVendor.Text = "Supplier";
                if (CmbType.Text == "" || CmbVendor.Text == "")
                    FlxScheduleApproval.Rows.Count = 1;
                DataTable DT = BL.ScheduleApproval("", "", "", "", "", "", "SupplierAll");
                if (DT.Rows.Count > 0)
                {
                    for (int i = 0; i < DT.Rows.Count; i++)
                    {
                        FlxScheduleApproval.DataSource = DT;
                        FlxScheduleApproval.Cols[FlxScheduleApproval.Cols.Count - 1].DataType = typeof(Boolean);
                        FlxScheduleApproval.AutoSizeCols();
                       // c1FlexGridClassic1.Cols[c1FlexGridClassic1.Cols.Count - 1].DataType = typeof(Boolean);
                        FlxScheduleApproval[0, 0] = "SL.No";
                        SW.SWRowHeaderNocomp(FlxScheduleApproval);


                    }

                    FlxScheduleApproval.Clear();
                    FlxScheduleApproval.AutoSizeCols();
                }
            }
            else if (MdlAuto.Approval == 2)
            {
                SW.SetFunctionalrights("Purchase", "Purchase Schedule Approval");
                CmbVendor.Text = "SubContractor";
                if (CmbType.Text == "" || CmbVendor.Text == "")
                    FlxScheduleApproval.Rows.Count = 1;
                DataTable DT = BL.ScheduleApproval("", "", "", "", "", "", "SubContractorAll");
                if (DT.Rows.Count > 0)
                {
                    for (int i = 0; i < DT.Rows.Count; i++)
                    {
                        FlxScheduleApproval.DataSource = DT;
                        FlxScheduleApproval.Cols[FlxScheduleApproval.Cols.Count - 1].DataType = typeof(Boolean);
                        FlxScheduleApproval.AutoSizeCols();      
                        FlxScheduleApproval[0, 0] = "SL.No";
                        SW.SWRowHeaderNocomp(FlxScheduleApproval);
                        FlxScheduleApproval.AutoSizeCols();

                    }

                    FlxScheduleApproval.Clear();
                }
            }
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            DisplayPurchaseBill();
            SW.SetFunctionalrights("Purchase", "Purchase Schedule Approval");
        }

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            FlxScheduleApproval.DataSource = null;
            CmbType.Text = "Both";
            SW.SetFunctionalrights("Purchase", "Purchase Schedule Approval");
            if (MdlAuto.Approval == 1)
            {
                SW.SetFunctionalrights("Purchase", "Purchase Schedule Approval");
                CmbVendor.Text = "Supplier";
                if (CmbType.Text == "" || CmbVendor.Text == "")
                    FlxScheduleApproval.Rows.Count = 1;
                DataTable DT = BL.ScheduleApproval("", "", "", "", "", "", "SupplierAll");
                if (DT.Rows.Count > 0)
                {
                    for (int i = 0; i < DT.Rows.Count; i++)
                    {
                        FlxScheduleApproval.DataSource = DT;
                        FlxScheduleApproval.Cols[FlxScheduleApproval.Cols.Count - 1].DataType = typeof(Boolean);
                        FlxScheduleApproval.AutoSizeCols();
                        FlxScheduleApproval[0, 0] = "SL.No";
                        SW.SWRowHeaderNocomp(FlxScheduleApproval);
                        FlxScheduleApproval.AutoSizeCols();

                    }

                    FlxScheduleApproval.Clear();
                }
            }
            else if (MdlAuto.Approval == 2)
            {
                SW.SetFunctionalrights("Purchase", "Purchase Schedule Approval");
                CmbVendor.Text = "SubContractor";
                if (CmbType.Text == "" || CmbVendor.Text == "")
                    FlxScheduleApproval.Rows.Count = 1;
                DataTable DT = BL.ScheduleApproval("", "", "", "", "", "", "SubContractorAll");
                if (DT.Rows.Count > 0)
                {
                    for (int i = 0; i < DT.Rows.Count; i++)
                    {
                        FlxScheduleApproval.DataSource = DT;
                        FlxScheduleApproval.Cols[FlxScheduleApproval.Cols.Count - 1].DataType = typeof(Boolean);
                        FlxScheduleApproval.AutoSizeCols();
                        FlxScheduleApproval[0, 0] = "SL.No";
                        SW.SWRowHeaderNocomp(FlxScheduleApproval);
                        FlxScheduleApproval.AutoSizeCols();

                    }

                    FlxScheduleApproval.Clear();
                }
            }
            TxtschNo.Clear();
        }

        private void FlxScheduleApproval_Click(object sender, EventArgs e)
        {

        }

        private void FrmScheduleApproval_FormClosing(object sender, FormClosingEventArgs e)
        {
            SW.FormClosing(e);
            e.Cancel = true;
            SW.SWFormButtonStatus(this, "Exit");
        }

        private void button1_Click(object sender, EventArgs e)
        {

        }
        public void Fill()
        {
            FlxScheduleApproval.DataSource = null;
            SW.SetFunctionalrights("Purchase", "Purchase Schedule Approval");
            if (MdlAuto.Approval == 1)
            {
                SW.SetFunctionalrights("Purchase", "Purchase Schedule Approval");
                CmbVendor.Text = "Supplier";
                if (CmbType.Text == "" || CmbVendor.Text == "")
                    FlxScheduleApproval.Rows.Count = 1;
                DataTable DT = BL.ScheduleApproval("", "", "", "", "", "", "SupplierAll");
                if (DT.Rows.Count > 0)
                {
                    for (int i = 0; i < DT.Rows.Count; i++)
                    {
                        FlxScheduleApproval.DataSource = DT;
                        FlxScheduleApproval.Cols[FlxScheduleApproval.Cols.Count - 1].DataType = typeof(Boolean);
                        FlxScheduleApproval.AutoSizeCols();
                        FlxScheduleApproval[0, 0] = "SL.No";
                        SW.SWRowHeaderNocomp(FlxScheduleApproval);


                    }

                    FlxScheduleApproval.Clear();
                    FlxScheduleApproval.AutoSizeCols();
                }
            }
            else if (MdlAuto.Approval == 2)
            {
                SW.SetFunctionalrights("Purchase", "Purchase Schedule Approval");
                CmbVendor.Text = "SubContractor";
                if (CmbType.Text == "" || CmbVendor.Text == "")
                    FlxScheduleApproval.Rows.Count = 1;
                DataTable DT = BL.ScheduleApproval("", "", "", "", "", "", "SubContractorAll");
                if (DT.Rows.Count > 0)
                {
                    for (int i = 0; i < DT.Rows.Count; i++)
                    {
                        FlxScheduleApproval.DataSource = DT;
                        FlxScheduleApproval.Cols[FlxScheduleApproval.Cols.Count - 1].DataType = typeof(Boolean);
                        FlxScheduleApproval.AutoSizeCols();
                        FlxScheduleApproval[0, 0] = "SL.No";
                        SW.SWRowHeaderNocomp(FlxScheduleApproval);
                        FlxScheduleApproval.AutoSizeCols();

                    }

                    FlxScheduleApproval.Clear();
                }
            }
        }


        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "ApproveSchNo":
                    SW.SWComSearch("PurchaseCallSearch", "SCHAPPROVENO-SUP", "ApproveSchNo", CmbType.Text, "", "", "", "", "", "", "", "");
                    break;
                case "ApproveVendor":
                    SW.SWComSearch("PurchaseCallSearch", "SCHAPPROVENO-Vendor", "ApproveVendor", CmbType.Text, TxtschNo.Text, "", "", "", "", "", "", "");
                    break;
            }
        }


        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "ApproveSchNo":
                    TxtschNo.Text = FrmViewNew.listvar;
                    break;

                case "ApproveSchNoSub":
                    TxtschNo.Text = FrmViewNew.listvar;
                    break;
                case "ApproveVendor":
                    TxtvendorCode.Text = FrmViewNew.listvar;
                    TxtvendorName.Text = FrmViewNew.listvar;
                    break;
            }
        }

        private void TxtschNo_DoubleClick(object sender, EventArgs e)
        {
            if (CmbType.Text != "")
            {
                Callsearch("ApproveSchNo");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ScheduleApproval");
                FrmV.ShowDialog(this);
            }
            else
            {
                MessageBox.Show("Please Select the ScheduleType !", SW.strCompanyName);
                CmbType.Focus();
            }
        }

        private void TxtschNo_KeyDown(object sender, KeyEventArgs e)
        {
            if (CmbType.Text != "")
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("ApproveSchNo");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ScheduleApproval");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            }
            else
            {
                MessageBox.Show("Please Select the ScheduleType !", SW.strCompanyName);
                CmbType.Focus();
            }
        }

        private void TxtschNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (CmbType.Text != "")
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("ApproveSchNo");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ScheduleApproval");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            }
            else
            {
                MessageBox.Show("Please Select the ScheduleType !", SW.strCompanyName);
                CmbType.Focus();
            }
        }

        private void Chkselectall_CheckedChanged(object sender, EventArgs e)
        {
            if (Chkselectall.Checked == true)
            {
                if (MdlAuto.Approval == 1)
                {
                    for (int i = 1; i < FlxScheduleApproval.Rows.Count; i++)
                    {
                        //FlxScheduleApproval.Cols[11].Caption = "Approval";
                        FlxScheduleApproval[i, 10] = false;
                    }
                }
                else if (MdlAuto.Approval == 2)
                {
                    for (int i = 1; i < FlxScheduleApproval.Rows.Count; i++)
                    {
                        // FlxScheduleApproval.Cols[11].Caption = "Approval";
                        FlxScheduleApproval[i, 10] = true;
                    }
                }            
            }
            else
            {
                 if (MdlAuto.Approval == 1)

                {
                    for (int i = 1; i < FlxScheduleApproval.Rows.Count; i++)
                    {
                        //FlxScheduleApproval.Cols[11].Caption = "Approval";
                        FlxScheduleApproval[i, 10] = false;
                    }
                }
                 else if (MdlAuto.Approval == 2)
                 {
                     for (int i = 1; i < FlxScheduleApproval.Rows.Count; i++)
                     {
                         //FlxScheduleApproval.Cols[11].Caption = "Approval";
                         FlxScheduleApproval[i, 10] = false;


                     }
                 }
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
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void InsertTable(string FlagType)
        {
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            DataRow DRow = null;
            int j = 1;

            DtData.Columns.Add(new DataColumn("PoNo", typeof(String)));

            for (int i = 0; i < FlxScheduleApproval.Rows.Count; i++)
            {
                String Approved = Convert.ToString(FlxScheduleApproval[i, 11]);
                String ChkApproved;
                if (Approved == "True")
                {
                    ChkApproved = "1";
                }
                else
                {
                    ChkApproved = "0";
                }
                if (ChkApproved == "1")
                {
                    DRow = DtData.NewRow();
                    DRow["PoNo"] = Convert.ToString(FlxScheduleApproval[i, 1]);
                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;
                    j++;
                }
            }

            DtInsert = BL.Scheduleapproval(DtAllocate, "Insert", "");

            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);


                FlxScheduleApproval.Rows.Count = 1;
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                //Process();
                Fill();
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }

        private void button2_Click(object sender, EventArgs e)
        {
            try
            {
                if (button2.Text == "&Submit")
                {
                    StrAction = "Save";


                    FlxScheduleApproval.Enabled = true;
                    if (MessageBox.Show("Do you want to Save the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        ChangeRecord(StrAction);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtvendorCode_DoubleClick(object sender, EventArgs e)
        {
            if (CmbType.Text != "")
            {
                Callsearch("ApproveVendor");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ScheduleApproval");
                FrmV.ShowDialog(this);
            }
            else
            {
                MessageBox.Show("Please Select the ScheduleType !", SW.strCompanyName);
                CmbType.Focus();
            }
        }

        private void TxtvendorCode_KeyDown(object sender, KeyEventArgs e)
        {
            if (CmbType.Text != "")
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("ApproveVendor");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ScheduleApproval");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            }
            else
            {
                MessageBox.Show("Please Select the ScheduleType !", SW.strCompanyName);
                CmbType.Focus();
            }
        }

        private void TxtvendorCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (CmbType.Text != "")
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("ApproveVendor");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ScheduleApproval");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            }
            else
            {
                MessageBox.Show("Please Select the ScheduleType !", SW.strCompanyName);
                CmbType.Focus();
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            CmbVendor.SelectedIndex = -1;
            TxtschNo.Clear();
            CmbType.SelectedIndex = -1;
            TxtvendorCode.Clear();
            TxtvendorName.Clear();
            SW.SetFunctionalrights("Purchase", "Purchase Schedule Approval");
            if (MdlAuto.Approval == 1)
            {
                SW.SetFunctionalrights("Purchase", "Purchase Schedule Approval");
                CmbVendor.Text = "Supplier";
                if (CmbType.Text == "" || CmbVendor.Text == "")
                    FlxScheduleApproval.Rows.Count = 1;
                DataTable DT = BL.ScheduleApproval("", "", "", "", "", "", "SupplierAll");
                if (DT.Rows.Count > 0)
                {
                    for (int i = 0; i < DT.Rows.Count; i++)
                    {
                        FlxScheduleApproval.DataSource = DT;
                        FlxScheduleApproval.AutoSizeCols();
                        FlxScheduleApproval[0, 0] = "SL.No";
                        SW.SWRowHeaderNocomp(FlxScheduleApproval);


                    }

                    FlxScheduleApproval.Clear();
                    FlxScheduleApproval.AutoSizeCols();
                }
            }
            else if (MdlAuto.Approval == 2)
            {
                SW.SetFunctionalrights("Purchase", "Purchase Schedule Approval");
                CmbVendor.Text = "SubContractor";
                if (CmbType.Text == "" || CmbVendor.Text == "")
                    FlxScheduleApproval.Rows.Count = 1;
                DataTable DT = BL.ScheduleApproval("", "", "", "", "", "", "SubContractorAll");
                if (DT.Rows.Count > 0)
                {
                    for (int i = 0; i < DT.Rows.Count; i++)
                    {
                        FlxScheduleApproval.DataSource = DT;
                        FlxScheduleApproval.AutoSizeCols();
                        FlxScheduleApproval[0, 0] = "SL.No";
                        SW.SWRowHeaderNocomp(FlxScheduleApproval);
                        FlxScheduleApproval.AutoSizeCols();

                    }

                    FlxScheduleApproval.Clear();
                }
            }
        }
    }
}
