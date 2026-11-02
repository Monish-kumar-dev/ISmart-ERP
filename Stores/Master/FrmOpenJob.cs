using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using C1.C1Excel;
using C1.Win.C1FlexGrid;
using CrystalDecisions.Shared;
using CrystalDecisions.CrystalReports.Engine;
using ZXing;
using System.IO;
using Excel = Microsoft.Office.Interop.Excel;
using System.Data.OleDb;
namespace SWOT_MFG
{
    public partial class FrmOpenJob : Form
    {
        SWOTCommon SW = new SWOTCommon();      
        Blayer BL = new Blayer();
        int _intIncNo;
        string StrAction, ErrorResult;
        DataTable DtData6 = new DataTable();
        DataTable DtAllocate6 = new DataTable();
        ReportDocument RptOut = new ReportDocument();
        DataRow DRow6;

        public FrmOpenJob()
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

        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {

                    case "Location":
                        SW.SWComSearch("select distinct LocationCode,LocationName from Tbl_Location", "Location", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "JobCard":
                        ///SW.SWComSearch("select distinct a.JobCardNo,a.Itemcode,b.ItemName from Tbl_JobCard a,Tbl_ItemHd b where a.ItemCode=b.ItemCode", "JobCard", "a.JobCardNo", "a.ItemCode", this, "where", "JobCard No", "Item Code", "Desc", "b.ItemName", "Item Name", "", "", "", "", "", "", "", "", "", 0, "");
                        SW.SWComSearch("select distinct a.JobCardNo,a.Itemcode,b.ItemName,b.CustomerPartNo from ViwJobCard a,Tbl_ItemHd b where a.ItemCode=b.ItemCode and a.JobCardOpenType='Open Jobcard' and a.LocationCode = '" + TxtLocCode.Text + "'", "JobCard", "a.JobCardNo", "a.ItemCode", this, "where", "JobCard No", "Item Code", "Desc", "b.ItemName", "Item Name", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", 0, "");
                        break;
                    //case "code":

                    //    SW.SWComSearch("select OpNo, RetItemCode,RetItemName from Tbl_FlowProcessDt where ItemCode='" + GrdOpenJob.CurrentRow.Cells[1].Value + "' ", "code", "OpNo", "RetItemCode", this, "where", "OP No", "Return Item Code", "Asc", "RetItemName", "Return Item Name", "", "", "", "", "", "", "", "", "", 0, "");
                    //    break;
                    case "code":
                        String NPD = SW.SWGet_Name("NPD", "Tbl_ItemHd", "ItemCode", Convert.ToString(GrdOpenJob.CurrentRow.Cells[1].Value));
                        if (NPD == "0")
                        {
                            SW.SWComSearch("select OpNo, RetItemCode,RetItemName from Tbl_FlowProcessDt where ItemCode='" + GrdOpenJob.CurrentRow.Cells[1].Value + "' ", "code", "OpNo", "RetItemCode", this, "where", "OP No", "Return Item Code", "Asc", "RetItemName", "Return Item Name", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            SW.SWComSearch("select CustomerPartNo,ItemCode,ItemName from Tbl_ItemHd where ItemCode='" + GrdOpenJob.CurrentRow.Cells[1].Value + "' ", "code", "CustomerPartNo", "ItemCode", this, "where", "Customer Part No", "Item Code", "Asc", "ItemName", "Item Name", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        break;

                    case "PartNo":
                        //SW.SWComSearch("select distinct itemCode,ItemName from Tbl_ItemHd where ItemCode in(select distinct ItemCode  from Tbl_BomHd)", "PartNo", "ItemCode", "ItemName", this, "where", "Item No", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        SW.SWComSearch("Select distinct a.Itemcode,b.ItemName,a.RetItemCode,a.RetitemName from Tbl_flowprocessdt a,Tbl_ItemHd b Where A.ItemCode=b.Itemcode", "PartNo", "a.Itemcode", "b.ItemName", this, "where", "Item No", "Item Name", "Desc", "a.RetItemCode", "Return Item Code", "a.RetitemName", "Return Item Name", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "SLocation":
                        SW.SWComSearch("select distinct A.LocationCode,B.LocationName from Tbl_OpenJobCard A,Tbl_Location B where A.LocationCode = B.LocationCode", "SLocation", "A.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        //SW.SWComSearch("select distinct A.LocationCode,B.LocationName from Tbl_ItemOpenStkHd A,Tbl_Location B where A.LocationCode = B.LocationCode", "SLocation", "A.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "EntryNo":
                        SW.SWComSearch("Select distinct EntryNo,EntryDate,JobCardNo,PartCode,Qty from Tbl_OpenJobCard where AccYear='" + SWOT_MFG.MdlAuto.StrAccYear + "' and LocationCode = '" + TxtSLocCode.Text + "' and EntryDate  between CONVERT(Datetime,'" + TxtFrom.Text + "', 103)  and  CONVERT(Datetime,'" + TxtTo.Text + "', 103) ", "EntryNo", "EntryNo", "EntryDate", this, "where", "Entry No", "Entry Date", "Asc", "JobCardNo", "JobCard No", "PartCode", "Part No", "Qty", "Quantity", "", "", "", "", "", 0, "");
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

                    case "Location":
                        TxtLocCode.Text = FrmView.listvar;
                        TxtLocName.Text = FrmView.ListSubVar;
                        CodeGen();
                        break;

                    case "SLocation":
                        TxtSLocCode.Text = FrmView.listvar;
                        TxtSLocName.Text = FrmView.ListSubVar;
                        break;

                    case "JobCard":
                      
                        int RowCount = GrdOpenJob.RowCount;
                        if ((GrdOpenJob.CurrentCell.RowIndex + 1) == RowCount)
                        {
                           
                                RowCount = GrdOpenJob.RowCount;
                                GrdOpenJob.Rows.Add();
                                GrdOpenJob.Rows[RowCount - 1].Cells[0].Value = FrmView.listvar;
                                GrdOpenJob.Rows[RowCount - 1].Cells[1].Value = FrmView.ListSubVar;
                                GrdOpenJob.Rows[RowCount - 1].Cells[2].Value = FrmView.ListSubVar1;
                                GrdOpenJob.Rows[RowCount - 1].Cells[5].Value = SW.SWGet_Name("UOM", "ViwItemDetails", "ItemCode", Convert.ToString(GrdOpenJob.Rows[RowCount - 1].Cells[1].Value));
                                GrdOpenJob.Rows[RowCount - 1].Cells[3].Selected = true;
                                GrdOpenJob.CurrentCell = GrdOpenJob.Rows[RowCount - 1].Cells[3];
                           
                        }
                        else
                        {
                            
                                GrdOpenJob.CurrentRow.Cells[0].Value = FrmView.listvar;
                                GrdOpenJob.CurrentRow.Cells[1].Value = FrmView.ListSubVar;
                                GrdOpenJob.CurrentRow.Cells[2].Value = FrmView.ListSubVar1;
                                GrdOpenJob.CurrentRow.Cells[5].Value = SW.SWGet_Name("UOM", "ViwItemDetails", "ItemCode", Convert.ToString(GrdOpenJob.CurrentRow.Cells[1].Value));
                                GrdOpenJob.CurrentRow.Cells[3].Selected = true;
                                GrdOpenJob.CurrentCell = GrdOpenJob.CurrentRow.Cells[3];
                          
                        }
                        break;

                    case "PartNo":
                        RowCount = GrdOpenJob.RowCount;
                        if ((GrdOpenJob.CurrentCell.RowIndex + 1) == RowCount)
                        {
                             if (SW.SWGridCheckReaptedTwo(GrdOpenJob, FrmView.listvar, FrmView.ListSubVar1, 1, 3))
                            {
                            RowCount = GrdOpenJob.RowCount;
                            GrdOpenJob.Rows.Add();
                            GrdOpenJob.Rows[RowCount - 1].Cells[1].Value = FrmView.listvar;
                            GrdOpenJob.Rows[RowCount - 1].Cells[2].Value = FrmView.ListSubVar;
                            GrdOpenJob.Rows[RowCount - 1].Cells[3].Value = FrmView.ListSubVar1;
                            GrdOpenJob.Rows[RowCount - 1].Cells[4].Value = FrmView.ListSubVar2;
                            GrdOpenJob.Rows[RowCount - 1].Cells[5].Value = SW.SWGet_Name("UOM", "ViwItemDetails", "ItemCode", Convert.ToString(GrdOpenJob.Rows[RowCount - 1].Cells[1].Value));
                            GrdOpenJob.Rows[RowCount - 1].Cells[6].Selected = true;
                            GrdOpenJob.CurrentCell = GrdOpenJob.Rows[RowCount - 1].Cells[6];
                            }
                             else
                             {
                                 MessageBox.Show("This  Item Already Exist", SW.strCompanyName);
                             }
                        }
                        else
                        {
                            if (SW.SWGridCheckReaptedTwo(GrdOpenJob, FrmView.listvar, FrmView.ListSubVar1, 1, 3))
                            {
                            GrdOpenJob.CurrentRow.Cells[1].Value = FrmView.listvar;
                            GrdOpenJob.CurrentRow.Cells[2].Value = FrmView.ListSubVar;
                            GrdOpenJob.CurrentRow.Cells[3].Value = FrmView.ListSubVar1;
                            GrdOpenJob.CurrentRow.Cells[4].Value = FrmView.ListSubVar2;
                            GrdOpenJob.CurrentRow.Cells[5].Value = SW.SWGet_Name("UOM", "ViwItemDetails", "ItemCode", Convert.ToString(GrdOpenJob.CurrentRow.Cells[1].Value));
                            GrdOpenJob.CurrentRow.Cells[6].Selected = true;
                            GrdOpenJob.CurrentCell = GrdOpenJob.CurrentRow.Cells[6];
                            }
                             else
                             {
                                 MessageBox.Show("This  Item Already Exist", SW.strCompanyName);
                             }
                        }
                        break;

                    case "code":
                        if (SW.SWGridCheckReapted(GrdOpenJob, FrmView.ListSubVar, 3))
                        {
                            RowCount = GrdOpenJob.RowCount;
                            GrdOpenJob.Rows[RowCount - 2].Cells[3].Value = FrmView.ListSubVar;
                            GrdOpenJob.Rows[RowCount - 2].Cells[4].Value = FrmView.ListSubVar1;
                            GrdOpenJob.Rows[RowCount - 2].Cells[6].Selected = true;
                            GrdOpenJob.CurrentCell = GrdOpenJob.Rows[RowCount - 2].Cells[6];
                        }
                        else
                        {
                            MessageBox.Show("This Return Item Code Already Exist", SW.strCompanyName);
                        }
                        break;

                    case "EntryNo":
                        TxtSEntryNo.Text = FrmView.listvar;
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void InsertHeader()
        {
            byte[] imgbyte1 = null;
            string Inc = "Swot";
            using
                 (System.IO.MemoryStream ms = new System.IO.MemoryStream())
            {

                var rslt = SW.GenerateBarCode(500, 200, Inc);
                rslt.Save(ms, System.Drawing.Imaging.ImageFormat.Jpeg);
                imgbyte1 = ms.ToArray();
            }
            if (StrAction == "Save")
            {
                CodeGenNew();
            }
            _intIncNo = SW.SWGetMaxCode("Tbl_OpenJobCard", "IncNo", "LocationCode", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocCode.Text);
            txtEntNo.Text = "OJ" + Convert.ToString(String.Format("{0:D5}", _intIncNo));
                 
            
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("JobCardNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("PartCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("PartName", typeof(String)));
            DtData.Columns.Add(new DataColumn("RetItemCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("RetItemName", typeof(String)));
            DtData.Columns.Add(new DataColumn("UOM", typeof(String)));
            DtData.Columns.Add(new DataColumn("Qty", typeof(String)));
            DtData.Columns.Add(new DataColumn("Remarks", typeof(String)));
            DtData.Columns.Add(new DataColumn("SINo", typeof(int)));
            DtData.Columns.Add(new DataColumn("LotNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("Rate", typeof(String)));
            DtData.Columns.Add(new DataColumn("Maingroup", typeof(String)));
            DtData.Columns.Add(new DataColumn("IncNo", typeof(int)));
            DtData.Columns.Add(new DataColumn("BomRev", typeof(int)));
            DtData.Columns.Add(new DataColumn("FlowRev", typeof(int)));


            //for (int i = 0; i < GrdOpenJob.RowCount - 1; i++)
            //{
            //    String maingroup;

            //    DRow = DtData.NewRow();
            //    if (Convert.ToString(GrdOpenJob.Rows[i].Cells[0].Value) == "")
            //    {
            //        DRow["JobCardNo"] = TxtLocCode.Text+""+  "00000" + "/" + SWOT_MFG.MdlAuto.StrAccYear;
            //    }
            //    else
            //    {
            //        DRow["JobCardNo"] = Convert.ToString(GrdOpenJob.Rows[i].Cells[0].Value);
            //    }
            //    DRow["PartCode"] = Convert.ToString(GrdOpenJob.Rows[i].Cells[1].Value);
            //    maingroup = Convert.ToString(GrdOpenJob.Rows[i].Cells[1].Value);

            //    // Ensure the string has at least 2 characters before accessing them
            //    if (!string.IsNullOrEmpty(maingroup) && maingroup.Length >= 2)
            //    {
            //        maingroup = maingroup.Substring(0, 2); // Extract first two characters
            //    }
            //    else
            //    {
            //        maingroup = ""; // Handle cases where the string is too short
            //    }
            //    DRow["Maingroup"] = Convert.ToString(maingroup);
            //    string jobCardNo = Convert.ToString(GrdOpenJob.Rows[i].Cells[0].Value); // Get JobCardNo
            //    int incNo = 0;

            //    if (!string.IsNullOrEmpty(jobCardNo) && jobCardNo.Length >= 12) // Ensure JobCardNo has enough length
            //    {
            //        // Extract exactly 5 digits from the correct position (8th character, i.e., index 7)
            //        string incNoStr = jobCardNo.Substring(7, 5); // "00001", "00091", "00991"

            //        if (int.TryParse(incNoStr, out incNo)) // Convert to integer (removes leading zeros)
            //        {
            //            DRow["IncNo"] = incNo;
            //        }
            //        else
            //        {
            //            DRow["IncNo"] = 0; // Default if parsing fails
            //        }
            //    }
            //    else
            //    {
            //        DRow["IncNo"] = 0; // Handle invalid JobCardNo
            //    }

            //    Console.WriteLine("Extracted IncNo: " + DRow["IncNo"]);

            //    DRow["PartName"] = Convert.ToString(GrdOpenJob.Rows[i].Cells[2].Value);
            //    DRow["RetItemCode"] = Convert.ToString(GrdOpenJob.Rows[i].Cells[3].Value);
            //    DRow["RetItemName"] = Convert.ToString(GrdOpenJob.Rows[i].Cells[4].Value);
            //    DRow["UOM"] = Convert.ToString(GrdOpenJob.Rows[i].Cells[5].Value);
            //    DRow["Qty"] = Convert.ToString(GrdOpenJob.Rows[i].Cells[6].Value);
            //    DRow["Remarks"] = TxtRemarks.Text;
            //    DRow["SINo"] = Convert.ToInt32(i + 1);
            //    DRow["LotNo"] = Convert.ToString(GrdOpenJob.Rows[i].Cells[7].Value);
            //    DRow["Rate"] = Convert.ToString(GrdOpenJob.Rows[i].Cells[9].Value);
            //    DtData.Rows.Add(DRow);
            //    DtAllocate = DtData;
            //}
            for (int i = 0; i < GrdOpenJob.RowCount - 1; i++)
            {
                String maingroup;

                DRow = DtData.NewRow();
                string jobCardNo = Convert.ToString(GrdOpenJob.Rows[i].Cells[0].Value);

                if (string.IsNullOrEmpty(jobCardNo))
                {
                    DRow["JobCardNo"] = TxtLocCode.Text + "00000" + "/" + SWOT_MFG.MdlAuto.StrAccYear;
                }
                else
                {
                    DRow["JobCardNo"] = jobCardNo;
                }

                DRow["PartCode"] = Convert.ToString(GrdOpenJob.Rows[i].Cells[1].Value);
                maingroup = Convert.ToString(GrdOpenJob.Rows[i].Cells[1].Value);

                // Extract first 2 characters of Maingroup safely
                maingroup = (!string.IsNullOrEmpty(maingroup) && maingroup.Length >= 2) ? maingroup.Substring(0, 2) : "";
                DRow["Maingroup"] = maingroup;
                DRow["IncNo"] = Convert.ToInt32(GrdOpenJob.Rows[i].Cells[10].Value);
                DRow["BomRev"] = Convert.ToInt32(GrdOpenJob.Rows[i].Cells[11].Value);
                DRow["FlowRev"] = Convert.ToInt32(GrdOpenJob.Rows[i].Cells[12].Value);
                DRow["PartName"] = Convert.ToString(GrdOpenJob.Rows[i].Cells[2].Value);
                DRow["RetItemCode"] = Convert.ToString(GrdOpenJob.Rows[i].Cells[3].Value);
                DRow["RetItemName"] = Convert.ToString(GrdOpenJob.Rows[i].Cells[4].Value);
                DRow["UOM"] = Convert.ToString(GrdOpenJob.Rows[i].Cells[5].Value);
                DRow["Qty"] = Convert.ToString(GrdOpenJob.Rows[i].Cells[6].Value);
                DRow["Remarks"] = TxtRemarks.Text;
                DRow["SINo"] = Convert.ToInt32(i + 1);
                DRow["LotNo"] = Convert.ToString(GrdOpenJob.Rows[i].Cells[7].Value);
                DRow["Rate"] = Convert.ToString(GrdOpenJob.Rows[i].Cells[9].Value);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }

            DtAllocate6 = DtData6;
            DtInsert = BL.GetJobCardOpen(TxtLocCode.Text,TxtLocCode.Text+""+ txtEntNo.Text + '/' + txtAccYear.Text, txtAccYear.Text,_intIncNo.ToString(), txtEntDate.Text,
            DtAllocate, SWOT_MFG.MdlAuto.StrUserName, DtAllocate6, imgbyte1, TxtFilePath.Text);

            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                GenerateBarCode();
                print();
                GrdOpenJob.Rows.Clear();
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Stores", "JobCard Wise Opening");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                CodeGen();
                GrdOpenJob.Focus();
                DtData6.Rows.Clear();
                GrpBin.Visible = false;
                GrdBinnew.Rows.Clear();
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }
        private void CodeGen()
        {
            if (TxtLocCode.Text != "")
            {
               _intIncNo = SW.SWGetMaxCode("Tbl_OpenJobCard", "IncNo", "LocationCode", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocCode.Text);
                txtEntNo.Text = "OJ" + Convert.ToString(String.Format("{0:D5}", _intIncNo));
                txtEntDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                txtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
            }
        }

        private void CodeGenNew()
        {
            if (TxtLocCode.Text != "")
            {
                _intIncNo = SW.SWGetMaxCode("Tbl_OpenJobCard", "IncNo", "LocationCode", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocCode.Text);
                txtEntNo.Text = "OJ" + Convert.ToString(String.Format("{0:D5}", _intIncNo));
             
            }
        }
               
           

        private void GrdOpenJob_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdOpenJob, 0, 13);
                }
                if ((int)e.KeyCode == keyCode)
                {
                    if (GrdOpenJob.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("JobCard");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OpenJob");
                        FrmV.Show(this);
                    }
                    if (GrdOpenJob.CurrentCell.ColumnIndex == 1)
                    {
                        //Callsearch("PartNo");
                        //SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OpenJob");
                        //FrmV.Show(this);
                    }
                    if (Convert.ToString(GrdOpenJob.CurrentRow.Cells[0].Value) != "")
                    {
                        if (GrdOpenJob.CurrentCell.ColumnIndex == 3)
                        {
                            Callsearch("code");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OpenJob");
                            FrmV.Show(this);
                        }
                    }
                }
                if (e.KeyCode == Keys.F2)
                {
                    SW.STRowDelete(GrdOpenJob);
                }
                if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdOpenJob.Rows.Insert(GrdOpenJob.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GrdOpenJob);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdOpenJob_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (GrdOpenJob.CurrentCell.ColumnIndex == 0)
                {
                    Callsearch("JobCard");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OpenJob");
                    FrmV.Show(this);
                }
                if (GrdOpenJob.CurrentCell.ColumnIndex == 1)
                {
                    //Callsearch("PartNo");
                    //SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OpenJob");
                    //FrmV.Show(this);
                }
                if (Convert.ToString(GrdOpenJob.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdOpenJob.CurrentCell.ColumnIndex == 3)
                    {
                        Callsearch("code");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OpenJob");
                        FrmV.Show(this);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdOpenJob_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdOpenJob.CurrentCell.ColumnIndex == 0)
                {
                    lblhelp1.Visible = true;
                }
                if (GrdOpenJob.CurrentCell.ColumnIndex == 1)
                {
                    lblhelp1.Visible = true;
                }
                if (GrdOpenJob.CurrentCell.ColumnIndex == 3)
                {

                    lblhelp2.Visible = true;
                }
                if (GrdOpenJob.RowCount > 1)
                {
                    lblDelRow.Visible = true;
                }
                else
                {
                    lblDelRow.Visible = false;
                }
                lblRowIns.Visible = true;
                if (Convert.ToString(GrdOpenJob.CurrentRow.Cells[1].Value) == "")
                {
                    GrdOpenJob.CurrentRow.Cells[6].ReadOnly = true;
                }
                else
                {
                    GrdOpenJob.CurrentRow.Cells[6].ReadOnly = false;
                }
                //if (GrdOpenJob.CurrentCell.ColumnIndex == 6 || GrdOpenJob.CurrentCell.ColumnIndex == 1)
                //{
                //    jobqty();
                //}
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void jobqty()
        {
            for (int i = 0; i <= GrdOpenJob.Rows.Count - 1; i++)
            {
                if (Convert.ToString(Convert.ToString(GrdOpenJob.Rows[i].Cells[0].Value)) != "")
                {
                    string balqty = SW.SWGet_NameTwo("BalQty", "viwopenjobcardqty", "JobCardNo", Convert.ToString(GrdOpenJob.Rows[i].Cells[0].Value), "PartCode", Convert.ToString(GrdOpenJob.Rows[i].Cells[1].Value));
                    double baljobqty = balqty == "" ? 0.00 : Convert.ToDouble(balqty);
                    if (Convert.ToDouble(GrdOpenJob.Rows[i].Cells[6].Value) > 0)
                    {
                        if (baljobqty < Convert.ToDouble(GrdOpenJob.Rows[i].Cells[6].Value))
                        {
                            MessageBox.Show("Balance JobCard Qty is " + baljobqty + "", SW.strCompanyName);
                            GrdOpenJob.Rows[i].Cells[6].Value = 0.00;
                        }
                    }
                }
            }
        }
        private void GrdOpenJob_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdOpenJob.CurrentCell.ColumnIndex == 0)
                {
                    lblhelp1.Visible = false;
                }
                if (GrdOpenJob.CurrentCell.ColumnIndex == 1)
                {
                    lblhelp1.Visible = false;
                }
                if (GrdOpenJob.CurrentCell.ColumnIndex == 3)
                {
                    lblhelp2.Visible = false;
                }
                if (GrdOpenJob.RowCount > 1)
                {
                    lblDelRow.Visible = true;
                }
                else
                {
                    lblDelRow.Visible = false;
                }
                lblRowIns.Visible = false;
               // //jobqty();
                //if (GrdOpenJob.CurrentCell.ColumnIndex == 6 || GrdOpenJob.CurrentCell.ColumnIndex == 1)
                //{
                //    jobqty();
                //}
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmOpenJob_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWGridColor(GrdOpenJob);
                SW.SWRowHeaderNo(GrdOpenJob);
                SW.SWGridColor(GrdViwOpenJob);
                SW.SWRowHeaderNo(GrdViwOpenJob);
                SW.SWRowHeaderNo(GrdBinnew);
                SW.SWGridColor(GrdBinnew);
                SW.SetFunctionalrights("Stores", "JobCard Wise Opening");

                DtData6.Columns.Add(new DataColumn("EntryNo", typeof(string)));
                DtData6.Columns.Add(new DataColumn("JobCardNo", typeof(string)));
                DtData6.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                DtData6.Columns.Add(new DataColumn("RetItemCode", typeof(string)));
                DtData6.Columns.Add(new DataColumn("BarCode", typeof(string)));
                DtData6.Columns.Add(new DataColumn("Quantity", typeof(string)));
                DtData6.Columns.Add(new DataColumn("BinQty", typeof(string)));
                DtData6.Columns.Add(new DataColumn("LotNo", typeof(string)));
                DtData6.Columns.Add(new DataColumn("SINO", typeof(int)));
                DtData6.Columns.Add(new DataColumn("RowNo", typeof(int)));

                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                CodeGen();
                GrdOpenJob.Focus();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmOpenJob_KeyPress(object sender, KeyPressEventArgs e)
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
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdOpenJob_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdOpenJob);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmOpenJob_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                e.Cancel = true;
                SW.SetFunctionalrights("Stores", "JobCard Wise Opening");
                SW.SWCallSave(this, "EXIT");
                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdOpenJob_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdOpenJob);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("Stores", "JobCard Wise Opening");
                if (MdlAuto.StrAdd == "0")
                {
                    MessageBox.Show("Insert not allow", CompanyName);
                    return;
                }
                if (BtnSubmit.Text == "&Submit")
                {
                    StrAction = "Save";
                }
                else
                {
                    StrAction = "Update";
                }
                if (SW.ValidateForm(this))
                {
                    if (SW.SWGridValidate(GrdOpenJob))
                    {
                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            InsertHeader();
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
                    SW.SetFunctionalrights("Stores", "JobCard Wise Opening");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    GrdOpenJob.Rows.Clear();
                    StrAction = "Save";
                    CodeGen();
                    GrdOpenJob.Focus();
                    BtnSubmit.Enabled = true;
                    GrpBin.Visible = false;
                    GrdBinnew.Rows.Clear();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdOpenJob_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    if (GrdOpenJob.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("JobCard");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OpenJob");
                        FrmV.Show(this);
                    }
                    if (GrdOpenJob.CurrentCell.ColumnIndex == 1)
                    {
                        //Callsearch("PartNo");
                        //SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OpenJob");
                        //FrmV.Show(this);
                    }
                    if (Convert.ToString(GrdOpenJob.CurrentRow.Cells[0].Value) != "")
                    {
                        if (GrdOpenJob.CurrentCell.ColumnIndex == 3)
                        {
                            Callsearch("code");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OpenJob");
                            FrmV.Show(this);
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TpMatOpen_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TpMatOpen.SelectedTab.Text == "View")
                {
                    //GrdViwOpenJob.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                    TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                    {
                        TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                    }
                    FillGrid();
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    BtnSubmit.Enabled = false;
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        //GrdOpenJob.Rows.Clear();
                        SW.SWCntrlsClear(this);
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        CodeGen();
                        BtnSubmit.Enabled = true;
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

        private void TxtSEntryNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {


                if (TxtSLocCode.Text != "")
                {


                    Callsearch("EntryNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OpenJob");
                    FrmV.Show(this);
                }
                else
                {
                    MessageBox.Show("LocationCode is must");
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEntryNo_Enter(object sender, EventArgs e)
        {
            try
            {
                lblEdit.Visible = true;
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
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {

                        if (TxtSLocCode.Text != "")
                        {
                            Callsearch("EntryNo");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OpenJob");
                            FrmV.Show(this);
                        }
                        else
                        {
                            MessageBox.Show("LocationCode is must");
                        }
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEntryNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {


                    if (TxtSLocCode.Text != "")
                    {
                        Callsearch("EntryNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OpenJob");
                        FrmV.Show(this);
                    }
                    else
                    {
                        MessageBox.Show("LocationCode is must");
                    }
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEntryNo_Leave(object sender, EventArgs e)
        {
            try
            {
                lblEdit.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEntryNo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                //GrdViwOpenJob.Rows.Clear();
                if (TxtSEntryNo.Text != "")
                {
                    DataSet DS = new DataSet();
                    DS = BL.ViwJobCardOpen(FrmView.listvar, "Select","","","","");

                    int row = DS.Tables[0].Rows.Count;
                    if (row > 0)
                    {
                        GrdViwOpenJob.AutoGenerateColumns = false;
                        GrdViwOpenJob.DataSource = DS.Tables[0];
                    }
                    else
                    {
                        GrdViwOpenJob.AutoGenerateColumns = false;
                        GrdViwOpenJob.DataSource = DS.Tables[0];
                        GrdViwOpenJob.Refresh();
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

        private void GrdViwOpenJob_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdViwOpenJob.CurrentRow.Cells[0].Value) != "" || Convert.ToString(GrdViwOpenJob.CurrentRow.Cells[0].Value) != null)
                {
                    if (GrdViwOpenJob.CurrentCell.ColumnIndex == 5)
                    {
                        SW.SetFunctionalrights("Stores", "JobCard Wise Opening");
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        string sp = Convert.ToString(GrdViwOpenJob.CurrentRow.Cells[0].Value);
                        string[] sps;                    
                        DisplayDtTable(Convert.ToString(GrdViwOpenJob.CurrentRow.Cells[0].Value));
                        DisplayLotTable(Convert.ToString(GrdViwOpenJob.CurrentRow.Cells[0].Value));
                        sps = sp.Split("/".ToCharArray());
                        txtEntNo.Text = sps[0].Substring(sps[0].Length - 7, 7);
                        txtAccYear.Text = sps[1];
                        txtEntDate.Text = Convert.ToDateTime(GrdViwOpenJob.CurrentRow.Cells[1].Value).ToString("dd/MM/yyyy");
                        TpMatOpen.SelectedTab = Add;
                        SW.SWFormButtonStatus(this, "Update");
                        TpMatOpen.Focus();
                        BtnSubmit.Enabled = false;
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

        public void DisplayLotTable(String EntryNo)
        {
            try
            {
                DataSet Ds = new DataSet();
                Ds = BL.ViwJobCardOpen(EntryNo, "SelectLot", "", SWOT_MFG.MdlAuto.StrAccYear, "", "");
                DtData6 = Ds.Tables[0];
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdViwOpenJob_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdViwOpenJob);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdViwOpenJob_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdViwOpenJob);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void FillGrid1()
        {
          /*  GrdViwOpenJob.Rows.Clear();
            DataSet DS = new DataSet();
            DS = BL.ViwJobCardOpen("", "ShowAll", "", SWOT_MFG.MdlAuto.StrAccYear, "", "");
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GrdViwOpenJob.Rows.Add();
                    GrdViwOpenJob.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["EntryNo"].ToString();
                    GrdViwOpenJob.Rows[i].Cells[1].Value = Convert.ToDateTime(DS.Tables[0].Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                    GrdViwOpenJob.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["JobcardNo"].ToString();
                    GrdViwOpenJob.Rows[i].Cells[3].Value = DS.Tables[0].Rows[i]["PartCode"].ToString();
                    GrdViwOpenJob.Rows[i].Cells[4].Value = DS.Tables[0].Rows[i]["Qty"].ToString();


                }
            }*/

            DataSet DS = new DataSet();
            DS = BL.ViwJobCardOpen("", "ShowAll", "", SWOT_MFG.MdlAuto.StrAccYear, "", "");
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                GrdViwOpenJob.AutoGenerateColumns = false;
                GrdViwOpenJob.DataSource = DS.Tables[0];

            }
            else
            {
                GrdViwOpenJob.AutoGenerateColumns = false;
                GrdViwOpenJob.DataSource = DS.Tables[0];
                GrdViwOpenJob.Refresh();
            }
        }
        private void FillGrid()
        {
            //GrdViwOpenJob.Rows.Clear();
            DataSet DS = new DataSet();
            DS = BL.ViwJobCardOpen(TxtSEntryNo.Text , "Fill", TxtSLocCode.Text, SWOT_MFG.MdlAuto.StrAccYear, TxtFrom .Text ,TxtTo .Text );
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                GrdViwOpenJob.AutoGenerateColumns = false;
                GrdViwOpenJob.DataSource = DS.Tables[0];
            }
            else
            {
                GrdViwOpenJob.AutoGenerateColumns = false;
                GrdViwOpenJob.DataSource = DS.Tables[0];
                GrdViwOpenJob.Refresh();
            }
                //for (int i = 0; i < row; i++)
                //{
                //    GrdViwOpenJob.Rows.Add();
                //    GrdViwOpenJob.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["EntryNo"].ToString();
                //    GrdViwOpenJob.Rows[i].Cells[1].Value = Convert.ToDateTime(DS.Tables[0].Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                //    GrdViwOpenJob.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["JobcardNo"].ToString();
                //    GrdViwOpenJob.Rows[i].Cells[3].Value = DS.Tables[0].Rows[i]["PartCode"].ToString();
                //    GrdViwOpenJob.Rows[i].Cells[4].Value = DS.Tables[0].Rows[i]["Qty"].ToString();
                //}
            
        }
       
        public void DisplayDtTable(String EntryNo)
        {
            try
            {
                GrdOpenJob.Rows.Clear();
                DataSet DS = new DataSet();
                DS = BL.ViwJobCardOpen(EntryNo, "SelectDt","",SWOT_MFG.MdlAuto.StrAccYear,"","");
                int row = DS.Tables[0].Rows.Count;
                if (row > 0)
                {
                    for (int i = 0; i < row; i++)
                    {
                        GrdOpenJob.Rows.Add();

                        TxtLocCode.Text = DS.Tables[0].Rows[i]["LocationCode"].ToString();
                        TxtLocName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", DS.Tables[0].Rows[i]["LocationCode"].ToString());
                        TxtRemarks.Text=  DS.Tables[0].Rows[i]["Remarks"].ToString();
                       
                        GrdOpenJob.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["JobCardNo"].ToString();
                        GrdOpenJob.Rows[i].Cells[1].Value = DS.Tables[0].Rows[i]["PartCode"].ToString();
                        GrdOpenJob.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["PartName"].ToString();
                        GrdOpenJob.Rows[i].Cells[3].Value = DS.Tables[0].Rows[i]["RetItemCode"].ToString();
                        GrdOpenJob.Rows[i].Cells[4].Value = DS.Tables[0].Rows[i]["RetItemName"].ToString();
                        GrdOpenJob.Rows[i].Cells[5].Value = DS.Tables[0].Rows[i]["Uom"].ToString();
                        GrdOpenJob.Rows[i].Cells[6].Value = DS.Tables[0].Rows[i]["Qty"].ToString();
                        GrdOpenJob.Rows[i].Cells[7].Value = DS.Tables[0].Rows[i]["LotNo"].ToString();
                        GrdOpenJob.Rows[i].Cells[9].Value = DS.Tables[0].Rows[i]["Rate"].ToString(); 
                        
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

                TxtSEntryNo.Clear();
                TxtSLocCode.Clear();
                TxtSLocName.Clear();
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                }
                FillGrid1();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
          
        }

        private void GrdOpenJob_Validated(object sender, EventArgs e)
        {
           // jobqty();
        }

        private void TxtLocCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OpenJob");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OpenJob");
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

        private void TxtLocCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OpenJob");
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

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            txtEntDate.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
        }

        private void DTP1_Validated(object sender, EventArgs e)
        {
            if (txtEntDate.Text != "")
            {
                SW.IsDate(txtEntDate.Text);
                string date = txtEntDate.Text;
                DateTime dStDate = Convert.ToDateTime(date);
            }
        }

        private void TxtSLocCode_DoubleClick(object sender, EventArgs e)
        {

            try
            {
                Callsearch("SLocation");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OpenJob");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void TxtSLocCode_Enter(object sender, EventArgs e)
        {
            label8.Visible = true;
        }

        private void TxtSLocCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("SLocation");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OpenJob");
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
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void TxtSLocCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("SLocation");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OpenJob");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void TxtSLocCode_Leave(object sender, EventArgs e)
        {
            label8.Visible = false;
        }

        private void TxtFrom_Enter(object sender, EventArgs e)
        {
            try
            {
                LblSDate.Visible = false;
                if (TxtFrom.Text != "")
                {
                    if (TxtFrom.Text.Length < 10)
                    {
                        SW.IsDate(TxtFrom.Text);
                        TxtFrom.Clear();
                        TxtFrom.Focus();
                    }
                    else
                    {
                        if (TxtTo.Text != "")
                        {
                            if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                            {
                                TxtFrom.Text = "";
                                TxtFrom.Focus();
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

        private void TxtFrom_KeyPress(object sender, KeyPressEventArgs e)
        {

            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        SW.SWDate(keyascii, TxtFrom);
                        e.Handled = true;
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
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtFrom_Leave(object sender, EventArgs e)
        {
            try
            {
                LblSDate.Visible = false;
                if (TxtFrom.Text != "")
                {
                    if (TxtFrom.Text.Length < 10)
                    {
                        SW.IsDate(TxtFrom.Text);
                        TxtFrom.Clear();
                        TxtFrom.Focus();
                    }
                    else
                    {
                        if (TxtTo.Text != "")
                        {
                            if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                            {
                                TxtFrom.Text = "";
                                TxtFrom.Focus();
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

        private void DTP5_Validated(object sender, EventArgs e)
        {

            try
            {
                if (TxtFrom.Text != "")
                {
                    if (TxtTo.Text != "")
                    {
                        if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                        {
                            TxtFrom.Text = "";
                            TxtFrom.Focus();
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

        private void DTP5_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtFrom.Text = Convert.ToDateTime(DTP5.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTo_Enter(object sender, EventArgs e)
        {
            try
            {
                LblSDate.Visible = false;
                if (TxtFrom.Text != "")
                {
                    if (TxtFrom.Text.Length < 10)
                    {
                        SW.IsDate(TxtFrom.Text);
                        TxtFrom.Clear();
                        TxtFrom.Focus();
                    }
                    else
                    {
                        if (TxtTo.Text != "")
                        {
                            if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                            {
                                TxtFrom.Text = "";
                                TxtFrom.Focus();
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

        private void TxtTo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        SW.SWDate(keyascii, TxtTo);
                        e.Handled = true;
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
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTo_Leave(object sender, EventArgs e)
        {
            try
            {
                LblSDate.Visible = false;
                if (TxtFrom.Text != "")
                {
                    if (TxtFrom.Text.Length < 10)
                    {
                        SW.IsDate(TxtFrom.Text);
                        TxtFrom.Clear();
                        TxtFrom.Focus();
                    }
                    else
                    {
                        if (TxtTo.Text != "")
                        {
                            if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                            {
                                TxtFrom.Text = "";
                                TxtFrom.Focus();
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

        private void button2_Click(object sender, EventArgs e)
        {
            if (TxtSLocCode.Text != "")
            {
                FillGrid();
            }

            else
            {
                MessageBox.Show("Location should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
        }

        private void button1_Click(object sender, EventArgs e)
        {
            try
            {
                TxtSEntryNo.Clear();
                TxtSLocCode.Clear();
                TxtSLocName.Clear();
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                }
                FillGrid1();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocCode_TextChanged(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                GrdOpenJob.Rows.Clear();
                CodeGen();
            }
        }

        private void DTP6_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtTo .Text = Convert.ToDateTime(DTP6.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP6_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtTo.Text != "")
                {
                    if (TxtFrom.Text != "")
                    {
                        if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtFrom.Text), Convert.ToDateTime(TxtTo.Text), "From Date") == false)
                        {
                            TxtTo.Text = "";
                            TxtTo.Focus();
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

        private void GrdOpenJob_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            if (Convert.ToString(GrdOpenJob.CurrentRow.Cells[0].Value) != "" && Convert.ToString(GrdOpenJob.CurrentRow.Cells[1].Value) != "")
            {
                ////string b = SW.SWGet_NameTwo("BinRequired", "Tbl_FlowProcessDt", "ItemCode", Convert.ToString(GrdOpenJob.CurrentRow.Cells[1].Value), "RetItemCode", Convert.ToString(GrdOpenJob.CurrentRow.Cells[3].Value));
               // string b = SW.SWGet_NameTwo("BinRequired", "Tbl_FlowProcessDt", "ItemCode", Convert.ToString(GrdJobcard.CurrentRow.Cells[1].Value), "OpNo", "10");

                //int opno = Convert.ToInt16(SW.SWGet_NameTwo("OpNo", "Tbl_FlowProcessDt", "ItemCode", Convert.ToString(GrdJobcard.CurrentRow.Cells[1].Value), "RetItemCode", Convert.ToString(GrdJobcard.CurrentRow.Cells[4].Value)));

                //if (opno == 10 && string.IsNullOrEmpty(Convert.ToString(GrdJobcard.CurrentRow.Cells[21].Value)))
                //{
                //    MessageBox.Show("LotNo Should Be Must", SW.strCompanyName);
                //    return;
                //}


                //////if (b == null || b == "") b = "0";
                //////int a = Convert.ToInt16(b);
                //////if (a == 1)
                {
                    if (GrdOpenJob.CurrentCell.ColumnIndex == 8)
                    {
                        TxtBinItemCode.Text = Convert.ToString(GrdOpenJob.CurrentRow.Cells[4].Value);
                        TxtBinItemName.Text = Convert.ToString(GrdOpenJob.CurrentRow.Cells[5].Value);
                        TxtBinJobcard.Text = Convert.ToString(GrdOpenJob.CurrentRow.Cells[0].Value);
                        TxtBinQty.Text = Convert.ToString(GrdOpenJob.CurrentRow.Cells[6].Value);
                        TxtBinLotNo.Text = Convert.ToString(GrdOpenJob.CurrentRow.Cells[7].Value);

                        
                        GrpBin.Visible = true;
                        GrpBin.BringToFront();

                        if (DtData6.Rows.Count >= 1)
                        {
                            FillBillGrid(DtData6, "DtData6");
                        }

                    }
                }
            }
        }
        private void FillBillGrid(DataTable DataTab, string st)
        {
            try
            {
                if (!string.IsNullOrEmpty(Convert.ToString(GrdOpenJob.CurrentRow.Cells[0].Value)))
                {
                    string str = null;
                    str = DataTab.ToString();
                    if (st == "DtData6")
                    {
                        GrdBinnew.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        double z = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {

                            if ((DtData6.Rows[inti]["EntryNo"].ToString() == TxtLocCode.Text + txtEntNo.Text + "/" + txtAccYear.Text.Trim()) & (DtData6.Rows[inti]["JobCardNo"].ToString() == Convert.ToString(GrdOpenJob.CurrentRow.Cells[0].Value)) & (DtData6.Rows[inti]["ItemCode"].ToString() == Convert.ToString(GrdOpenJob.CurrentRow.Cells[1].Value)) & (DtData6.Rows[inti]["RetItemCode"].ToString() == Convert.ToString(GrdOpenJob.CurrentRow.Cells[3].Value)))
                            {
                                GrdBinnew.Rows.Add();
                                GrdBinnew.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["BarCode"].ToString();
                                GrdBinnew.Rows[intr].Cells[1].Value = DataTab.Rows[inti]["BinQty"].ToString();
                                z = z + Convert.ToDouble(GrdBinnew.Rows[intr].Cells[1].Value);
                                intr += 1;
                            }
                        }
                        TxtBinTotalQty.Text = z.ToString();
                        SW.SWRowHeaderNo(GrdBinnew);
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

        private void BtnBarcodeGenerate_Click(object sender, EventArgs e)
        {
            Int16 BinRequired = 0;
            //BinRequired = Convert.ToInt16(SW.SWGet_NameTwo("BinRequired", "Tbl_FlowProcessDt", "ItemCode", Convert.ToString(GrdJobcard.CurrentRow.Cells[1].Value), "RetItemCode", Convert.ToString(GrdJobcard.CurrentRow.Cells[4].Value)));
            //if (BinRequired == 0)
            //{
            //    GrdBinnew.Columns[0].ReadOnly = false;
            //    GrdBinnew.Columns[1].ReadOnly = false;
            //    return;

            //}
            //else
            //{
            //    GrdBinnew.Columns[0].ReadOnly = true;
            //    GrdBinnew.Columns[1].ReadOnly = true;

            //}

            Double b = Convert.ToDouble(SW.SWGet_NameTwo("BinQty", "Tbl_FlowProcessDt", "ItemCode", Convert.ToString(GrdOpenJob.CurrentRow.Cells[1].Value), "RetItemCode", Convert.ToString(GrdOpenJob.CurrentRow.Cells[3].Value)));
            // Double a = Convert.ToDouble(TxtBinAccQty.Text);
            Double a = Convert.ToDouble(TxtBinQty.Text);
            DataTable dtf = new DataTable();

            double h = a / b;
            h = double.Parse(h.ToString().Split('.')[0]);
            double g = a % b;
            double z = 0.00;
            GrdBinnew.Rows.Clear();

            if (DtData6.Rows.Count > 0)
            {
                var Results=from  Row in DtData6.AsEnumerable()
                            where Row.Field<string>("LotNo") == TxtBinLotNo.Text
                            select Row;
                if (Results.Any())
                {
                    dtf = Results.CopyToDataTable();
                }
                if (dtf.Rows.Count > 0)
                {
                    int k = dtf.Rows.Count + 1;
                    for (int i = 0; i < h; i++)
                    {
                        GrdBinnew.Rows.Add();
                        GrdBinnew.Rows[i].Cells[0].Value = Convert.ToString(TxtBinLotNo.Text) + "-OB" + Convert.ToInt16(i + k);
                        GrdBinnew.Rows[i].Cells[1].Value = Convert.ToString(b);
                        z = z + Convert.ToDouble(GrdBinnew.Rows[i].Cells[1].Value);
                    }
                }
                else
                {
                    for (int i = 0; i < h; i++)
                    {
                        GrdBinnew.Rows.Add();
                        GrdBinnew.Rows[i].Cells[0].Value = Convert.ToString(TxtBinLotNo.Text) + "-OB" + Convert.ToInt16(i + 1);
                        GrdBinnew.Rows[i].Cells[1].Value = Convert.ToString(b);
                        z = z + Convert.ToDouble(GrdBinnew.Rows[i].Cells[1].Value);
                    }
                }
            }
            else
            {

                for (int i = 0; i < h; i++)
                {
                    GrdBinnew.Rows.Add();
                    GrdBinnew.Rows[i].Cells[0].Value = Convert.ToString(TxtBinLotNo.Text) + "-OB" + Convert.ToInt16(i + 1);
                    GrdBinnew.Rows[i].Cells[1].Value = Convert.ToString(b);
                    z = z + Convert.ToDouble(GrdBinnew.Rows[i].Cells[1].Value);
                }
            }
            if (g > 0)
            {
                if (GrdBinnew.Rows.Count != 1)
                {
                    int v = GrdBinnew.Rows.Count - 1;
                    String d = Convert.ToString(GrdBinnew.Rows[v - 1].Cells[0].Value);
                    int f = Convert.ToInt16(d.Substring(Convert.ToString(TxtBinLotNo.Text).Length + 2));
                    GrdBinnew.Rows.Add();
                    GrdBinnew.Rows[v].Cells[0].Value = Convert.ToString(TxtBinLotNo.Text) + "-OP" + Convert.ToInt16(f + 1);
                    GrdBinnew.Rows[v].Cells[1].Value = Convert.ToString(g);
                    z = z + Convert.ToDouble(GrdBinnew.Rows[v].Cells[1].Value);
                }
                else
                {
                    GrdBinnew.Rows.Add();
                    GrdBinnew.Rows[0].Cells[0].Value = Convert.ToString(TxtBinLotNo.Text) + "-OP" + Convert.ToInt16(1);
                    GrdBinnew.Rows[0].Cells[1].Value = Convert.ToString(g);
                    z = z + Convert.ToDouble(GrdBinnew.Rows[0].Cells[1].Value);
                }

            }
            SW.SWRowHeaderNo(GrdBinnew);
            TxtBinTotalQty.Text = z.ToString();
            //double h = 5 / 2;
            //double g = 5 % 2;
        }

        private void BtnBinOK_Click(object sender, EventArgs e)
        {
            try
            {
                Double Qty = Convert.ToDouble(GrdOpenJob.CurrentRow.Cells[6].Value);
                Double count = 0.0, count1 = 0.0;
                Double a = 0.0, a1 = 0.0;

                for (int i = 0; i < GrdBinnew.Rows.Count - 1; i++)
                {
                    if (Convert.ToString(GrdBinnew.Rows[i].Cells[0].Value) == "" || Convert.ToString(GrdBinnew.Rows[i].Cells[0].Value) == null)
                    {
                        MessageBox.Show("Bin No should not be empty", SW.strCompanyName);
                        GrdBinnew.Rows[i].Cells[1].Value = 0.00;
                        GrdBinnew.Rows.Clear();
                        goto Skip;
                    }
                    else
                    {
                        count = Convert.ToDouble(GrdBinnew.Rows[i].Cells[1].Value);
                        a = a + count;
                    }
                }
                if (Qty == a)
                {
                    DataTable_Bin();
                    GrpBin.Visible = false;
                    lblhelp.Visible = false;
                    lblhelp1.Visible = false;
                    lbldate.Visible = false;
                }
                else
                {
                    MessageBox.Show("Check the Accepted Quantity::" + Qty, SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    GrdBinnew.Focus();
                    return;
                }

                //BL.PrdBinInsert(TxtLocationCode.Text + TxtEntryno.Text + "/" + TxtAccYear.Text, TxtBinJobcard.Text, TxtBinItemCode.Text, txtMainItemCode.Text, 0, 0, "", "BtnProcess", DtAllocate6);

            Skip:
                return;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        public void DataTable_Bin()
        {
            try
            {
                string com = TxtLocCode.Text + txtEntNo.Text + "/" + txtAccYear.Text;
                BinDataDel(DtData6);

                for (int i = 0; i < GrdBinnew.RowCount - 1; i++)
                {
                    DRow6 = DtData6.NewRow();
                    DRow6["EntryNo"] = Convert.ToString(com);
                    DRow6["JobCardNo"] = Convert.ToString(GrdOpenJob.CurrentRow.Cells[0].Value);
                    DRow6["ItemCode"] = Convert.ToString(GrdOpenJob.CurrentRow.Cells[1].Value);
                    DRow6["RetItemCode"] = Convert.ToString(GrdOpenJob.CurrentRow.Cells[3].Value);
                    DRow6["Quantity"] = Convert.ToString(GrdOpenJob.CurrentRow.Cells[6].Value);
                    DRow6["LotNo"] = TxtBinLotNo.Text;
                    DRow6["BarCode"] = Convert.ToString(GrdBinnew.Rows[i].Cells[0].Value);
                    DRow6["BinQty"] = Convert.ToString(GrdBinnew.Rows[i].Cells[1].Value);
                    DRow6["SINO"] = Convert.ToInt16(i + 1);
                    DRow6["RowNo"] = Convert.ToInt16(GrdOpenJob.CurrentCell.RowIndex + 1);
                    DtData6.Rows.Add(DRow6);
                    DtAllocate6 = DtData6;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BinDataDel(DataTable DT2)
        {
            try
            {
                string VntSchNo;
                VntSchNo = Convert.ToString(TxtLocCode.Text) + Convert.ToString(txtEntNo.Text) + "/" + Convert.ToString(txtAccYear.Text);
                int j = 0;
                j = DT2.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        string ItemCode = Convert.ToString(GrdOpenJob.CurrentRow.Cells[1].Value);
                        string JobCardNo = Convert.ToString(GrdOpenJob.CurrentRow.Cells[0].Value);
                        string RetItemCode = Convert.ToString(GrdOpenJob.CurrentRow.Cells[3].Value);
                        if ((DtData6.Rows[j - 1]["EntryNo"].ToString() == VntSchNo & (DtData6.Rows[j - 1]["ItemCode"].ToString() == ItemCode) & (DtData6.Rows[j - 1]["JobCardNo"].ToString() == JobCardNo) & (DtData6.Rows[j - 1]["RetItemCode"].ToString() == RetItemCode)))
                        {
                            DtData6.Rows.Remove(DtData6.Rows[j - 1]);
                        }
                        j -= 1;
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

        private void BtnBinCancel_Click(object sender, EventArgs e)
        {
            try
            {
                GrpBin.Visible = false;
                GrdBinnew.Rows.Clear();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        public void GenerateBarCode()
        {
            DataTable dt = new DataTable();
            DataTable ds = new DataTable();
            byte[] imgbyte = null;
            int Max = DtAllocate6.Rows.Count;
            // string com = TxtLocationCode.Text + "" + TxtEntNo.Text + "/" + TxtAccYear.Text;
            if (Max > 0)
            {
                for (int i = 0; i < Max; i++)
                {
                    using (System.IO.MemoryStream ms = new System.IO.MemoryStream())
                    {

                        string BRCode = DtAllocate6.Rows[i]["BarCode"].ToString();
                        var rslt = SW.GenerateBarCode(500, 200, BRCode);
                        rslt.Save(ms, System.Drawing.Imaging.ImageFormat.Jpeg);
                        imgbyte = ms.ToArray();

                        dt = BL.GetJobCardOpen("InsertBRCode",BRCode, txtAccYear.Text, _intIncNo.ToString(), txtEntDate.Text,
                        ds, SWOT_MFG.MdlAuto.StrUserName, DtAllocate6, imgbyte,"");
                       // dt = BL.OpeningStock(TxtLocationCode.Text, BRCode, txtEntDate.Text, TxtAccYear.Text, cboType.Text, Incno, DtAllocate, DtAllocate1, DtAllocate2, txtRemarks.Text, MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), "InsertBRCode", DtAllocate7, imgbyte);
                        // dt = BL.BRgeneration("InsertBRCode", BRCode, imgbyte);
                    }
                }

            }
        }

        private void SetDBLogonForReport(ConnectionInfo connectionInfo, ReportDocument reportDocument)
        {
            Tables tables = reportDocument.Database.Tables;
            foreach (CrystalDecisions.CrystalReports.Engine.Table table in tables)
            {
                TableLogOnInfo tableLogonInfo = table.LogOnInfo;
                tableLogonInfo.ConnectionInfo = connectionInfo;
                table.ApplyLogOnInfo(tableLogonInfo);
            }
        }
        public void print()
        {
            string com = TxtLocCode.Text + "" + txtEntNo.Text + '/' + txtAccYear.Text;
            //string grn = TxtLocationCode.Text + TxtGrnNo.Text + "/" + TxtAccYear.Text;
            DataSet DS = new DataSet();
            DS = BL.ViwJobCardOpen(com, "GetBarCode", "", "", "", "");
         //   DS = BL.OpeningStockSelectDt("GetBarCode", "com", "", "", "", "");
            if (DS.Tables[0].Rows.Count > 0)
            {
                for (int i = 0; i < DS.Tables[0].Rows.Count; i++)
                {
                    SW.Readinifile();
                    RptOut = new ReportDocument();
                    string PathNew = Path.GetDirectoryName(Application.StartupPath).Replace("bin", "");
                    String reportPath = String.Format("{0}" + "Reports\\OpJobBarcode.rpt", PathNew);
                    //string reportPath = String.Format("{0}" + repPath, Path.GetDirectoryName(Application.StartupPath).Replace("bin", ""));
                    //string reportPath = String.Format("{0}" + "bin\\Debug\\Reports\\Bar1.rpt", PathNew);
                    RptOut.Load(reportPath);
                    ConnectionInfo connectionInfo = new ConnectionInfo();
                    connectionInfo.ServerName = SW.ini_SERVERNAME.Trim();
                    connectionInfo.DatabaseName = SW.ini_DATABASENAME.Trim();
                    connectionInfo.UserID = SW.ini_USERID.Trim();
                    connectionInfo.Password = SW.ini_PASSWORD.Trim();
                    SetDBLogonForReport(connectionInfo, RptOut);
                    // string strFormula = ("({Tbl_ItemMaster.ItemCode} = '") + DS.Tables[0].Rows[i]["ItemCode"].ToString() + "') and ({Tbl_ItemMaster.ItemName} = '" + DS.Tables[0].Rows[i]["ItemName"].ToString() + "')";
                    string data = DS.Tables[0].Rows[i]["BarCode"].ToString();


                    // string data = "GLO0031700005";
                    string strFormula = "({Tbl_OpenJobCardLot.BarCode} = '" + data.ToString() + "')";

                    //  string strFormula = "({Tbl_ItemMaster.ItemCode} = '" + txtItemcode.Text + "')";
                    //string strFormula = ("({Tbl_SupGrnLot.GrnNo} = ") + data.ToString() + ")";
                    //FrmRptView frmrep1 = new FrmRptView("Reports//Bar1.rpt", strFormula, "all", "", "", 0, "");
                    //  frmrep1.Show();
                    // int ncopy = Convert.ToInt32(DS.Tables[0].Rows[i]["BinQty"]);

                   // int ncopy = Convert.ToInt32(DtAllocate7.Rows[i]["LotQty"]);
                    //if (Copy > 1)
                    //{
                    //    ncopy = (Copy / 2) + 1;
                    //}
                    //else
                    //{
                    //    ncopy = 1;
                    //}

                    SetDBLogonForReport(connectionInfo, RptOut);
                    RptOut.RecordSelectionFormula = strFormula;
                   // for (int j = 0; j < ncopy; j++)
                    {
                        RptOut.PrintToPrinter(1, true, 0, 0);
                    }
                    RptOut.Close();
                    RptOut.Dispose();



                }
            }

        }

        private void BtnBrowse_Click(object sender, EventArgs e)
        {
            OpenFileDialog ofd = new OpenFileDialog();
            ofd.Filter = "Excel Files (*.xls;*.xlsx)|*.xls;*.xlsx";

            if (ofd.ShowDialog() == DialogResult.OK)
            {
                TxtFilePath.Text = ofd.FileName; // Show file path in TextBox
            }
        }

        private void BtnAllItem_Click(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {

                ////if (SW.ChkRecordsThree("Tbl_ItemOpenStkHd", "AccYear", TxtAccYear.Text, "ItemType", cboType.Text, "LocationCode", TxtLocationCode.Text) > 0)
                ////{
                ////    MessageBox.Show("AlreadyFinished", SW.strCompanyName);
                ////    return;
                ////}

                //   DisplayAllitem();
                //  MessageBox.Show("Process Completed Successfully", SW.strCompanyName);

                if (!string.IsNullOrEmpty(TxtFilePath.Text)) // Ensure file path is given
                {
                    FillGridWithExcelData(TxtFilePath.Text);
                }
                else
                {
                    MessageBox.Show("Please browse and select an Excel file.");
                }

            }
        }
        private void FillGridWithExcelData(string filePath)
        {
            //string sheetName = "Jobcard Opening Stock"; // Change if needed
            //DataTable dtExcel = LoadExcelToDataTable(filePath, sheetName);

            //if (dtExcel != null && dtExcel.Rows.Count > 0)
            //{
            //    GrdOpenJob.Rows.Clear();

            //    int counter = 1; // Start the sequence from 1

            //    foreach (DataRow row in dtExcel.Rows)
            //    {
            //        int rowIndex = GrdOpenJob.Rows.Add(); // Add new row to DataGridView

            //        // Generate JobcardNo with incremented sequence
            //        String a="Open Jobcard";
            //        int IncNo = SW.SWGetMaxCode("Tbl_OpenJobCard", "IncNo", "JobCardOpenType", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, a);
            //        string jobCardNumber = TxtLocCode.Text + "OPJC" + counter.ToString("D5") + "/" + SWOT_MFG.MdlAuto.StrAccYear;

            //        GrdOpenJob.Rows[rowIndex].Cells["JobcardNo"].Value = jobCardNumber;
            //        GrdOpenJob.Rows[rowIndex].Cells["ItemCode"].Value = row["ItemCode"].ToString();
            //        GrdOpenJob.Rows[rowIndex].Cells["ItemName"].Value = row["ItemName"].ToString();
            //        GrdOpenJob.Rows[rowIndex].Cells["ReturnItemCode"].Value = row["RetItemCode"].ToString();
            //        GrdOpenJob.Rows[rowIndex].Cells["ReturnItemName"].Value = row["RetItemName"].ToString();
            //        GrdOpenJob.Rows[rowIndex].Cells["Uom"].Value = SW.SWGet_Name("UOM", "Tbl_Itemhd", "itemcode", row["ItemCode"].ToString());
            //        GrdOpenJob.Rows[rowIndex].Cells["Quantity"].Value = row["Qty"].ToString();
            //        GrdOpenJob.Rows[rowIndex].Cells["Rate"].Value = "1.00";

            //        counter++; // Increment the sequence number
            //    }
            //}
            //else
            //{
            //    MessageBox.Show("No data found in the Excel file.");
            //}
            string sheetName = "Jobcard Opening Stock"; // Change if needed
            DataTable dtExcel = LoadExcelToDataTable(filePath, sheetName);

            if (dtExcel != null && dtExcel.Rows.Count > 0)
            {
                GrdOpenJob.Rows.Clear();

                String a = "Open Jobcard";
                int IncNo = SW.SWGetMaxCode("tbl_jobcard", "IncNo", "JobCardOpenType", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, a);
                // Assuming SW.SWGetMaxCode returns the last used IncNo, start from the next number
                IncNo = (IncNo > 0) ? IncNo : 1;

                foreach (DataRow row in dtExcel.Rows)
                {
                    int rowIndex = GrdOpenJob.Rows.Add(); // Add new row to DataGridView

                    // Generate JobcardNo using IncNo
                    string jobCardNumber = TxtLocCode.Text + "OPJC" + IncNo.ToString("D5") + "/" + SWOT_MFG.MdlAuto.StrAccYear;

                    GrdOpenJob.Rows[rowIndex].Cells["JobcardNo"].Value = jobCardNumber;
                    GrdOpenJob.Rows[rowIndex].Cells["ItemCode"].Value = row["ItemCode"].ToString();
                    GrdOpenJob.Rows[rowIndex].Cells["ItemName"].Value = row["ItemName"].ToString();
                    GrdOpenJob.Rows[rowIndex].Cells["ReturnItemCode"].Value = row["RetItemCode"].ToString();
                    GrdOpenJob.Rows[rowIndex].Cells["ReturnItemName"].Value = row["RetItemName"].ToString();
                    GrdOpenJob.Rows[rowIndex].Cells["Uom"].Value = SW.SWGet_Name("UOM", "Tbl_Itemhd", "itemcode", row["ItemCode"].ToString());
                    GrdOpenJob.Rows[rowIndex].Cells["Quantity"].Value = row["Qty"].ToString();
                    GrdOpenJob.Rows[rowIndex].Cells["Rate"].Value = "1.00";
                    GrdOpenJob.Rows[rowIndex].Cells["IncNo"].Value = IncNo;
                    int BomRev = SW.SWGetMaxValueOpening("Tbl_BOMRev", "RevNo", row["ItemCode"].ToString(), "PartCode", "", "");
                    int FlowRev = SW.SWGetMaxValueOpening("tbl_flowprocessrev", "RevNo", row["ItemCode"].ToString(), "ItemCode", "", "");
                    GrdOpenJob.Rows[rowIndex].Cells["BomRev"].Value = BomRev;
                    GrdOpenJob.Rows[rowIndex].Cells["FlowRev"].Value = FlowRev;
                    IncNo++; // Increment IncNo for the next row
                }
            }
            else
            {
                MessageBox.Show("No data found in the Excel file.");
            }


        }

        private DataTable LoadExcelToDataTable(string filePath, string sheetName)
        {
            DataTable dt = new DataTable();
            string fileExt = Path.GetExtension(filePath);

            // Choose correct OLEDB connection based on file type
            string connString = fileExt.ToLower() == ".xls"
                ? "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" + filePath + ";Extended Properties='Excel 8.0;HDR=YES;IMEX=1;'"
                : "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=" + filePath + ";Extended Properties='Excel 12.0 Xml;HDR=YES;IMEX=1;'";

            using (OleDbConnection conn = new OleDbConnection(connString))
            {
                try
                {
                    conn.Open();
                    string query = string.Format("SELECT * FROM [{0}$]", sheetName); // ✅ Fix: Use string.Format()
                    OleDbDataAdapter da = new OleDbDataAdapter(query, conn);
                    da.Fill(dt);
                }
                catch (Exception ex)
                {
                    MessageBox.Show("Error reading Excel: " + ex.Message);
                    return null;
                }
            }
            return dt;
        }
        private void Add_Click(object sender, EventArgs e)
        {

        }

        private void lbls2_Click(object sender, EventArgs e)
        {

        }

        private void Btndownload_Click(object sender, EventArgs e)
        {

              if (!string.IsNullOrWhiteSpace(TxtFilePath.Text)) // Check if TextBox is not empty
              {
                TxtFilePath.Clear(); // Clear the text box when the button is clicked
              }
                SaveFileDialog sfd = new SaveFileDialog();
                sfd.Filter = "Excel (*.xls)|*.xls";
                DataTable dtExcel = new DataTable();

                if (sfd.ShowDialog() == DialogResult.OK)
                {
                    string filePath = sfd.FileName;

                    // Initialize Excel Application
                    Microsoft.Office.Interop.Excel.Application xlApp = new Microsoft.Office.Interop.Excel.Application();
                    Microsoft.Office.Interop.Excel.Workbook xlWorkbook = xlApp.Workbooks.Add();

                    // First Sheet
                    Microsoft.Office.Interop.Excel.Worksheet xlWorksheet1 = (Microsoft.Office.Interop.Excel.Worksheet)xlWorkbook.Sheets[1];
                    xlWorksheet1.Name = "Jobcard Opening Stock";

                    // Headers for first sheet
                    string[] headers1 = { "ItemCode", "ItemName", "RetItemCode", "RetItemName", "Qty" };
                    for (int i = 0; i < headers1.Length; i++)
                    {
                        xlWorksheet1.Cells[1, i + 1] = headers1[i];
                        xlWorksheet1.Cells[1, i + 1].Font.Bold = true;
                    }

                    // Second Sheet
                    Microsoft.Office.Interop.Excel.Worksheet xlWorksheet2 = (Microsoft.Office.Interop.Excel.Worksheet)xlWorkbook.Sheets.Add(After: xlWorkbook.Sheets[xlWorkbook.Sheets.Count]);
                    xlWorksheet2.Name = "Opening Jobcard Details";

                    // Headers for second sheet
                    string[] headers2 = { "Item Code", "Item Name", "Customer PartNo", "Return ItemCode", "Return ItemName" };
                    for (int i = 0; i < headers2.Length; i++)
                    {
                        xlWorksheet2.Cells[1, i + 1] = headers2[i];
                        xlWorksheet2.Cells[1, i + 1].Font.Bold = true;
                    }

                    // Get data from BL.OpeningStockSelectDt
                    dtExcel = BL.ViwJobCardOpen1("","Opening Jobcard Details", "", "", "", "");

                    // Insert data into second sheet
                    if (dtExcel != null && dtExcel.Rows.Count > 0)
                    {
                        for (int row = 0; row < dtExcel.Rows.Count; row++)
                        {
                            xlWorksheet2.Cells[row + 2, 1] = dtExcel.Rows[row]["ItemCode"].ToString(); // Column 1: ItemCode
                            xlWorksheet2.Cells[row + 2, 2] = dtExcel.Rows[row]["ItemName"].ToString(); // Column 2: ItemName
                            xlWorksheet2.Cells[row + 2, 3] = dtExcel.Rows[row]["CustomerPartNo"].ToString(); // Column 3: CustomerPartNo
                            xlWorksheet2.Cells[row + 2, 4] = dtExcel.Rows[row]["RetItemCode"].ToString(); // Column 4: RetItemCode
                            xlWorksheet2.Cells[row + 2, 5] = dtExcel.Rows[row]["RetItemName"].ToString(); // Column 5: RetItemName
                        }
                    }

                    // Save and Open Excel
                    xlWorkbook.SaveAs(filePath);
                    xlWorkbook.Close();
                    xlApp.Quit();

                    // Open the Excel file automatically
                    System.Diagnostics.Process.Start(filePath);
                }
            
            
        }
    }
}
        
    
