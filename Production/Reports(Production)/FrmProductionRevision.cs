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
    public partial class FrmProductionRevision : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();

        public FrmProductionRevision()
        {
            InitializeComponent();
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

        private void btnHome_Click(object sender, EventArgs e)
         {
            if (TxtItemCode.Text == "")
            {
                MessageBox.Show("Item Code Should not be empty");
                return;
            }
            string date = "";
            string date1 = "";
            this.GrdAnne1.Clear(C1.Win.C1FlexGrid.ClearFlags.Style);
            DataTable Dt = new DataTable();
            DataTable Dt1 = new DataTable();
            C1.Win.C1FlexGrid.CellStyle cc = this.GrdAnne1.Styles.Add("ColumnColor");
            cc.BackColor = Color.LightBlue;
            C1.Win.C1FlexGrid.CellStyle cc1 = this.GrdAnne1.Styles.Add("ColumnColor1");
            cc1.BackColor = Color.Pink;
            C1.Win.C1FlexGrid.CellStyle cc2 = this.GrdAnne1.Styles.Add("ColumnColor2");
            cc2.BackColor = Color.Green;
            C1.Win.C1FlexGrid.CellStyle cc3 = this.GrdAnne1.Styles.Add("ColumnColor3");
            cc3.BackColor = Color.Yellow;
            if (Cmbtype.Text == "BOM")
            {
                Dt = BL.ProductionRevision(TxtItemCode.Text,"", "BOM");
                Dt1 = BL.ProductionRevision(TxtItemCode.Text,"", "BOMCHANGE");
                GrdAnne1.Rows.Count = 3;
                GrdAnne1.Cols.Count = 21;
                if (Dt.Rows.Count > 0)
                {
                    GrdAnne1.AllowMerging = AllowMergingEnum.RestrictCols;
                   
                   
                    GrdAnne1[2, 0] = "Rev No";
                    GrdAnne1[2, 1] = "Rev Date";
                    GrdAnne1[2, 2] = "Rev Reason";
                    GrdAnne1[2, 3] = "Item Code";
                    GrdAnne1[2, 4] = "Item Name";
                    GrdAnne1[2, 5] = "Quantity";
                    GrdAnne1[2, 6] = "UOM";
                    GrdAnne1[2, 7] = "Standard";
                    GrdAnne1[2, 8] = "Grade";
                    GrdAnne1[2, 9] = "Length";
                    GrdAnne1[2, 10] = "Width";
                    GrdAnne1[2, 11] = "Thickness";
                    GrdAnne1[2, 12] = "Drawing No";
                    GrdAnne1[2, 13] = "NCPB";
                    GrdAnne1[2, 14] = "FG Weight";
                    GrdAnne1[2, 15] = "Section Weight";
                    GrdAnne1[2, 16] = "Blank Weight";                  
                    GrdAnne1[2, 17] = "Revised By";
                    GrdAnne1.Cols[17].Width = 100;
                    GrdAnne1[2, 18] = "Revised Date";
                    GrdAnne1.Cols[18].Width = 100;
                    GrdAnne1[2, 19] = "Approved By";
                    GrdAnne1.Cols[19].Width = 100;
                    GrdAnne1[2, 20] = "Approved Date";
                    GrdAnne1.Cols[20].Width = 100;
                    GrdAnne1.Cols[4].Width = 350;
                    int RevNo = 0;
   
                    DataTable Found1 = new DataTable();
                    for (int i = 0; i < Dt.Rows.Count; i++)
                    {
                        GrdAnne1.Rows.Add();
                        if (RevNo != Convert.ToInt16(Dt.Rows[i]["RevNo"]))
                        {
                            RevNo = Convert.ToInt16(Dt.Rows[i]["RevNo"]);
                            GrdAnne1.Rows.Add();
                            GrdAnne1.Rows[GrdAnne1.Rows.Count - 2].Style = cc;
                          
                        }
                        var Results1 = from row in Dt1.AsEnumerable()
                                       where ((row.Field<int>("RevNo") == Convert.ToInt16(Dt.Rows[i]["RevNo"])) && (row.Field<string>("MaterialCode") == Convert.ToString(Dt.Rows[i]["MaterialCode"])))
                                       select row;
                        Found1.Rows.Clear();
                        if (Results1.Any())
                        {
                            Found1 = Results1.CopyToDataTable();
                        }
                        if (Found1.Rows.Count > 0)
                        {
                            GrdAnne1.Rows[GrdAnne1.Rows.Count - 1].Style = cc1;
                        }

                        if (Convert.ToDateTime(Dt.Rows[i]["RevDate"]).ToString("dd/MM/yyyy") != "01/01/1900")
                        {
                            date = Convert.ToDateTime(Dt.Rows[i]["RevDate"]).ToString("dd/MM/yyyy");
                        }

                        if (Convert.ToDateTime(Dt.Rows[i]["EntryDate"]).ToString("dd/MM/yyyy") != "01/01/1900")
                        {
                            date1 = Convert.ToDateTime(Dt.Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                        }

                        GrdAnne1[GrdAnne1.Rows.Count - 1, 0] = Dt.Rows[i]["RevNo"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 1] = date;
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 2] = Convert.ToString(Dt.Rows[i]["RevReason"]);
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 3] = Dt.Rows[i]["MaterialCode"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 4] = Dt.Rows[i]["ItemName"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 5] = Dt.Rows[i]["Quantity"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 6] = Dt.Rows[i]["UOM"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 7] = Dt.Rows[i]["Standard"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 8] = Dt.Rows[i]["Grade"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 9] = Dt.Rows[i]["Length"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 10] = Dt.Rows[i]["Width"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 11] = Dt.Rows[i]["Thickness"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 12] = Dt.Rows[i]["DrawingNo"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 13] = Dt.Rows[i]["NCPB"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 14] = Dt.Rows[i]["FGWeight"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 15] = Dt.Rows[i]["SectionWeight"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 16] = Dt.Rows[i]["BlankWeight"];                  
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 17] = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", Dt.Rows[i]["EmployeeCode"].ToString());
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 18] = date1;
                        String SSv = SW.SWGet_NameTwo("UserId", "Tbl_BomApproval", "ItemCode", TxtItemCode.Text, "RevNo", Dt.Rows[i]["RevNo"].ToString());
                        String SSv2 = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", SSv);
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 19] = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", SSv2);                  
                        string entrydate = SW.SWGet_NameTwo("EntryDate", "Tbl_BomApproval", "ItemCode", TxtItemCode.Text, "RevNo", Dt.Rows[i]["RevNo"].ToString());
                        if (entrydate == "" || entrydate == null)
                        {
                            GrdAnne1[GrdAnne1.Rows.Count - 1, 20] = "";
                        }
                        else
                        {
                            GrdAnne1[GrdAnne1.Rows.Count - 1, 20] = Convert.ToDateTime(SW.SWGet_NameTwo("EntryDate", "Tbl_BomApproval", "ItemCode", TxtItemCode.Text, "RevNo", Dt.Rows[i]["RevNo"].ToString())).ToString("dd/MM/yyyy");
                        }
                    }
                    
                    for (int i = 0; i < GrdAnne1.Cols.Count; i++)
                    {
                        GrdAnne1[0, i] = "BOM Revision History";
                        GrdAnne1[1, i] = "ITEM : " + TxtItemCode.Text + " - " + TxtItemName.Text;
                    }
                }
               
            }
            else if (Cmbtype.Text == "FLOW PROCESS")
            {
                Dt = BL.ProductionRevision(TxtItemCode.Text,"", "FLOWPROCESS");
                Dt1 = BL.ProductionRevision(TxtItemCode.Text,"", "FLOWPROCESSCHANGE");
                GrdAnne1.Rows.Count = 3;
                GrdAnne1.Cols.Count = 22;
                if (Dt.Rows.Count > 0)
                {
                    GrdAnne1.AllowMerging = AllowMergingEnum.RestrictCols;


                    GrdAnne1[2, 0] = "Rev No";
                    GrdAnne1[2, 1] = "Rev Date";
                    GrdAnne1[2, 2] = "Rev Reason";
                    GrdAnne1[2, 3] = "Operation Code";
                    GrdAnne1[2, 4] = "Operation Name";
                    GrdAnne1[2, 5] = "Operation Category";
                    GrdAnne1[2, 6] = "Status";
                    GrdAnne1[2, 7] = "DrawNo";
                    GrdAnne1[2, 8] = "Retrun ItemCode";
                    GrdAnne1[2, 9] = "Retrun ItemName";
                    GrdAnne1[2, 10] = "Setup Time";
                    GrdAnne1[2, 11] = "Weight";
                    GrdAnne1[2, 12] = "Location";
                    GrdAnne1[2, 13] = "Wiprate";
                    GrdAnne1[2, 14] = "Operation No";
                    GrdAnne1[2, 15] = "Inprocess Inspection";
                    GrdAnne1[2, 16] = "Operation Type";
                    GrdAnne1[2, 17] = "Drawing No Path";
                    GrdAnne1[2, 18] = "Revised By";
                    GrdAnne1.Cols[18].Width = 150;
                    GrdAnne1[2, 19] = "Revised Date";
                    GrdAnne1.Cols[19].Width = 100;
                    GrdAnne1[2, 20] = "Approved By";
                    GrdAnne1.Cols[20].Width = 150;
                    GrdAnne1[2, 21] = "Approved Date";
                    GrdAnne1.Cols[21].Width = 100;
                    DataTable Found1 = new DataTable();
                    int RevNo = 0;

                    for (int i = 0; i < Dt.Rows.Count; i++)
                    {
                        GrdAnne1.Rows.Add();
                        if (RevNo != Convert.ToInt16(Dt.Rows[i]["RevNo"]))
                        {
                            RevNo = Convert.ToInt16(Dt.Rows[i]["RevNo"]);
                            GrdAnne1.Rows.Add();
                            GrdAnne1.Rows[GrdAnne1.Rows.Count - 2].Style = cc;

                        }
                        var Results1 = from row in Dt1.AsEnumerable()
                                       where ((row.Field<int>("RevNo") == Convert.ToInt16(Dt.Rows[i]["RevNo"])) && (row.Field<string>("OPCode") == Convert.ToString(Dt.Rows[i]["OPCode"])))
                                       select row;
                        Found1.Rows.Clear();
                        if (Results1.Any())
                        {
                            Found1 = Results1.CopyToDataTable();
                        }
                        if (Found1.Rows.Count > 0)
                        {
                            GrdAnne1.Rows[GrdAnne1.Rows.Count - 1].Style = cc1;
                        }
                        if (Convert.ToDateTime(Dt.Rows[i]["RevDate"]).ToString("dd/MM/yyyy") != "01/01/1900")
                        {
                            date = Convert.ToDateTime(Dt.Rows[i]["RevDate"]).ToString("dd/MM/yyyy");
                        }

                        if (Convert.ToDateTime(Dt.Rows[i]["EntryDate"]).ToString("dd/MM/yyyy") != "01/01/1900")
                        {
                            date1 = Convert.ToDateTime(Dt.Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                        }

                        GrdAnne1[GrdAnne1.Rows.Count - 1, 0] = Dt.Rows[i]["RevNo"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 1] = date;
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 2] = Convert.ToString(Dt.Rows[i]["RevReason"]);
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 3] = Dt.Rows[i]["OpCode"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 4] = Dt.Rows[i]["OperationName"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 5] = Dt.Rows[i]["OpCategory"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 6] = Dt.Rows[i]["Status"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 7] = Dt.Rows[i]["DrawNo"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 8] = Dt.Rows[i]["RetItemCode"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 9] = Dt.Rows[i]["RetItemName"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 10] = Dt.Rows[i]["SetupTime"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 11] = Dt.Rows[i]["Weight"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 12] = Dt.Rows[i]["Location"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 13] = Dt.Rows[i]["Wiprate"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 14] = Dt.Rows[i]["OpNo"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 15] = Dt.Rows[i]["InprocessInspection"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 16] = Dt.Rows[i]["OpType"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 17] = Dt.Rows[i]["DrawingNoPath"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 18] = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", Dt.Rows[i]["EmployeeCode"].ToString());
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 19] = date1;
                        String SSv = SW.SWGet_Name("UserId", "Tbl_FlowProApproval", "ItemCode", TxtItemCode.Text);
                        String SSv2 = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", SSv);
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 20] = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", SSv2);
                        string entrydate = SW.SWGet_NameTwo("EntryDate", "Tbl_FlowProApproval", "ItemCode", TxtItemCode.Text, "RevNo", Dt.Rows[i]["RevNo"].ToString());
                        if (entrydate == "" || entrydate == null)
                        {
                            GrdAnne1[GrdAnne1.Rows.Count - 1, 21] = "";
                        }
                        else
                        {
                            GrdAnne1[GrdAnne1.Rows.Count - 1, 21] = Convert.ToDateTime(SW.SWGet_NameTwo("EntryDate", "Tbl_FlowProApproval", "ItemCode", TxtItemCode.Text, "RevNo", Dt.Rows[i]["RevNo"].ToString())).ToString("dd/MM/yyyy");
                        }
                    }

                    for (int i = 0; i < GrdAnne1.Cols.Count; i++)
                    {
                        GrdAnne1[0, i] = "Flow Process Revision History";
                        GrdAnne1[1, i] = "ITEM : " + TxtItemCode.Text + " - " + TxtItemName.Text;
                    }
                    GrdAnne1.Cols[8].Width = 100;
                    GrdAnne1.Cols[9].Width = 300;
                }
            }
            else
            {
                Dt = BL.ProductionRevision("", TxtItemCode.Text, "PRODUCTIONREVISION");
                Dt1 = BL.ProductionRevision("",TxtItemCode.Text, "PRODUCTIONREVISIONCHANGE");
                GrdAnne1.Rows.Count = 3;
                GrdAnne1.Cols.Count =10;
                if (Dt.Rows.Count > 0)
                {
                    GrdAnne1.AllowMerging = AllowMergingEnum.RestrictCols;


                    GrdAnne1[2, 0] = "Rev No";
                    GrdAnne1[2, 1] = "Rev Date";
                    GrdAnne1[2, 2] = "Rev Reason";
                    GrdAnne1[2, 3] = "Production Revision No";
                   // GrdAnne1[2, 4] = "Production Revision Date";
                    GrdAnne1[2, 4] = "Item Code";
                    GrdAnne1[2, 5] = "Item Name";
                    GrdAnne1[2, 6] = "Quantity";
                    GrdAnne1[2, 7] = "UOM";
                    GrdAnne1[2, 8] = "Revised By";
                    GrdAnne1.Cols[8].Width = 150;
                    GrdAnne1[2, 9] = "Revised Date";
                    //GrdAnne1[2, 10] = "Approved By";
                    //GrdAnne1.Cols[10].Width = 150;
                    //GrdAnne1[2, 11] = "Approved Date";
                    //GrdAnne1.Cols[11].Width = 100;
                    GrdAnne1.Cols[9].Width = 100;
                    GrdAnne1.Cols[5].Width = 300;

                    int RevNo = 0;

                    DataTable Found1 = new DataTable();
                    for (int i = 0; i < Dt.Rows.Count; i++)
                    {
                        GrdAnne1.Rows.Add();
                        if (RevNo != Convert.ToInt16(Dt.Rows[i]["RevNo"]))
                        {
                            RevNo = Convert.ToInt16(Dt.Rows[i]["RevNo"]);
                            GrdAnne1.Rows.Add();
                            GrdAnne1.Rows[GrdAnne1.Rows.Count - 2].Style = cc;

                        }
                        var Results1 = from row in Dt1.AsEnumerable()
                                       where ((row.Field<int>("RevNo") == Convert.ToInt16(Dt.Rows[i]["RevNo"])) && (row.Field<string>("GrdJobOrderNo") == Convert.ToString(Dt.Rows[i]["GrdJobOrderNo"])))
                                       select row;
                        Found1.Rows.Clear();
                        if (Results1.Any())
                        {
                            Found1 = Results1.CopyToDataTable();
                        }
                        if (Found1.Rows.Count > 0)
                        {
                            GrdAnne1.Rows[GrdAnne1.Rows.Count - 1].Style = cc1;
                        }
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 0] = Dt.Rows[i]["RevNo"];
                        if (Convert.ToDateTime(Dt.Rows[i]["RevDate"]).ToString("dd/MM/yyyy") != "01/01/1900")
                        {
                            date = Convert.ToDateTime(Dt.Rows[i]["RevDate"]).ToString("dd/MM/yyyy");
                        }

                        if (Convert.ToDateTime(Dt.Rows[i]["EntryDt"]).ToString("dd/MM/yyyy") != "01/01/1900")
                        {
                            date1 = Convert.ToDateTime(Dt.Rows[i]["EntryDt"]).ToString("dd/MM/yyyy");
                        }

                        GrdAnne1[GrdAnne1.Rows.Count - 1, 1] = date;
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 2] = Convert.ToString(Dt.Rows[i]["revreason"]);
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 3] = Dt.Rows[i]["GrdJobOrderNo"];
                        //GrdAnne1[GrdAnne1.Rows.Count - 1, 4] = Dt.Rows[i]["joborderdt"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 4] = Dt.Rows[i]["ItemCode"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 5] = Dt.Rows[i]["itemname"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 6] = Dt.Rows[i]["quantity"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 7] = Dt.Rows[i]["UOM"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 8] = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", Dt.Rows[i]["EmployeeCode"].ToString());
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 9] = date1;
                        //String SSv = SW.SWGet_Name("UserId", "Tbl_ItemApproval", "ItemCode", TxtItemCode.Text);
                        //String SSv2 = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", SSv);
                        //GrdAnne1[GrdAnne1.Rows.Count - 1, 10] = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", SSv2);
                        //string entrydate = SW.SWGet_NameTwo("EntryDate", "Tbl_PricePanelApproval", "VendorCode", TxtItemCode.Text, "RevNo", Dt.Rows[i]["RevNo"].ToString());
                        //if (entrydate == "" || entrydate == null)
                        //{
                        //    GrdAnne1[GrdAnne1.Rows.Count - 1, 11] = "";
                        //}
                        //else
                        //{
                        //    GrdAnne1[GrdAnne1.Rows.Count - 1, 11] = Convert.ToDateTime(SW.SWGet_NameTwo("EntryDate", "Tbl_PricePanelApproval", "VendorCode", TxtItemCode.Text, "RevNo", Dt.Rows[i]["RevNo"].ToString())).ToString("dd/MM/yyyy");
                        //}              
                     }

                    for (int i = 0; i < GrdAnne1.Cols.Count; i++)
                    {
                        GrdAnne1[0, i] = "Production Revision History";
                        GrdAnne1[1, i] = "Production Schedule No : " + TxtItemCode.Text + " - " + TxtItemName.Text;
                    }
                }
            }
            GrdAnne1.Cols[3].Width = 350;
            GrdAnne1.Cols[0].AllowMerging = true;
            GrdAnne1.Cols[1].AllowMerging = true;
            GrdAnne1.Cols[2].AllowMerging = true;
            GrdAnne1.Rows[0].AllowMerging = true;
            GrdAnne1.Rows[1].AllowMerging = true;
            GrdAnne1.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            GrdAnne1.Rows[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            GrdAnne1.Rows[2].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

        }

        private void Btnrefresh_Click(object sender, EventArgs e)
        {
            Cmbtype.SelectedIndex = -1;
        }

        private void BtnExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();

            sfd.Filter = "Excel (*.xls)|*.xls";

            if (sfd.ShowDialog() == DialogResult.OK)
            {
                GrdAnne1.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void TxtItemCode_DoubleClick(object sender, EventArgs e)
        {
            if (Cmbtype.Text == "")
            {
                MessageBox.Show("Type should not be empty");
                return;
            }

                if (Cmbtype.Text == "BOM")
                {
                    Callsearch("BOMItemCode");
                }
                else if (Cmbtype.Text == "FLOW PROCESS")
                {
                    Callsearch("FLOWItemCode");
                }
                else
                {
                    Callsearch("ProductionRevision");
                }
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Productionrevision");
                FrmV.Show(this);

        }

        private void TxtItemCode_KeyDown(object sender, KeyEventArgs e)
        {
            
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                if (Cmbtype.Text == "")
                {
                    MessageBox.Show("Type should not be empty");
                    e.SuppressKeyPress = false;
                    return;
                }
                if (Cmbtype.Text == "BOM")
                {
                    Callsearch("BOMItemCode");
                }
                else if (Cmbtype.Text == "FLOW PROCESS")
                {
                    Callsearch("FLOWItemCode");
                }
                else
                {
                    Callsearch("ProductionRevision");
                }
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Productionrevision");
                FrmV.Show(this);
            }
            else
            {
                e.SuppressKeyPress = false;

            }
        }

        private void TxtItemCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
            {
                if (Cmbtype.Text == "")
                {
                    MessageBox.Show("Type should not be empty");
                    e.Handled = true;
                    return;
                }
                if (Cmbtype.Text == "BOM")
                {
                    Callsearch("BOMItemCode");                   
                }
                else if (Cmbtype.Text == "FLOW PROCESS")
                {
                    Callsearch("FLOWItemCode");                   
                }
                else
                {
                    Callsearch("ProductionRevision");
                }
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Productionrevision");
                FrmV.Show(this);
                e.Handled = true;
            }
        }

        private void CmbLedgertype_SelectedIndexChanged(object sender, EventArgs e)
        {
            TxtItemCode.Clear();
            TxtItemName.Clear();
            GrdAnne1.Rows.Count = 3;
           
        }

        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "BOMItemCode":
                        SW.SWComSearch("select distinct a.PartCode,c.ItemName from Tbl_BOMHd a,Tbl_BOMDt b,Tbl_ItemHd c where a.PartCode=c.ItemCode and a.PartCode=b.PartCode and a.Approval=1", "ItemCode", "a.PartCode", "c.ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "FLOWItemCode":
                        SW.SWComSearch("select distinct a.ItemCode,b.ItemName from Tbl_FlowProcessRev a,Tbl_ItemHd b where a.ItemCode=b.ItemCode", "ItemCode", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "ProductionRevision":
                        SW.SWComSearch("select distinct a.joborderno,a.joborderdt from Tbl_JobOrderRevHd a,Tbl_JobOrderRevDt b where a.JobOrderNo=b.JobOrderNo", "ProductionRevision", "a.JobOrderNo", "a.joborderdt", this, "where", "Production Schedule No", "Production Schedule Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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
                    case "ItemCode":
                        TxtItemCode.Text = FrmView.listvar;
                        TxtItemName.Text = FrmView.ListSubVar;
                        break;

                    case "ProductionRevision":
                        TxtItemCode.Text = FrmView.listvar;
                        TxtItemName.Text = FrmView.ListSubVar;
                        break; 
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void Cmbtype_TextChanged(object sender, EventArgs e)
        {
            if (Cmbtype.Text == "PRODUCTION REVISION")
            {
                label2.Visible = true;
                TxtItemName.Visible = false;
            }
            else
            {
                label2.Visible = false;
                TxtItemName.Visible = true;
            }
        }

        private void FrmProductionRevision_Load(object sender, EventArgs e)
        {
            label2.Visible = false; 
        }

    }
}
