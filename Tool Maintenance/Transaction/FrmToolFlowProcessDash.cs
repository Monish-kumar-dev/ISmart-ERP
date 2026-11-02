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
    public partial class FrmToolFlowProcessDash : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult, TmpInc;
        String StrErrorResult;
        DataTable DtData1 = new DataTable();
        DataTable DtAllocate1 = new DataTable();
        DataRow DRow1 = null;
        DataTable DtAllocate2 = new DataTable();
        DataTable DtData2 = new DataTable();
        DataRow DRow2 = null;
        DataTable DtData6 = new DataTable();
        DataTable DtAllocate6 = new DataTable();

        DataRow DRow6 = null;
        String Approve = "1";
        string BOMType = "";
        public FrmToolFlowProcessDash(string WoNo = "", string Itemcode = "", string ItemName = "", String Item = "")
        {
            InitializeComponent();
            //if (!String.IsNullOrEmpty(WoNo) && String.IsNullOrEmpty(Itemcode))
            //{
            //    DisplayHeaderTable(WoNo);
            //    DisplayDtTable(WoNo);
            //    BtnSubmit.Text = "&Submit1";
            //    StrAction = "Save1";
            //    DataTable dtop = new DataTable();
            //    dtop = BL.FlowProcessSelected("FlowProcessop", "", FrmViewNew.listvar, "", "", FrmViewNew.ListSubVar3);
            //    if (dtop.Rows.Count > 0)
            //    {
            //        c1FlexGridClassic1.AllowMerging = AllowMergingEnum.FixedOnly;
            //        c1FlexGridClassic1.Rows.Count = 2;
            //        c1FlexGridClassic1.Rows.Fixed = 2;
            //        c1FlexGridClassic1.Cols.Count = 3;
            //        c1FlexGridClassic1.Cols.Fixed = 3;
            //        c1FlexGridClassic1[0, 0] = "SL.No";
            //        c1FlexGridClassic1[0, 1] = "Item Code";
            //        c1FlexGridClassic1[0, 2] = "Item Name";
            //        c1FlexGridClassic1[1, 0] = "SL.No";
            //        c1FlexGridClassic1[1, 1] = "Item Code";
            //        c1FlexGridClassic1[1, 2] = "Item Name";
            //        for (int j = 0; j < 1; j++)
            //        {
            //            c1FlexGridClassic1.Rows.Count += 1;
            //            c1FlexGridClassic1[c1FlexGridClassic1.Rows.Count - 1, 0] = '1';
            //            c1FlexGridClassic1[c1FlexGridClassic1.Rows.Count - 1, 1] = Itemcode;
            //            c1FlexGridClassic1[c1FlexGridClassic1.Rows.Count - 1, 2] = ItemName;
            //            if (j == 0)
            //            {

            //                for (int i = 0; i < dtop.Rows.Count; i++)
            //                {
            //                    c1FlexGridClassic1.Cols.Count += 1;
            //                    c1FlexGridClassic1[0, c1FlexGridClassic1.Cols.Count - 1] = dtop.Rows[i]["OperationCode"].ToString();
            //                    c1FlexGridClassic1[1, c1FlexGridClassic1.Cols.Count - 1] = dtop.Rows[i]["OperationName"].ToString();
            //                    c1FlexGridClassic1.Cols[c1FlexGridClassic1.Cols.Count - 1].DataType = typeof(Boolean);

            //                }
            //            }
            //        }



            //    }
            //    c1FlexGridClassic1.AllowMerging = AllowMergingEnum.FixedOnly;
            //    c1FlexGridClassic1.AllowMerging = AllowMergingEnum.Free;
            //    c1FlexGridClassic1.Rows[0].AllowMerging = true;
            //    c1FlexGridClassic1.Rows[1].AllowMerging = true;
            //    c1FlexGridClassic1.Cols[0].AllowMerging = true;
            //    c1FlexGridClassic1.Cols[1].AllowMerging = true;
            //    c1FlexGridClassic1.Cols[2].AllowMerging = true;
            //    c1FlexGridClassic1.Rows[0].TextAlign = TextAlignEnum.CenterCenter;

            //}
            tabControl2.TabPages.Remove(tabPage2);
             if (!String.IsNullOrEmpty(Itemcode))
            {
                BOMType = Itemcode;
                if (Itemcode == "Direct")
                {
                    DisplayHeaderTableEnqDirect(Itemcode, ItemName, Item);
                    DisplayDtTableEnquiryDirect(Itemcode, ItemName, Item);
                    DisplayDtTableFillDirect(Itemcode, ItemName);
                    DisplayDtTableSpectFillDirect(Itemcode, ItemName,Item);
                    DisplayDtTableEnqDirect(Itemcode, ItemName, Item);
                    DisplayinnerEnqDirect(ItemName, Itemcode, Item);
                    DisplayParametersEnqDirect(ItemName, Itemcode, Item);
                }
                else if (Itemcode == "Without Flow Process")
                {
                    DisplayHeaderTableEnqDirectWithoutFlow(Itemcode, ItemName, Item);
                    DisplayDtTableEnquiryDirect(Itemcode, ItemName, Item);
                    DisplayDtTableFillDirect(Itemcode, ItemName);
                    DisplayDtTableSpectFillDirect(Itemcode, ItemName, Item);
                    DisplayDtTableEnqDirectWithoutFlow(Itemcode, ItemName, Item);
                    DisplayinnerEnqDirect(ItemName, Itemcode, Item);
                    DisplayParametersEnqDirect(ItemName, Itemcode, Item);
                }
                else
                {
                    DisplayHeaderTableEnq(Itemcode, ItemName, Item);
                    DisplayDtTableEnquiry(Itemcode, ItemName);
                    DisplayDtTableFill(Itemcode, ItemName);
                    DisplayDtTableSpecFill(Itemcode, ItemName);
                    DisplayDtTableSpecNewFill(Itemcode, ItemName);
                    DisplayDtTableEnq(Itemcode, ItemName, Item);
                    DisplayinnerEnq("", Itemcode, Item);
                    DisplayParametersEnq("", Itemcode, Item);
                }
                TxtQty.Text = WoNo;
                BtnSubmit.Text = "&Submit";
                StrAction = "Save";
                Approve = "0";
                FlxToolBOM.Cols[5].Visible = false;
                FlxToolBOM.Cols[6].Visible = false;
                FlxToolBOM.Cols[7].Visible = false;
                FlxToolBOM.Cols[10].Visible = false;
                FlxToolBOM.Cols[11].Visible = false;
                FlxToolBOM.Cols[15].Visible = false;
                FlxToolBOM.Cols[16].Visible = false;
                FlxToolBOM.Cols[17].Visible = false;
                TxtEnq.Text = Itemcode;
                DataTable dt = new DataTable();
                dt = BL.ToolBomSelect("Jobpriority", "", "", "", "", "");
                 if (dt.Rows.Count > 0)
                 {
                     TxtPriority.Text = dt.Rows[0]["JobPriority"].ToString();         
                 }
            }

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
        public void DisplayDtTableFill(string PoNo, string item)
        {
            int CurrentRow = GrdVendor.Row;
            GrdVendor.Rows.Count = 1;
            DataTable dt = new DataTable();
            dt = BL.ToolBomSelect("SelectEnquiryVendor", item, PoNo, "", "", "");
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdVendor.Rows.Add();
                    GrdVendor[i + 1, 1] = dt.Rows[i]["Itemcode"].ToString();                   
                }
                SW.SWRowHeaderNocomp(GrdVendor);
            }
        }

        public void DisplayDtTableSpecFill(string PoNo, string item)
        {    
            GrdSpec.Rows.Count = 1;
            DataTable dt = new DataTable();
            dt = BL.ToolBomSelect("SelectEnquirySpect", item, PoNo, "", "", "");
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdSpec.Rows.Add();
                    GrdSpec[i + 1, 1] = dt.Rows[i]["Specification"].ToString();
                    GrdSpec[i + 1, 2] = dt.Rows[i]["Value"].ToString();
                    if (dt.Rows[i]["Specification"].ToString() == "n")
                    {
                        if (Convert.ToInt32(dt.Rows[i]["value"].ToString()) > 0)
                        {
                            c1FlexGrid1.Rows.Count = Convert.ToInt32(dt.Rows[i]["value"].ToString()) + 1;
                        }
                        else
                        {
                            c1FlexGrid1.Rows.Count = 2;
                        }
                    }
                }
                SW.SWRowHeaderNocomp(GrdSpec);
            }
        }
        public void DisplayDtTableSpecNewFill(string PoNo, string item)
        {
            c1FlexGrid1.Rows.Count = 1;
            DataTable dt = new DataTable();
            dt = BL.ToolBomSelect("SelectEnquirySpectNew", item, PoNo, "", "", "");
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    c1FlexGrid1.Rows.Add();
                    c1FlexGrid1[i + 1, 1] = dt.Rows[i]["value"].ToString();
                    c1FlexGrid1[i + 1, 2] = dt.Rows[i]["Standard"].ToString();
                    c1FlexGrid1[i + 1, 3] = dt.Rows[i]["Grade"].ToString();
                }
                SW.SWRowHeaderNocomp(c1FlexGrid1);
            }
        }

        public void DisplayDtTableSpectFillDirect(string PoNo, string item,String IWo)
         {
            //int CurrentRow = GrdVendor.Row;
            GrdSpec.Rows.Count = 1;
            DataTable dt = new DataTable();
            dt = BL.ToolBomSelect("SelectEnquirySpectDirect", item, PoNo, IWo, "", "");
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdSpec.Rows.Add();
                    GrdSpec[i + 1, 1] = dt.Rows[i]["Specification"].ToString();
                    GrdSpec[i + 1, 2] = dt.Rows[i]["value"].ToString();
                    if (dt.Rows[i]["Specification"].ToString() == "n")
                    {
                        if (Convert.ToInt32(dt.Rows[i]["value"].ToString()) > 0)
                        {
                            c1FlexGrid1.Rows.Count = Convert.ToInt32(dt.Rows[i]["value"].ToString()) + 1;
                        }
                        else
                        {
                            c1FlexGrid1.Rows.Count = 2;
                        }
                    }
                }
                SW.SWRowHeaderNocomp(GrdSpec);
            }
        }
        public void DisplayDtTableFillDirect(string PoNo, string item)
        {
            int CurrentRow = GrdVendor.Row;
            GrdVendor.Rows.Count = 1;
            DataTable dt = new DataTable();
            dt = BL.ToolBomSelect("SelectEnquiryVendorDirect", item, PoNo, "", "", "");
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdVendor.Rows.Add();
                    GrdVendor[i + 1, 1] = dt.Rows[i]["Itemcode"].ToString();                   
                }
                SW.SWRowHeaderNocomp(GrdVendor);
            }
        }
        
        public void DisplayDtTableEnquiry(string PoNo, string item)
        {
            int CurrentRow = FlxToolBOM.Row;
            FlxToolBOM.Rows.Count = 1;
            DataTable dt = new DataTable();
            dt = BL.ToolBomSelect("SelectEnquiryDT", item, PoNo, "", "", "");
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    FlxToolBOM.Rows.Add();
                    FlxToolBOM[i + 1, 1] = dt.Rows[i]["CategoryCode"].ToString();
                    FlxToolBOM[i + 1, 2] = dt.Rows[i]["ItemCode"].ToString();
                    FlxToolBOM[i + 1, 3] = dt.Rows[i]["ItemName"].ToString();
                    FlxToolBOM[i + 1, 4] = dt.Rows[i]["CustomerPartNo"].ToString();
                    //FlxToolBOM[i + 1, 5] = dt.Rows[i]["MaterialCode"].ToString();
                    //FlxToolBOM[i + 1, 6] = dt.Rows[i]["MaterialName"].ToString();
                    //FlxToolBOM[i + 1, 7] = dt.Rows[i]["MaterialShape"].ToString();
                    //FlxToolBOM[i + 1, 8] = dt.Rows[i]["Standard"].ToString();
                    //FlxToolBOM[i + 1, 9] = dt.Rows[i]["Grade"].ToString();
                    //if (Convert.ToString(dt.Rows[i]["QtyinNos"].ToString()) != "")
                    //{
                    //    FlxToolBOM[i + 1, 10] = Convert.ToDouble(dt.Rows[i]["QtyinNos"].ToString());
                    //}
                    //else
                    //{
                    //    FlxToolBOM[i + 1, 10] = "0.00";
                    //}
                    //if (Convert.ToString(dt.Rows[i]["QtyinWeight"]) != "")
                    //{
                    //    FlxToolBOM[i + 1, 11] = Convert.ToDouble(dt.Rows[i]["QtyinWeight"].ToString());
                    //}
                    //else
                    //{
                    //    FlxToolBOM[i + 1, 11] = "0.00";
                    //}
                    //if (Convert.ToString(dt.Rows[i]["BLength"].ToString()) != "")
                    //{
                    //    FlxToolBOM[i + 1, 12] = Convert.ToDouble(dt.Rows[i]["BLength"].ToString());
                    //}
                    //else
                    //{
                    //    FlxToolBOM[i + 1, 12] = "0.00";
                    //}
                    //if (Convert.ToString(dt.Rows[i]["BWidth"].ToString()) != "")
                    //{
                    //    FlxToolBOM[i + 1, 13] = Convert.ToDouble(dt.Rows[i]["BWidth"].ToString());
                    //}
                    //else
                    //{
                    //    FlxToolBOM[i + 1, 13] = "0.00";
                    //}
                    //if (Convert.ToString(dt.Rows[i]["BThickness"].ToString()) != "")
                    //{
                    //    FlxToolBOM[i + 1, 14] = Convert.ToDouble(dt.Rows[i]["BThickness"].ToString());
                    //}
                    //else
                    //{
                    //    FlxToolBOM[i + 1, 14] = "0.00";
                    //}
                    //if (Convert.ToString(dt.Rows[i]["TotalQty"].ToString()) != "")
                    //{
                    //    FlxToolBOM[i + 1, 15] = Convert.ToDouble(dt.Rows[i]["TotalQty"].ToString());
                    //}
                    //else
                    //{
                    //    FlxToolBOM[i + 1, 15] = "0.00";
                    //}
                    //DataTable dt1 = new DataTable();
                    //if (Convert.ToString(dt.Rows[i]["CategoryCode"]) == "Manfacturing")
                    //{
                    //    dt1 = BL.ToolBomSelect("SelectPurchase", "", PoNo, "", "", Convert.ToString(dt.Rows[i]["MaterialCode"].ToString()));
                    //}
                    //else
                    //{
                    //    dt1 = BL.ToolBomSelect("SelectPurchase", "", PoNo, "", "", Convert.ToString(dt.Rows[i]["ItemCode"].ToString()));
                    //}
                    //if (dt1.Rows.Count > 0)
                    //{
                    //    FlxToolBOM[i + 1, 16] = dt1.Rows[0]["OrdQty"].ToString();
                    //}
                    //else
                    //{
                    //    FlxToolBOM[i + 1, 16] = "0.00";
                    //}
                    //FlxToolBOM[i + 1, 17] = dt.Rows[i]["ActualDimension"].ToString();
                    //ChkRev.Visible = true;
                }
                SW.SWRowHeaderNocomp(FlxToolBOM);
            }
        }




        public void DisplayDtTableSpecNew(string PoNo)
        {
            GrdSpec.Rows.Count = 1;
            DataTable dt = new DataTable();
            //dt = BL.ToolBomSelect("SelectEnquirySpect", item, PoNo, "", "", "");
            dt = BL.FlowProcessSelected("SelectDtSpecNew", "", PoNo, "", "", "");
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdSpec.Rows.Add();
                    GrdSpec[i + 1, 1] = dt.Rows[i]["Specification"].ToString();
                    GrdSpec[i + 1, 2] = dt.Rows[i]["Value"].ToString();
                    if (dt.Rows[i]["Specification"].ToString() == "n")
                    {
                        if (Convert.ToInt32(dt.Rows[i]["value"].ToString()) > 0)
                        {
                            c1FlexGrid1.Rows.Count = Convert.ToInt32(dt.Rows[i]["value"].ToString()) + 1;
                        }
                        else
                        {
                            c1FlexGrid1.Rows.Count = 2;
                        }
                    }
                }
                SW.SWRowHeaderNocomp(GrdSpec);
            }
        }

        public void DisplayDtTableEdit(string PoNo)
        {
            int CurrentRow = FlxToolBOM.Row;
            FlxToolBOM.Rows.Count = 1;
            DataTable dt = new DataTable();
          //  dt = BL.ToolBomSelect("SelectEnquiryDT", item, PoNo, "", "", "");
            dt = BL.FlowProcessSelected("SelectDt1New", "", PoNo, "", "", "");
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    FlxToolBOM.Rows.Add();
                    FlxToolBOM[i + 1, 1] = dt.Rows[i]["CategoryCode"].ToString();
                    FlxToolBOM[i + 1, 2] = dt.Rows[i]["ItemCode"].ToString();
                    FlxToolBOM[i + 1, 3] = dt.Rows[i]["ItemName"].ToString();
                    FlxToolBOM[i + 1, 4] = dt.Rows[i]["CustomerPartNo"].ToString();
                    FlxToolBOM[i + 1, 18] = dt.Rows[i]["MGrade"].ToString();
                    FlxToolBOM[i + 1, 19] = dt.Rows[i]["Vendorcode"].ToString();
                    FlxToolBOM[i + 1, 20] = dt.Rows[i]["VendorName"].ToString();
                    FlxToolBOM[i + 1, 21] = dt.Rows[i]["MShearing"].ToString();
                    //FlxToolBOM[i + 1, 5] = dt.Rows[i]["MaterialCode"].ToString();
                    //FlxToolBOM[i + 1, 6] = dt.Rows[i]["MaterialName"].ToString();
                    //FlxToolBOM[i + 1, 7] = dt.Rows[i]["MaterialShape"].ToString();
                    //FlxToolBOM[i + 1, 8] = dt.Rows[i]["Standard"].ToString();
                    //FlxToolBOM[i + 1, 9] = dt.Rows[i]["Grade"].ToString();
                    //if (Convert.ToString(dt.Rows[i]["QtyinNos"].ToString()) != "")
                    //{
                    //    FlxToolBOM[i + 1, 10] = Convert.ToDouble(dt.Rows[i]["QtyinNos"].ToString());
                    //}
                    //else
                    //{
                    //    FlxToolBOM[i + 1, 10] = "0.00";
                    //}
                    //if (Convert.ToString(dt.Rows[i]["QtyinWeight"]) != "")
                    //{
                    //    FlxToolBOM[i + 1, 11] = Convert.ToDouble(dt.Rows[i]["QtyinWeight"].ToString());
                    //}
                    //else
                    //{
                    //    FlxToolBOM[i + 1, 11] = "0.00";
                    //}
                    //if (Convert.ToString(dt.Rows[i]["BLength"].ToString()) != "")
                    //{
                    //    FlxToolBOM[i + 1, 12] = Convert.ToDouble(dt.Rows[i]["BLength"].ToString());
                    //}
                    //else
                    //{
                    //    FlxToolBOM[i + 1, 12] = "0.00";
                    //}
                    //if (Convert.ToString(dt.Rows[i]["BWidth"].ToString()) != "")
                    //{
                    //    FlxToolBOM[i + 1, 13] = Convert.ToDouble(dt.Rows[i]["BWidth"].ToString());
                    //}
                    //else
                    //{
                    //    FlxToolBOM[i + 1, 13] = "0.00";
                    //}
                    //if (Convert.ToString(dt.Rows[i]["BThickness"].ToString()) != "")
                    //{
                    //    FlxToolBOM[i + 1, 14] = Convert.ToDouble(dt.Rows[i]["BThickness"].ToString());
                    //}
                    //else
                    //{
                    //    FlxToolBOM[i + 1, 14] = "0.00";
                    //}
                    //if (Convert.ToString(dt.Rows[i]["TotalQty"].ToString()) != "")
                    //{
                    //    FlxToolBOM[i + 1, 15] = Convert.ToDouble(dt.Rows[i]["TotalQty"].ToString());
                    //}
                    //else
                    //{
                    //    FlxToolBOM[i + 1, 15] = "0.00";
                    //}
                    //DataTable dt1 = new DataTable();
                    //if (Convert.ToString(dt.Rows[i]["CategoryCode"]) == "Manfacturing")
                    //{
                    //    dt1 = BL.ToolBomSelect("SelectPurchase", "", PoNo, "", "", Convert.ToString(dt.Rows[i]["MaterialCode"].ToString()));
                    //}
                    //else
                    //{
                    //    dt1 = BL.ToolBomSelect("SelectPurchase", "", PoNo, "", "", Convert.ToString(dt.Rows[i]["ItemCode"].ToString()));
                    //}
                    //if (dt1.Rows.Count > 0)
                    //{
                    //    FlxToolBOM[i + 1, 16] = dt1.Rows[0]["OrdQty"].ToString();
                    //}
                    //else
                    //{
                    //    FlxToolBOM[i + 1, 16] = "0.00";
                    //}
                    //FlxToolBOM[i + 1, 17] = dt.Rows[i]["ActualDimension"].ToString();
                    //ChkRev.Visible = true;
                }
                SW.SWRowHeaderNocomp(FlxToolBOM);
            }
        }


        public void DisplayDtTableEnquiryDirect(string PoNo, string item,string IWo)
        {
            int CurrentRow = FlxToolBOM.Row;
            FlxToolBOM.Rows.Count = 1;
            DataTable dt = new DataTable();
            dt = BL.ToolBomSelect("SelectEnquiryDTDirect", item, PoNo, IWo, "", "");
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    FlxToolBOM.Rows.Add();
                    FlxToolBOM[i + 1, 1] = dt.Rows[i]["CategoryCode"].ToString();
                    FlxToolBOM[i + 1, 2] = dt.Rows[i]["ItemCode"].ToString();
                    FlxToolBOM[i + 1, 3] = dt.Rows[i]["ItemName"].ToString();
                    FlxToolBOM[i + 1, 4] = dt.Rows[i]["CustomerPartNo"].ToString();
                    //FlxToolBOM[i + 1, 5] = dt.Rows[i]["MaterialCode"].ToString();
                    //FlxToolBOM[i + 1, 6] = dt.Rows[i]["MaterialName"].ToString();
                    //FlxToolBOM[i + 1, 7] = dt.Rows[i]["MaterialShape"].ToString();
                    //FlxToolBOM[i + 1, 8] = dt.Rows[i]["Standard"].ToString();
                    //FlxToolBOM[i + 1, 9] = dt.Rows[i]["Grade"].ToString();
                    //if (Convert.ToString(dt.Rows[i]["QtyinNos"].ToString()) != "")
                    //{
                    //    FlxToolBOM[i + 1, 10] = Convert.ToDouble(dt.Rows[i]["QtyinNos"].ToString());
                    //}
                    //else
                    //{
                    //    FlxToolBOM[i + 1, 10] = "0.00";
                    //}
                    //if (Convert.ToString(dt.Rows[i]["QtyinWeight"]) != "")
                    //{
                    //    FlxToolBOM[i + 1, 11] = Convert.ToDouble(dt.Rows[i]["QtyinWeight"].ToString());
                    //}
                    //else
                    //{
                    //    FlxToolBOM[i + 1, 11] = "0.00";
                    //}
                    //if (Convert.ToString(dt.Rows[i]["BLength"].ToString()) != "")
                    //{
                    //    FlxToolBOM[i + 1, 12] = Convert.ToDouble(dt.Rows[i]["BLength"].ToString());
                    //}
                    //else
                    //{
                    //    FlxToolBOM[i + 1, 12] = "0.00";
                    //}
                    //if (Convert.ToString(dt.Rows[i]["BWidth"].ToString()) != "")
                    //{
                    //    FlxToolBOM[i + 1, 13] = Convert.ToDouble(dt.Rows[i]["BWidth"].ToString());
                    //}
                    //else
                    //{
                    //    FlxToolBOM[i + 1, 13] = "0.00";
                    //}
                    //if (Convert.ToString(dt.Rows[i]["BThickness"].ToString()) != "")
                    //{
                    //    FlxToolBOM[i + 1, 14] = Convert.ToDouble(dt.Rows[i]["BThickness"].ToString());
                    //}
                    //else
                    //{
                    //    FlxToolBOM[i + 1, 14] = "0.00";
                    //}
                    //if (Convert.ToString(dt.Rows[i]["TotalQty"].ToString()) != "")
                    //{
                    //    FlxToolBOM[i + 1, 15] = Convert.ToDouble(dt.Rows[i]["TotalQty"].ToString());
                    //}
                    //else
                    //{
                    //    FlxToolBOM[i + 1, 15] = "0.00";
                    //}
                    //DataTable dt1 = new DataTable();
                    //if (Convert.ToString(dt.Rows[i]["CategoryCode"]) == "Manfacturing")
                    //{

                    //    dt1 = BL.ToolBomSelect("SelectPurchase", "", PoNo, "", "", Convert.ToString(dt.Rows[i]["MaterialCode"].ToString()));
                    //}
                    //else
                    //{
                    //    dt1 = BL.ToolBomSelect("SelectPurchase", "", PoNo, "", "", Convert.ToString(dt.Rows[i]["ItemCode"].ToString()));
                    //}
                    //if (dt1.Rows.Count > 0)
                    //{

                    //    FlxToolBOM[i + 1, 16] = dt1.Rows[0]["OrdQty"].ToString();
                    //}
                    //else
                    //{
                    //    FlxToolBOM[i + 1, 16] = "0.00";
                    //}
                    //FlxToolBOM[i + 1, 17] = dt.Rows[i]["ActualDimension"].ToString();
                    //ChkRev.Visible = true;
                }
                SW.SWRowHeaderNocomp(FlxToolBOM);
            }
        }
        public void Callsearch(string _strOpt)
        {
            int selectedRow = FlxToolBOM.Row;
            switch (_strOpt)
            {
                case "LOCATION":
                    SW.SWComSearch("T002_ToolBomCallSearch", "VendorDetailsFP", "VendorDetailsFP", "", "", "", "", "", "", "", "", "");
                    break;
                case "VendorDetailsFP":

                    SW.SWComSearch("T002_ToolBomCallSearch", "VendorDetailsFP", "VendorDetailsFP", Convert.ToString(FlxToolBOM[selectedRow, 2]), "", "", "", "", "", "", "", "");
                    break;
                case "VendorDetailsSC":

                    SW.SWComSearch("T002_ToolBomCallSearch", "VendorDetailsSC", "VendorDetailsSC", Convert.ToString(FlxToolBOM[selectedRow, 2]), "", "", "", "", "", "", "", "");
                    break;
                case "FlowWorkOrderNo":
                    SW.SWComSearch("T002_ToolBomCallSearch", "FlowWorkOrderNo", "FlowWorkOrderNo", TxtLocCode.Text, "", "", "", "", "", "", "", "");
                    break;
                case "FlowLocation":
                    SW.SWComSearch("T002_ToolBomCallSearch", "FlowLocation", "FlowLocation", TxtSWoNo.Text, "", "", "", "", "", "", "", "");
                    break;
                case "FlowWoNo":
                    SW.SWComSearch("T002_ToolBomCallSearch", "FlowWoNo", "FlowWoNo", "", "", "", "", "", "", "", "", "");
                    break;
                case "Character":
                    SW.SWComSearch("T002_ToolBomCallSearch", "Character", "Character", "", "", "", "", "", "", "", "", "");
                    break;
                case "MethodCheck":
                    SW.SWComSearch("T002_ToolBomCallSearch", "MethodCheck", "MethodCheck", "", "", "", "", "", "", "", "", "");
                    break;

                case "Grade":
                    SW.SWComSearch("T002_ToolBomCallSearch", "Grade", "Grade", "", "", "", "", "", "", "", "", "");
                    break;
                  //  Select Distinct SupplierCode,b.partyname from Tbl_SupMat a,Tbl_VendorHd b where a.SupplierCode=b.PartyCode and a.ItemCode


            }
        }
        public void DisplayDtTableEnq(string WoNo,String Mould,String Item)
        {
            DataTable dt = new DataTable();
            dt = BL.EnquirySelected("FlowProcessEditFP", Mould, WoNo, Item, "", FrmViewNew.ListSubVar3);
            DataTable dtEop = new DataTable();
            dtEop = BL.EnquirySelected("FlowProcessEditopFP", Mould, WoNo, Item, "", FrmViewNew.ListSubVar3);
            DataTable dtEop1 = new DataTable();
            dtEop1 = BL.EnquirySelected("FlowProcessoperationFP", Mould, WoNo, Item, "", FrmViewNew.ListSubVar3);
            if (dtEop.Rows.Count > 0)
            {
                c1FlexGridClassic1.AllowMerging = AllowMergingEnum.FixedOnly;
                c1FlexGridClassic1.Rows.Count = 2;
                c1FlexGridClassic1.Rows.Fixed = 2;
                c1FlexGridClassic1.Cols.Count = 3;
                c1FlexGridClassic1.Cols.Fixed = 3;
                c1FlexGridClassic1[0, 0] = "SL.No";
                c1FlexGridClassic1[0, 1] = "Operation Code";
                c1FlexGridClassic1[0, 2] = "Operation Name";
                c1FlexGridClassic1[1, 0] = "SL.No";
                c1FlexGridClassic1[1, 1] = "Operation Code";
                c1FlexGridClassic1[1, 2] = "Operation Name";

                for (int i = 0; i < dtEop1.Rows.Count; i++)
                {
                    c1FlexGridClassic1.Cols.Count += 1;
                    c1FlexGridClassic1[0, c1FlexGridClassic1.Cols.Count - 1] = dtEop1.Rows[i]["OperationCode"].ToString(); //dt.Rows[i]["ItemCode"].ToString();
                    c1FlexGridClassic1[1, c1FlexGridClassic1.Cols.Count - 1] = dtEop1.Rows[i]["OperationName"].ToString(); //dt.Rows[i]["ItemName"].ToString();
                    c1FlexGridClassic1.Cols[c1FlexGridClassic1.Cols.Count - 1].DataType = typeof(Boolean);
                }
                for (int k1 = 0; k1 < dt.Rows.Count; k1++)
                {
                    c1FlexGridClassic1.Rows.Count += 1;
                    c1FlexGridClassic1[c1FlexGridClassic1.Rows.Count - 1, 0] = k1 + 1;
                    c1FlexGridClassic1[c1FlexGridClassic1.Rows.Count - 1, 1] = dt.Rows[k1]["ItemCode"].ToString();  //dtEop1.Rows[k1]["OperationCode"].ToString();
                    c1FlexGridClassic1[c1FlexGridClassic1.Rows.Count - 1, 2] = dt.Rows[k1]["ItemName"].ToString(); // dtEop1.Rows[k1]["OperationName"].ToString();
                    if (dtEop.Rows.Count > 0)
                    {
                        //for (int k = 0; k < dtEop.Rows.Count; k++)
                        //{

                        for (int j = 3; j < c1FlexGridClassic1.Cols.Count; j++)
                        {
                            var Results = from Row in dtEop.AsEnumerable()
                                          where Row.Field<string>("OperationCode") == Convert.ToString(c1FlexGridClassic1[0, j]) &&
                                          Row.Field<string>("ItemCode") == Convert.ToString(dt.Rows[k1]["ItemCode"].ToString())
                                          select Row;
                            DataTable Found1 = new DataTable();
                            if (Results.Any())
                            {
                                Found1 = Results.CopyToDataTable();
                            }
                            if (Found1.Rows.Count > 0)
                            {
                                c1FlexGridClassic1[c1FlexGridClassic1.Rows.Count - 1, j] = true;
                            }

                        }
                        //}
                    }
                }
                //for (int j = 0; j < dt.Tables[1].Rows.Count; j++)
                //{
                //    c1FlexGridClassic1.Rows.Count += 1;
                //    c1FlexGridClassic1[c1FlexGridClassic1.Rows.Count - 1, 0] = dt.Tables[1].Rows[j]["SlNo"].ToString();
                //    c1FlexGridClassic1[c1FlexGridClassic1.Rows.Count - 1, 1] = dt.Tables[1].Rows[j]["OperationCode"].ToString();
                //    c1FlexGridClassic1[c1FlexGridClassic1.Rows.Count - 1, 2] = dt.Tables[1].Rows[j]["OperationName"].ToString();
                //    if (j == 0)
                //    {

                //        for (int i = 0; i < dt.Tables[0].Rows.Count; i++)
                //        {
                //            c1FlexGridClassic1.Cols.Count += 1;
                //            c1FlexGridClassic1[0, c1FlexGridClassic1.Cols.Count - 1] = dt.Tables[0].Rows[i]["ItemCode"].ToString();
                //            c1FlexGridClassic1[1, c1FlexGridClassic1.Cols.Count - 1] = dt.Tables[0].Rows[i]["ItemName"].ToString();
                //            c1FlexGridClassic1.Cols[c1FlexGridClassic1.Cols.Count - 1].DataType = typeof(Boolean);
                //            //c1FlexGridClassic1[c1FlexGridClassic1.Rows.Count-1,c1FlexGridClassic1.Cols.Count-1] = true;
                //        }
                //    }
                //}
                //for (int m = 0; m < c1FlexGridClassic1.Rows.Count - 2; m++)
                //{
                //    for (int n = 1; n < c1FlexGridClassic1.Cols.Count - 2; n++)
                //    {

                //        var Results = from Row in dt.Tables[2].AsEnumerable()
                //                      where Row.Field<string>("ItemCode") == Convert.ToString(c1FlexGridClassic1[0, n + 2]) &&
                //                      Row.Field<string>("OperationCode") == Convert.ToString(c1FlexGridClassic1[m + 2, 1])
                //                      select Row;
                //        DataTable Found1 = new DataTable();
                //        if (Results.Any())
                //        {
                //            Found1 = Results.CopyToDataTable();
                //        }
                //        if (Found1.Rows.Count > 0)
                //        {
                //            c1FlexGridClassic1[m + 2, n + 2] = true;
                //        }
                //    }
                //}
                c1FlexGridClassic1.AllowMerging = AllowMergingEnum.FixedOnly;
                c1FlexGridClassic1.AllowMerging = AllowMergingEnum.Free;
                c1FlexGridClassic1.Rows[0].AllowMerging = true;
                c1FlexGridClassic1.Rows[1].AllowMerging = true;
                c1FlexGridClassic1.Cols[0].AllowMerging = true;
                c1FlexGridClassic1.Cols[1].AllowMerging = true;
                c1FlexGridClassic1.Cols[2].AllowMerging = true;
                c1FlexGridClassic1.Rows[0].TextAlign = TextAlignEnum.CenterCenter;
            }     
        }



        public void DisplayDtTableEnqDirect(string WoNo, String Mould, String Item)
        {
            DataTable dt = new DataTable();
            dt = BL.EnquirySelected("FlowProcessEditFPDirect", Mould, WoNo, Item, "", FrmViewNew.ListSubVar3);
            DataTable dtEop = new DataTable();
            dtEop = BL.EnquirySelected("FlowProcessEditopFPDirect", Mould, WoNo, Item, "", FrmViewNew.ListSubVar3);
            DataTable dtEop1 = new DataTable();
            dtEop1 = BL.EnquirySelected("FlowProcessoperationFPDirect", Mould, WoNo, Item, "", FrmViewNew.ListSubVar3);
            if (dtEop.Rows.Count > 0)
            {
                c1FlexGridClassic1.AllowMerging = AllowMergingEnum.FixedOnly;
                c1FlexGridClassic1.Rows.Count = 2;
                c1FlexGridClassic1.Rows.Fixed = 2;
                c1FlexGridClassic1.Cols.Count = 3;
                c1FlexGridClassic1.Cols.Fixed = 3;
                c1FlexGridClassic1[0, 0] = "SL.No";
                c1FlexGridClassic1[0, 1] = "Operation Code";
                c1FlexGridClassic1[0, 2] = "Operation Name";
                c1FlexGridClassic1[1, 0] = "SL.No";
                c1FlexGridClassic1[1, 1] = "Operation Code";
                c1FlexGridClassic1[1, 2] = "Operation Name";

                for (int i = 0; i < dtEop1.Rows.Count; i++)
                {
                    c1FlexGridClassic1.Cols.Count += 1;
                    c1FlexGridClassic1[0, c1FlexGridClassic1.Cols.Count - 1] = dtEop1.Rows[i]["OperationCode"].ToString(); //dt.Rows[i]["ItemCode"].ToString();
                    c1FlexGridClassic1[1, c1FlexGridClassic1.Cols.Count - 1] = dtEop1.Rows[i]["OperationName"].ToString(); //dt.Rows[i]["ItemName"].ToString();
                    c1FlexGridClassic1.Cols[c1FlexGridClassic1.Cols.Count - 1].DataType = typeof(Boolean);
                }
                for (int k1 = 0; k1 < dt.Rows.Count; k1++)
                {
                    c1FlexGridClassic1.Rows.Count += 1;
                    c1FlexGridClassic1[c1FlexGridClassic1.Rows.Count - 1, 0] = k1 + 1;
                    c1FlexGridClassic1[c1FlexGridClassic1.Rows.Count - 1, 1] = dt.Rows[k1]["ItemCode"].ToString();  //dtEop1.Rows[k1]["OperationCode"].ToString();
                    c1FlexGridClassic1[c1FlexGridClassic1.Rows.Count - 1, 2] = dt.Rows[k1]["ItemName"].ToString(); // dtEop1.Rows[k1]["OperationName"].ToString();
                    if (dtEop.Rows.Count > 0)
                    {

                        //for (int k = 0; k < dtEop.Rows.Count; k++)
                        //{

                        for (int j = 3; j < c1FlexGridClassic1.Cols.Count; j++)
                        {
                            var Results = from Row in dtEop.AsEnumerable()
                                          where Row.Field<string>("OperationCode") == Convert.ToString(c1FlexGridClassic1[0, j]) &&
                                          Row.Field<string>("ItemCode") == Convert.ToString(dt.Rows[k1]["ItemCode"].ToString())
                                          select Row;
                            DataTable Found1 = new DataTable();
                            if (Results.Any())
                            {
                                Found1 = Results.CopyToDataTable();
                            }
                            if (Found1.Rows.Count > 0)
                            {
                                c1FlexGridClassic1[c1FlexGridClassic1.Rows.Count - 1, j] = true;
                            }

                        }
                        //}
                    }
                }




                //for (int j = 0; j < dt.Tables[1].Rows.Count; j++)
                //{
                //    c1FlexGridClassic1.Rows.Count += 1;
                //    c1FlexGridClassic1[c1FlexGridClassic1.Rows.Count - 1, 0] = dt.Tables[1].Rows[j]["SlNo"].ToString();
                //    c1FlexGridClassic1[c1FlexGridClassic1.Rows.Count - 1, 1] = dt.Tables[1].Rows[j]["OperationCode"].ToString();
                //    c1FlexGridClassic1[c1FlexGridClassic1.Rows.Count - 1, 2] = dt.Tables[1].Rows[j]["OperationName"].ToString();
                //    if (j == 0)
                //    {

                //        for (int i = 0; i < dt.Tables[0].Rows.Count; i++)
                //        {
                //            c1FlexGridClassic1.Cols.Count += 1;
                //            c1FlexGridClassic1[0, c1FlexGridClassic1.Cols.Count - 1] = dt.Tables[0].Rows[i]["ItemCode"].ToString();
                //            c1FlexGridClassic1[1, c1FlexGridClassic1.Cols.Count - 1] = dt.Tables[0].Rows[i]["ItemName"].ToString();
                //            c1FlexGridClassic1.Cols[c1FlexGridClassic1.Cols.Count - 1].DataType = typeof(Boolean);
                //            //c1FlexGridClassic1[c1FlexGridClassic1.Rows.Count-1,c1FlexGridClassic1.Cols.Count-1] = true;
                //        }
                //    }
                //}
                //for (int m = 0; m < c1FlexGridClassic1.Rows.Count - 2; m++)
                //{
                //    for (int n = 1; n < c1FlexGridClassic1.Cols.Count - 2; n++)
                //    {

                //        var Results = from Row in dt.Tables[2].AsEnumerable()
                //                      where Row.Field<string>("ItemCode") == Convert.ToString(c1FlexGridClassic1[0, n + 2]) &&
                //                      Row.Field<string>("OperationCode") == Convert.ToString(c1FlexGridClassic1[m + 2, 1])
                //                      select Row;
                //        DataTable Found1 = new DataTable();
                //        if (Results.Any())
                //        {
                //            Found1 = Results.CopyToDataTable();
                //        }
                //        if (Found1.Rows.Count > 0)
                //        {
                //            c1FlexGridClassic1[m + 2, n + 2] = true;
                //        }
                //    }
                //}
                c1FlexGridClassic1.AllowMerging = AllowMergingEnum.FixedOnly;
                c1FlexGridClassic1.AllowMerging = AllowMergingEnum.Free;
                c1FlexGridClassic1.Rows[0].AllowMerging = true;
                c1FlexGridClassic1.Rows[1].AllowMerging = true;
                c1FlexGridClassic1.Cols[0].AllowMerging = true;
                c1FlexGridClassic1.Cols[1].AllowMerging = true;
                c1FlexGridClassic1.Cols[2].AllowMerging = true;
                c1FlexGridClassic1.Rows[0].TextAlign = TextAlignEnum.CenterCenter;
            }
        }


        public void DisplayDtTableEnqDirectWithoutFlow(string WoNo, String Mould, String Item)
        {
            DataTable dt = new DataTable();
            dt = BL.EnquirySelected("FlowProcessWithoutFlow", Item, WoNo, "", "", Mould);
                    DataTable dtop = new DataTable();
                    dtop = BL.EnquirySelected("FlowProcessop", Item, WoNo, "", "", Mould);
                    if (dtop.Rows.Count > 0)
                    {
                        c1FlexGridClassic1.AllowMerging = AllowMergingEnum.FixedOnly;
                        c1FlexGridClassic1.Rows.Count = 2;
                        c1FlexGridClassic1.Rows.Fixed = 2;
                        c1FlexGridClassic1.Cols.Count = 3;
                        c1FlexGridClassic1.Cols.Fixed = 3;
                        c1FlexGridClassic1[0, 0] = "SL.No";
                        c1FlexGridClassic1[0, 1] = "Item Code";
                        c1FlexGridClassic1[0, 2] = "Item Name";
                        c1FlexGridClassic1[1, 0] = "SL.No";
                        c1FlexGridClassic1[1, 1] = "Item Code";
                        c1FlexGridClassic1[1, 2] = "Item Name";
                        for (int j = 0; j < dt.Rows.Count; j++)
                        {
                            c1FlexGridClassic1.Rows.Count += 1;
                            c1FlexGridClassic1[c1FlexGridClassic1.Rows.Count - 1, 0] = dt.Rows[j]["SlNo"].ToString();
                            c1FlexGridClassic1[c1FlexGridClassic1.Rows.Count - 1, 1] = dt.Rows[j]["ItemCode"].ToString();
                            c1FlexGridClassic1[c1FlexGridClassic1.Rows.Count - 1, 2] = dt.Rows[j]["ItemName"].ToString();
                            if (j == 0)
                            {

                                for (int i = 0; i < dtop.Rows.Count; i++)
                                {
                                    c1FlexGridClassic1.Cols.Count += 1;
                                    c1FlexGridClassic1[0, c1FlexGridClassic1.Cols.Count - 1] = dtop.Rows[i]["OperationCode"].ToString();
                                    c1FlexGridClassic1[1, c1FlexGridClassic1.Cols.Count - 1] = dtop.Rows[i]["OperationName"].ToString();
                                    c1FlexGridClassic1.Cols[c1FlexGridClassic1.Cols.Count - 1].DataType = typeof(Boolean);

                                }
                            }
                        }



                    }
                    c1FlexGridClassic1.AllowMerging = AllowMergingEnum.FixedOnly;
                    c1FlexGridClassic1.AllowMerging = AllowMergingEnum.Free;
                    c1FlexGridClassic1.Rows[0].AllowMerging = true;
                    c1FlexGridClassic1.Rows[1].AllowMerging = true;
                    c1FlexGridClassic1.Cols[0].AllowMerging = true;
                    c1FlexGridClassic1.Cols[1].AllowMerging = true;
                    c1FlexGridClassic1.Cols[2].AllowMerging = true;
                    c1FlexGridClassic1.Rows[0].TextAlign = TextAlignEnum.CenterCenter;
            
        }

        public void DisplayDt2NewTable(string WoNo)
        {
            DataTable dt = new DataTable();
            dt = BL.FlowProcessSelected("FlowProcessEditNew", "", WoNo, "", "", FrmViewNew.ListSubVar3);
            DataTable dtEop = new DataTable();
            dtEop = BL.FlowProcessSelected("FlowProcessEditopNew", "", WoNo, "", "", FrmViewNew.ListSubVar3);
            DataTable dtEop1 = new DataTable();
            dtEop1 = BL.FlowProcessSelected("FlowProcessoperationNew", "", WoNo, "", "", FrmViewNew.ListSubVar3);
            if (dtEop.Rows.Count > 0)
            {
                c1FlexGridClassic1.AllowMerging = AllowMergingEnum.FixedOnly;
                c1FlexGridClassic1.Rows.Count = 2;
                c1FlexGridClassic1.Rows.Fixed = 2;
                c1FlexGridClassic1.Cols.Count = 3;
                c1FlexGridClassic1.Cols.Fixed = 3;
                c1FlexGridClassic1[0, 0] = "SL.No";
                c1FlexGridClassic1[0, 1] = "Operation Code";
                c1FlexGridClassic1[0, 2] = "Operation Name";
                c1FlexGridClassic1[1, 0] = "SL.No";
                c1FlexGridClassic1[1, 1] = "Operation Code";
                c1FlexGridClassic1[1, 2] = "Operation Name";

                for (int i = 0; i < dtEop1.Rows.Count; i++)
                {
                    c1FlexGridClassic1.Cols.Count += 1;
                    c1FlexGridClassic1[0, c1FlexGridClassic1.Cols.Count - 1] = dtEop1.Rows[i]["OperationCode"].ToString(); //dt.Rows[i]["ItemCode"].ToString();
                    c1FlexGridClassic1[1, c1FlexGridClassic1.Cols.Count - 1] = dtEop1.Rows[i]["OperationName"].ToString(); //dt.Rows[i]["ItemName"].ToString();
                    c1FlexGridClassic1.Cols[c1FlexGridClassic1.Cols.Count - 1].DataType = typeof(Boolean);
                }
                for (int k1 = 0; k1 < dt.Rows.Count; k1++)
                {
                    c1FlexGridClassic1.Rows.Count += 1;
                    c1FlexGridClassic1[c1FlexGridClassic1.Rows.Count - 1, 0] = k1 + 1;
                    c1FlexGridClassic1[c1FlexGridClassic1.Rows.Count - 1, 1] = dt.Rows[k1]["ItemCode"].ToString();  //dtEop1.Rows[k1]["OperationCode"].ToString();
                    c1FlexGridClassic1[c1FlexGridClassic1.Rows.Count - 1, 2] = dt.Rows[k1]["ItemName"].ToString(); // dtEop1.Rows[k1]["OperationName"].ToString();
                    if (dtEop.Rows.Count > 0)
                    {

                        //for (int k = 0; k < dtEop.Rows.Count; k++)
                        //{

                        for (int j = 3; j < c1FlexGridClassic1.Cols.Count; j++)
                        {
                            var Results = from Row in dtEop.AsEnumerable()
                                          where Row.Field<string>("OperationCode") == Convert.ToString(c1FlexGridClassic1[0, j]) &&
                                          Row.Field<string>("ItemCode") == Convert.ToString(dt.Rows[k1]["ItemCode"].ToString())
                                          select Row;
                            DataTable Found1 = new DataTable();
                            if (Results.Any())
                            {
                                Found1 = Results.CopyToDataTable();
                            }
                            if (Found1.Rows.Count > 0)
                            {
                                c1FlexGridClassic1[c1FlexGridClassic1.Rows.Count - 1, j] = true;
                            }

                        }
                        //}
                    }
                }




                //for (int j = 0; j < dt.Tables[1].Rows.Count; j++)
                //{
                //    c1FlexGridClassic1.Rows.Count += 1;
                //    c1FlexGridClassic1[c1FlexGridClassic1.Rows.Count - 1, 0] = dt.Tables[1].Rows[j]["SlNo"].ToString();
                //    c1FlexGridClassic1[c1FlexGridClassic1.Rows.Count - 1, 1] = dt.Tables[1].Rows[j]["OperationCode"].ToString();
                //    c1FlexGridClassic1[c1FlexGridClassic1.Rows.Count - 1, 2] = dt.Tables[1].Rows[j]["OperationName"].ToString();
                //    if (j == 0)
                //    {

                //        for (int i = 0; i < dt.Tables[0].Rows.Count; i++)
                //        {
                //            c1FlexGridClassic1.Cols.Count += 1;
                //            c1FlexGridClassic1[0, c1FlexGridClassic1.Cols.Count - 1] = dt.Tables[0].Rows[i]["ItemCode"].ToString();
                //            c1FlexGridClassic1[1, c1FlexGridClassic1.Cols.Count - 1] = dt.Tables[0].Rows[i]["ItemName"].ToString();
                //            c1FlexGridClassic1.Cols[c1FlexGridClassic1.Cols.Count - 1].DataType = typeof(Boolean);
                //            //c1FlexGridClassic1[c1FlexGridClassic1.Rows.Count-1,c1FlexGridClassic1.Cols.Count-1] = true;
                //        }
                //    }
                //}
                //for (int m = 0; m < c1FlexGridClassic1.Rows.Count - 2; m++)
                //{
                //    for (int n = 1; n < c1FlexGridClassic1.Cols.Count - 2; n++)
                //    {

                //        var Results = from Row in dt.Tables[2].AsEnumerable()
                //                      where Row.Field<string>("ItemCode") == Convert.ToString(c1FlexGridClassic1[0, n + 2]) &&
                //                      Row.Field<string>("OperationCode") == Convert.ToString(c1FlexGridClassic1[m + 2, 1])
                //                      select Row;
                //        DataTable Found1 = new DataTable();
                //        if (Results.Any())
                //        {
                //            Found1 = Results.CopyToDataTable();
                //        }
                //        if (Found1.Rows.Count > 0)
                //        {
                //            c1FlexGridClassic1[m + 2, n + 2] = true;
                //        }
                //    }
                //}



            }
            c1FlexGridClassic1.AllowMerging = AllowMergingEnum.FixedOnly;
            c1FlexGridClassic1.AllowMerging = AllowMergingEnum.Free;
            c1FlexGridClassic1.Rows[0].AllowMerging = true;
            c1FlexGridClassic1.Rows[1].AllowMerging = true;
            c1FlexGridClassic1.Cols[0].AllowMerging = true;
            c1FlexGridClassic1.Cols[1].AllowMerging = true;
            c1FlexGridClassic1.Cols[2].AllowMerging = true;
            c1FlexGridClassic1.Rows[0].TextAlign = TextAlignEnum.CenterCenter;

        }

        public void DisplayDtTable(string WoNo)
        {
            DataTable dt = new DataTable();
            dt = BL.FlowProcessSelected("FlowProcessEdit", "", WoNo, "", "", FrmViewNew.ListSubVar3);
            DataTable dtEop = new DataTable();
            dtEop = BL.FlowProcessSelected("FlowProcessEditop", "", WoNo, "", "", FrmViewNew.ListSubVar3);
            DataTable dtEop1 = new DataTable();
            dtEop1 = BL.FlowProcessSelected("FlowProcessoperation", "", WoNo, "", "", FrmViewNew.ListSubVar3);
            if (dtEop.Rows.Count > 0)
            {
                c1FlexGridClassic1.AllowMerging = AllowMergingEnum.FixedOnly;
                c1FlexGridClassic1.Rows.Count = 2;
                c1FlexGridClassic1.Rows.Fixed = 2;
                c1FlexGridClassic1.Cols.Count = 3;
                c1FlexGridClassic1.Cols.Fixed = 3;
                c1FlexGridClassic1[0, 0] = "SL.No";
                c1FlexGridClassic1[0, 1] = "Operation Code";
                c1FlexGridClassic1[0, 2] = "Operation Name";
                c1FlexGridClassic1[1, 0] = "SL.No";
                c1FlexGridClassic1[1, 1] = "Operation Code";
                c1FlexGridClassic1[1, 2] = "Operation Name";

                for (int i = 0; i < dtEop1.Rows.Count; i++)
                {
                    c1FlexGridClassic1.Cols.Count += 1;
                    c1FlexGridClassic1[0, c1FlexGridClassic1.Cols.Count - 1] = dtEop1.Rows[i]["OperationCode"].ToString(); //dt.Rows[i]["ItemCode"].ToString();
                    c1FlexGridClassic1[1, c1FlexGridClassic1.Cols.Count - 1] = dtEop1.Rows[i]["OperationName"].ToString(); //dt.Rows[i]["ItemName"].ToString();
                    c1FlexGridClassic1.Cols[c1FlexGridClassic1.Cols.Count - 1].DataType = typeof(Boolean);
                }
                for (int k1 = 0; k1 < dt.Rows.Count; k1++)
                {
                    c1FlexGridClassic1.Rows.Count += 1;
                    c1FlexGridClassic1[c1FlexGridClassic1.Rows.Count - 1, 0] = k1 + 1;
                    c1FlexGridClassic1[c1FlexGridClassic1.Rows.Count - 1, 1] = dt.Rows[k1]["ItemCode"].ToString();  //dtEop1.Rows[k1]["OperationCode"].ToString();
                    c1FlexGridClassic1[c1FlexGridClassic1.Rows.Count - 1, 2] = dt.Rows[k1]["ItemName"].ToString(); // dtEop1.Rows[k1]["OperationName"].ToString();
                    if (dtEop.Rows.Count > 0)
                    {

                        //for (int k = 0; k < dtEop.Rows.Count; k++)
                        //{
                            
                            for (int j = 3; j < c1FlexGridClassic1.Cols.Count; j++)
                            {
                                var Results = from Row in dtEop.AsEnumerable()
                                              where Row.Field<string>("OperationCode") == Convert.ToString(c1FlexGridClassic1[0, j]) &&
                                              Row.Field<string>("ItemCode") == Convert.ToString(dt.Rows[k1]["ItemCode"].ToString())
                                              select Row;
                                DataTable Found1 = new DataTable();
                                if (Results.Any())
                                {
                                    Found1 = Results.CopyToDataTable();
                                }
                                if (Found1.Rows.Count > 0)
                                {
                                    c1FlexGridClassic1[c1FlexGridClassic1.Rows.Count - 1, j] = true;
                                }

                            }
                        //}
                    }
                }




                //for (int j = 0; j < dt.Tables[1].Rows.Count; j++)
                //{
                //    c1FlexGridClassic1.Rows.Count += 1;
                //    c1FlexGridClassic1[c1FlexGridClassic1.Rows.Count - 1, 0] = dt.Tables[1].Rows[j]["SlNo"].ToString();
                //    c1FlexGridClassic1[c1FlexGridClassic1.Rows.Count - 1, 1] = dt.Tables[1].Rows[j]["OperationCode"].ToString();
                //    c1FlexGridClassic1[c1FlexGridClassic1.Rows.Count - 1, 2] = dt.Tables[1].Rows[j]["OperationName"].ToString();
                //    if (j == 0)
                //    {

                //        for (int i = 0; i < dt.Tables[0].Rows.Count; i++)
                //        {
                //            c1FlexGridClassic1.Cols.Count += 1;
                //            c1FlexGridClassic1[0, c1FlexGridClassic1.Cols.Count - 1] = dt.Tables[0].Rows[i]["ItemCode"].ToString();
                //            c1FlexGridClassic1[1, c1FlexGridClassic1.Cols.Count - 1] = dt.Tables[0].Rows[i]["ItemName"].ToString();
                //            c1FlexGridClassic1.Cols[c1FlexGridClassic1.Cols.Count - 1].DataType = typeof(Boolean);
                //            //c1FlexGridClassic1[c1FlexGridClassic1.Rows.Count-1,c1FlexGridClassic1.Cols.Count-1] = true;
                //        }
                //    }
                //}
                //for (int m = 0; m < c1FlexGridClassic1.Rows.Count - 2; m++)
                //{
                //    for (int n = 1; n < c1FlexGridClassic1.Cols.Count - 2; n++)
                //    {

                //        var Results = from Row in dt.Tables[2].AsEnumerable()
                //                      where Row.Field<string>("ItemCode") == Convert.ToString(c1FlexGridClassic1[0, n + 2]) &&
                //                      Row.Field<string>("OperationCode") == Convert.ToString(c1FlexGridClassic1[m + 2, 1])
                //                      select Row;
                //        DataTable Found1 = new DataTable();
                //        if (Results.Any())
                //        {
                //            Found1 = Results.CopyToDataTable();
                //        }
                //        if (Found1.Rows.Count > 0)
                //        {
                //            c1FlexGridClassic1[m + 2, n + 2] = true;
                //        }
                //    }
                //}



            }
            c1FlexGridClassic1.AllowMerging = AllowMergingEnum.FixedOnly;
            c1FlexGridClassic1.AllowMerging = AllowMergingEnum.Free;
            c1FlexGridClassic1.Rows[0].AllowMerging = true;
            c1FlexGridClassic1.Rows[1].AllowMerging = true;
            c1FlexGridClassic1.Cols[0].AllowMerging = true;
            c1FlexGridClassic1.Cols[1].AllowMerging = true;
            c1FlexGridClassic1.Cols[2].AllowMerging = true;
            c1FlexGridClassic1.Rows[0].TextAlign = TextAlignEnum.CenterCenter;

        }
        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {

            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {

                  

                case "LOCATION":
                    TxtLocCode.Text = FrmViewNew.listvar;
                    TxtLocName.Text = FrmViewNew.ListSubVar;
                    break;
                case "FlowLocation":
                    TxtSLoc.Text= FrmViewNew.listvar;
                    TxtsLocName.Text = FrmViewNew.ListSubVar;
                    break;
                case "FlowWoNo":
                    TxtSWoNo.Text = FrmViewNew.listvar;
                    break;
                case "FlowWorkOrderNo":
                    TxtWoNo.Text = FrmViewNew.listvar;
                    TxtWoDate.Text = Convert.ToDateTime(FrmViewNew.ListSubVar).ToString("dd/MM/yyyy");
                    TxtCustCode.Text = FrmViewNew.ListSubVar1;
                    TxtCustName.Text = FrmViewNew.ListSubVar2;
                    TxtMould.Text = FrmViewNew.ListSubVar3;
                    txtMouldName.Text = FrmViewNew.ListSubVar4;
                    DataTable dt = new DataTable();
                    dt = BL.FlowProcessSelected("FlowProcess", "", FrmViewNew.listvar, "", "", FrmViewNew.ListSubVar3);
                    DataTable dtop = new DataTable();
                    dtop = BL.FlowProcessSelected("FlowProcessop", "", FrmViewNew.listvar, "", "", FrmViewNew.ListSubVar3);
                    if (dtop.Rows.Count > 0)
                    {
                        c1FlexGridClassic1.AllowMerging = AllowMergingEnum.FixedOnly;
                        c1FlexGridClassic1.Rows.Count = 2;
                        c1FlexGridClassic1.Rows.Fixed = 2;
                        c1FlexGridClassic1.Cols.Count = 3;
                        c1FlexGridClassic1.Cols.Fixed = 3;
                        c1FlexGridClassic1[0, 0] = "SL.No";
                        c1FlexGridClassic1[0, 1] = "Item Code";
                        c1FlexGridClassic1[0, 2] = "Item Name";
                        c1FlexGridClassic1[1, 0] = "SL.No";
                        c1FlexGridClassic1[1, 1] = "Item Code";
                        c1FlexGridClassic1[1, 2] = "Item Name";
                        for (int j = 0; j < dt.Rows.Count; j++)
                        {
                            c1FlexGridClassic1.Rows.Count += 1;
                            c1FlexGridClassic1[c1FlexGridClassic1.Rows.Count - 1, 0] = dt.Rows[j]["SlNo"].ToString();
                            c1FlexGridClassic1[c1FlexGridClassic1.Rows.Count - 1, 1] = dt.Rows[j]["ItemCode"].ToString();
                            c1FlexGridClassic1[c1FlexGridClassic1.Rows.Count - 1, 2] = dt.Rows[j]["ItemName"].ToString();
                            if (j == 0)
                            {

                                for (int i = 0; i < dtop.Rows.Count; i++)
                                {
                                    c1FlexGridClassic1.Cols.Count += 1;
                                    c1FlexGridClassic1[0, c1FlexGridClassic1.Cols.Count - 1] = dtop.Rows[i]["OperationCode"].ToString();
                                    c1FlexGridClassic1[1, c1FlexGridClassic1.Cols.Count - 1] = dtop.Rows[i]["OperationName"].ToString();
                                    c1FlexGridClassic1.Cols[c1FlexGridClassic1.Cols.Count - 1].DataType = typeof(Boolean);

                                }
                            }
                        }
                       


                    }
                    c1FlexGridClassic1.AllowMerging = AllowMergingEnum.FixedOnly;
                    c1FlexGridClassic1.AllowMerging = AllowMergingEnum.Free;
                    c1FlexGridClassic1.Rows[0].AllowMerging = true;
                    c1FlexGridClassic1.Rows[1].AllowMerging = true;
                    c1FlexGridClassic1.Cols[0].AllowMerging = true;
                    c1FlexGridClassic1.Cols[1].AllowMerging = true;
                    c1FlexGridClassic1.Cols[2].AllowMerging = true;
                    c1FlexGridClassic1.Rows[0].TextAlign = TextAlignEnum.CenterCenter;


                    break;
                case "Character":
                    int RowCount = flowgridinner.RowCount;
                    if ((flowgridinner.CurrentCell.RowIndex + 1) == RowCount)
                    {
                        RowCount = flowgridinner.RowCount;
                        flowgridinner.Rows.Add();
                        flowgridinner.Rows[RowCount - 1].Cells[1].Value = FrmViewNew.listvar;
                        flowgridinner.Rows[RowCount - 1].Cells[2].Selected = true;
                        flowgridinner.CurrentCell = flowgridinner.Rows[RowCount - 1].Cells[2];
                    }
                    else
                    {
                        flowgridinner.CurrentRow.Cells[1].Value = FrmViewNew.listvar;
                        flowgridinner.CurrentRow.Cells[2].Selected = true;
                        flowgridinner.CurrentCell = flowgridinner.CurrentRow.Cells[2];
                    }
                    break;

                case "VendorDetailsFP":

                    int RowCount1 = FlxToolBOM.Rows.Count;
                    if ((FlxToolBOM.Row + 1) == RowCount1)
                    {


                        RowCount1 = FlxToolBOM.Rows.Count;
                        FlxToolBOM[RowCount1 - 1, 19] = FrmViewNew.listvar;
                        FlxToolBOM[RowCount1 - 1, 20] = FrmViewNew.ListSubVar;

                        SW.SWRowHeaderNocomp(FlxToolBOM);
                    }
                    else
                    {
                        int selectRow1 = FlxToolBOM.Row;
                        FlxToolBOM[selectRow1, 19] = FrmViewNew.listvar;
                        FlxToolBOM[selectRow1, 20] = FrmViewNew.ListSubVar;
                        SW.SWRowHeaderNocomp(FlxToolBOM);
                    }
                    break;
                case "VendorDetailsSC":

                    int RowCount3 = FlxToolBOM.Rows.Count;
                    if ((FlxToolBOM.Row + 1) == RowCount3)
                    {


                        RowCount3 = FlxToolBOM.Rows.Count;
                        FlxToolBOM[RowCount3 - 1, 19] = FrmViewNew.listvar;
                        FlxToolBOM[RowCount3 - 1, 20] = FrmViewNew.ListSubVar;

                        SW.SWRowHeaderNocomp(FlxToolBOM);
                    }
                    else
                    {
                        int selectRow1 = FlxToolBOM.Row;
                        FlxToolBOM[selectRow1, 19] = FrmViewNew.listvar;
                        FlxToolBOM[selectRow1, 20] = FrmViewNew.ListSubVar;
                        SW.SWRowHeaderNocomp(FlxToolBOM);
                    }
                    break;
                case "Grade":
                    int RowCount5 = FlxToolBOM.Rows.Count;
                    if ((FlxToolBOM.Row + 1) == RowCount5)
                    {
                        RowCount5 = FlxToolBOM.Rows.Count;                    
                        FlxToolBOM[RowCount5 - 1, 18] = FrmViewNew.ListSubVar;
                        SW.SWRowHeaderNocomp(FlxToolBOM);
                    }
                    else
                    {
                        int selectRow1 = FlxToolBOM.Row;                  
                        FlxToolBOM[selectRow1, 18] = FrmViewNew.ListSubVar;
                        SW.SWRowHeaderNocomp(FlxToolBOM);
                    }
                    break;
                case "MethodCheck":
                    RowCount = flowgridinner.RowCount;
                    if ((flowgridinner.CurrentCell.RowIndex + 1) == RowCount)
                    {
                        RowCount = flowgridinner.RowCount;
                        flowgridinner.Rows.Add();
                        flowgridinner.Rows[RowCount - 1].Cells[8].Value = FrmViewNew.listvar;
                        flowgridinner.Rows[RowCount].Cells[0].Selected = true;
                        flowgridinner.CurrentCell = flowgridinner.Rows[RowCount].Cells[0];
                    }
                    else
                    {
                        RowCount = flowgridinner.RowCount;
                        flowgridinner.CurrentRow.Cells[8].Value = FrmViewNew.listvar;
                        flowgridinner.Rows[RowCount - 1].Cells[0].Selected = true;
                        flowgridinner.CurrentCell = flowgridinner.Rows[RowCount - 1].Cells[0];
                    }
                    break;
            }

        }
     

        private void FrmFlowProcess_Load(object sender, EventArgs e)
        {
            
            SW.SWGridColor(flowgridinner);
            SW.SWRowHeaderNo(flowgridinner);
            if (Approve == "1")
            {
                DtData1.Columns.Add(new DataColumn("InternalWono", typeof(string)));
                DtData1.Columns.Add(new DataColumn("MouldNo", typeof(string)));
                DtData1.Columns.Add(new DataColumn("OperationCode", typeof(string)));
                DtData1.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                DtData1.Columns.Add(new DataColumn("ItemName", typeof(string)));
                DtData1.Columns.Add(new DataColumn("LocationCode", typeof(string)));
                DtData1.Columns.Add(new DataColumn("StartDate", typeof(string)));
                DtData1.Columns.Add(new DataColumn("EndDate", typeof(string)));
                DtData1.Columns.Add(new DataColumn("TotalHours", typeof(string)));
                DtData1.Columns.Add(new DataColumn("Inprocess", typeof(string)));
                DtData1.Columns.Add(new DataColumn("FirstOperation", typeof(string)));
                DtData1.Columns.Add(new DataColumn("OperationNo", typeof(string)));


                DtData2.Columns.Add(new DataColumn("ItemCode", typeof(String)));
                DtData2.Columns.Add(new DataColumn("ItemName", typeof(String)));
                DtData2.Columns.Add(new DataColumn("OpCode", typeof(String)));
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

                tabControl2.TabPages.Remove(tabPage2);
            }
        }
        public void Displayinner(String Type, string EntryNo, String ScrapCode)
        {
            try
            {
                DataTable dtinner = new DataTable();
                dtinner = BL.FlowProcessSelected("Selectinner", "", EntryNo, ScrapCode, "", "");
                DtData1 = dtinner;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void DisplayinnerEnq(String Type, string EntryNo, String ScrapCode)
        {
            try
            {
                DataTable dtinner = new DataTable();
                dtinner = BL.EnquirySelected("SelectinnerFP", "", EntryNo, ScrapCode, "", "");
                DtData1 = dtinner;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void DisplayinnerEnqDirect(String Type, string EntryNo, String ScrapCode)
        {
            try
            {
                DataTable dtinner = new DataTable();
                dtinner = BL.EnquirySelected("SelectinnerFPDirect", "", Type, ScrapCode, "", "");
                DtData1 = dtinner;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        
        public void DisplayParameters(string Type, string Wono, String PartNo)
        {
            try
            {
                DtData2 = new DataTable();
                DtData2 = BL.FlowProcessSelected("SelectParameter", "", Wono, PartNo, "", "");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void DisplayParametersEnq(string Type, string Wono, String PartNo)
        {
            try
            {
                DtData2 = new DataTable();
                DtData2 = BL.EnquirySelected("SelectParameterFP", "", Wono, PartNo, "", "");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void DisplayParametersEnqDirect(string Type, string Wono, String PartNo)
        {
            try
            {
                DtData2 = new DataTable();
                DtData2 = BL.EnquirySelected("SelectParameterFPDirect", "", Type, PartNo, "", "");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        
        private void FillGrid()
        {
            ToolFlowEdit.Rows.Count = 1;
            DataTable dt = new DataTable();
            dt = BL.FlowProcessSelected("FillGrid","","","","","");
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    ToolFlowEdit.Rows.Add();
                    ToolFlowEdit[i + 1, 1] = dt.Rows[i]["LocationCode"].ToString();
                    ToolFlowEdit[i + 1, 2] = dt.Rows[i]["InternalWoNo"].ToString();
                    ToolFlowEdit[i + 1, 3] = dt.Rows[i]["MouldNo"].ToString();
                }
            }

            SW.SWRowHeaderNocomp(ToolFlowEdit);
        }
        private void GetData()
        {
            ToolFlowEdit.Rows.Count = 1;
            DataTable dt = new DataTable();
            dt = BL.FlowProcessSelected("Get",TxtSLoc.Text,TxtSWoNo.Text, "", "", "");
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    ToolFlowEdit.Rows.Add();
                    ToolFlowEdit[i + 1, 1] = dt.Rows[i]["LocationCode"].ToString();
                    ToolFlowEdit[i + 1, 2] = dt.Rows[i]["InternalWoNo"].ToString();
                    ToolFlowEdit[i + 1, 3] = dt.Rows[i]["MouldNo"].ToString();
                }
            }

            SW.SWRowHeaderNocomp(ToolFlowEdit);
        }

        private void TxtLocCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("LOCATION");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ToolFlowProcess");
            FrmV.ShowDialog(this);
        }

        private void TxtLocCode_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("LOCATION");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ToolFlowProcess");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtLocCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("LOCATION");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ToolFlowProcess");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

        private void TxtLocCode_Enter(object sender, EventArgs e)
        {
            lblhelp1.Visible = true;
        }

        private void TxtLocCode_Leave(object sender, EventArgs e)
        {
            lblhelp1.Visible = false;
        }

        private void TxtWoNo_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("FlowWorkOrderNo");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ToolFlowProcess");
            FrmV.ShowDialog(this);
        }

        private void TxtWoNo_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("FlowWorkOrderNo");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ToolFlowProcess");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtWoNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("FlowWorkOrderNo");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ToolFlowProcess");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

        private void TxtWoNo_Enter(object sender, EventArgs e)
        {
            label3.Visible = true;
        }

        private void TxtWoNo_Leave(object sender, EventArgs e)
        {
            label3.Visible = false;
        }

        private void btCancel_Click(object sender, EventArgs e)
        {
          
            StrAction = "Cancel";
            SW.SWFormButtonStatus(this, StrAction);
            PnlFlowProcess.Visible = false;
            c1FlexGridClassic1.Visible = true;
            SW.SWCntrlsClear(this);
            c1FlexGridClassic1.Rows.Count = 0;
            c1FlexGridClassic1.Cols.Count = 0;
            DtData1.Rows.Clear();
            DtAllocate1.Rows.Clear();
            DtData2.Rows.Clear();
            DtAllocate2.Rows.Clear();
            BtnSubmit.Text = "&Submit";
            StrAction = "Save";
        }

        private void c1FlexGridClassic1_Click(object sender, EventArgs e)
        {
            if (c1FlexGridClassic1.Rows.Count > 0)
            {
                if (c1FlexGridClassic1.Cols.Count > 0)
                {
                    int selectedcols = c1FlexGridClassic1.Col;
                    int selectedrow = c1FlexGridClassic1.Row;
                    c1FlexGridClassic1.Select(selectedrow, selectedcols);
                  
                }
            }
        }
        private void InnerDataScrap(DataTable DT1)
        {
            try
            {
                string InternalWono = TxtWoNo.Text;
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {

                        if ((DtData1.Rows[j - 1]["InternalWono"].ToString() == InternalWono && DtData1.Rows[j - 1]["MouldNo"].ToString() == Convert.ToString(TxtMould.Text)
                             && DtData1.Rows[j - 1]["OperationCode"].ToString() == Convert.ToString(txtInnerOperation.Text)
                             && DtData1.Rows[j - 1]["ItemCode"].ToString() == Convert.ToString(TxtInnerItemCode.Text)))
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
        public void ReadScrapDetail()
        {
            InnerDataScrap(DtData1);

            if (ChkFirstoperation.Checked == true)
            {
                var Results3 = from row in DtData1.AsEnumerable()
                               where ((row.Field<string>("ItemCode") == TxtInnerItemCode.Text)
                               && (row.Field<string>("FirstOperation") == "1"))
                               select row;
                DataTable Found1 = new DataTable();
                if (Results3.Any())
                {
                    Found1 = Results3.CopyToDataTable();
                }
                if (Found1.Rows.Count > 0)
                {
                    MessageBox.Show("Already choosed First Opearion");
                    int SelectedRow = c1FlexGridClassic1.Row;
                    int SelectedCols = c1FlexGridClassic1.Col;
                    c1FlexGridClassic1[SelectedRow, SelectedCols] = false;
                    return;
                }
            }
            if (TxtOpNo.Text == "")
            {
                MessageBox.Show("OperationNo Should not be Empty");
                return;
            }

            if (ChkFirstoperation.Checked == false)
            {
                var Results3 = from row in DtData1.AsEnumerable()
                               where ((row.Field<string>("ItemCode") == TxtInnerItemCode.Text)
                               && (row.Field<string>("OperationNo") == TxtOpNo.Text))
                               select row;
                DataTable Found1 = new DataTable();
                if (Results3.Any())
                {
                    Found1 = Results3.CopyToDataTable();
                }
                if (Found1.Rows.Count > 0)
                {
                    MessageBox.Show("OperationNo Already Exists");
                    int SelectedRow = c1FlexGridClassic1.Row;
                    int SelectedCols = c1FlexGridClassic1.Col;
                    c1FlexGridClassic1[SelectedRow, SelectedCols] = false;
                    return;
                }
            }

            DRow1 = DtData1.NewRow();
            DRow1["InternalWono"] = Convert.ToString(TxtWoNo.Text);
            DRow1["MouldNo"] = TxtMould.Text;
            DRow1["OperationCode"] = Convert.ToString(txtInnerOperation.Text);
            DRow1["ItemCode"] = Convert.ToString(TxtInnerItemCode.Text);
            DRow1["ItemName"] = Convert.ToString(txtInnerItemName.Text);
            if (CmbType.Text != "")
            {
                DRow1["LocationCode"] = Convert.ToString(CmbType.Text);
            }
            else
            {
                DRow1["LocationCode"] = "InHouse";
            }
            DRow1["StartDate"] = Convert.ToString(DTP1.Text);
            DRow1["EndDate"] = Convert.ToString(DTP2.Text);
            DRow1["TotalHours"] = Convert.ToString(TxtHours.Text);

            if (ChkInprocess.Checked == true)
            {
                DRow1["Inprocess"] = "1";
            }
            else
            {
                DRow1["Inprocess"] = "0";
            }
            if (ChkFirstoperation.Checked == true)
            {
                DRow1["FirstOperation"] = "1";
            }
            else
            {
                DRow1["FirstOperation"] = "0";
            }
            DRow1["OperationNo"] = Convert.ToString(TxtOpNo.Text);
            DtData1.Rows.Add(DRow1);
            DtAllocate1 = DtData1;
        }

        private void BtnOK_Click(object sender, EventArgs e)
        {
            ReadScrapDetail();
            TxtInnerItemCode.Clear();
            txtInnerItemName.Clear();
            txtInnerOperation.Clear();
            TxtInnerOpName.Clear();
            ChkInprocess.Checked = false;            
            ChkFirstoperation.Checked = false;
            CmbType.SelectedIndex = -1;
            TxtHours.Clear();
            PnlFlowProcess.Visible = false;
            c1FlexGridClassic1.Visible = true;
            TxtOpNo.Clear();
        }


        private void BtnCancel_Click(object sender, EventArgs e)
        {
           
            TxtInnerItemCode.Clear();
            txtInnerItemName.Clear();
            txtInnerOperation.Clear();
            TxtInnerOpName.Clear();
            ChkFirstoperation.Checked = false;
            CmbType.SelectedIndex = -1;
            TxtHours.Clear();
            PnlFlowProcess.Visible = false;
            c1FlexGridClassic1.Visible = true;
           
        }

        private void TxtHours_Validating(object sender, CancelEventArgs e)
        {
          
        }

        private void TxtHours_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {

                if (TxtHours.Text != "")
                {
                    int keyascii = 0;
                    keyascii = Convert.ToInt32(e.KeyChar);
                    if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                    {
                        if (SW.SWDateChar(keyascii) != 0)
                        {
                            e.Handled = true;
                            SW.SWTime(keyascii, TxtHours);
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

        private void TxtHours_Leave(object sender, EventArgs e)
        {
            if (TxtHours.Text != "")
            {
                System.Text.RegularExpressions.Regex rTime = new System.Text.RegularExpressions.Regex(@"[0-2][0-9]\:[0-6][0-9]");
                if (TxtHours.Text.Length > 0)
                {
                    if (!rTime.IsMatch(TxtHours.Text))
                    {
                        MessageBox.Show("Please provide the time in hh:mm format", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        TxtHours.Clear();
                        TxtHours.Focus();
                    }
                }

            }
        }
        private bool ChkInnerData(DataTable DataTab, String st, string ItemCode, String OperationCode)
        {

            bool ChkInnerData = false;

            int SelectedRow = c1FlexGridClassic1.Row;
            int SelectedCols = c1FlexGridClassic1.Col;

            if (Convert.ToBoolean(c1FlexGridClassic1[SelectedRow, SelectedCols]) == true)
            {
                String str = null;
                str = DataTab.ToString();
                if (st == "DtData1")
                {
                    int inti = 0;
                    int intj = 0;
                    intj = DataTab.Rows.Count;
                    int intr = 0;
                    intr = 0;

                    for (inti = 0; inti <= intj - 1; inti++)
                    {
                        if (((DtData1.Rows[inti]["InternalWoNo"].ToString() == TxtWoNo.Text) & (DtData1.Rows[inti]["OperationCode"].ToString() == OperationCode)
                            & (DtData1.Rows[inti]["ItemCode"].ToString() == ItemCode)))
                        {

                            ChkInnerData = true;
                            intr += 1;
                        }
                    }
                }
            }

            return ChkInnerData;

        }
        private void FillScrapGrid(DataTable DataTab7, string st)
        {
            try
            {
                int SelectedRow = c1FlexGridClassic1.Row;
                int SelectedCols = c1FlexGridClassic1.Col;

                if (Convert.ToString(c1FlexGridClassic1[SelectedRow, 0]) != "")
                {

                    string str = null;
                    str = DataTab7.ToString();

                    if (st == "DtData1")
                    {
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab7.Rows.Count;
                        int intr = 0;
                        intr = 0;

                        for (inti = 0; inti <= intj - 1; inti++)
                        {

                            if ((DtData1.Rows[inti]["InternalWoNo"].ToString() == TxtWoNo.Text) && (DtData1.Rows[inti]["OperationCode"].ToString() == Convert.ToString(txtInnerOperation.Text))
                                && (DtData1.Rows[inti]["ItemCode"].ToString() == Convert.ToString(TxtInnerItemCode.Text)))
                            {
                                CmbType.Text = DataTab7.Rows[inti]["LocationCode"].ToString();
                                DTP1.Text = Convert.ToDateTime(DataTab7.Rows[inti]["StartDate"].ToString()).ToString("dd/MM/yyyy");
                                DTP2.Text = Convert.ToDateTime(DataTab7.Rows[inti]["EndDate"].ToString()).ToString("dd/MM/yyyy");
                                TxtHours.Text = Convert.ToString(DataTab7.Rows[inti]["TotalHours"]);
                                if (Convert.ToString(DataTab7.Rows[inti]["Inprocess"]) == "1")
                                {
                                    ChkInprocess.Checked = true;
                                }
                                else
                                {
                                    ChkInprocess.Checked = false;
                                }
                                if (Convert.ToString(DataTab7.Rows[inti]["FirstOperation"]) == "1")
                                {
                                    ChkFirstoperation.Checked = true;
                                }
                                else
                                {
                                    ChkFirstoperation.Checked = false;
                                }
                                TxtOpNo.Text = Convert.ToString(DataTab7.Rows[inti]["OperationNo"]);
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

        private void c1FlexGridClassic1_CellChecked(object sender, RowColEventArgs e)
        {

            if (c1FlexGridClassic1.Rows.Count > 0)
            {
                if (c1FlexGridClassic1.Cols.Count > 0)
                {
                    if (c1FlexGridClassic1.ColSel >= 3)
                    {
                        if (c1FlexGridClassic1.Rows.Count > 1)
                        {
                            int SelectedRow = c1FlexGridClassic1.Row;
                            int SelectedCols = c1FlexGridClassic1.Col;

                            if (Convert.ToBoolean(c1FlexGridClassic1[SelectedRow, SelectedCols]) == true)
                            {
                                c1FlexGridClassic1.Visible = false;
                                PnlFlowProcess.Visible = true;
                                TxtInnerItemCode.Text = Convert.ToString(c1FlexGridClassic1[SelectedRow, 1]);
                                txtInnerItemName.Text = Convert.ToString(c1FlexGridClassic1[SelectedRow, 2]);
                                txtInnerOperation.Text = Convert.ToString(c1FlexGridClassic1[0, SelectedCols]);
                                TxtInnerOpName.Text = Convert.ToString(c1FlexGridClassic1[1, SelectedCols]);
                                CmbType.Text = "Inhouse";
                                int CheckQc = Convert.ToInt16(SW.SWGet_Name("ChkQc", "Tbl_Operation", "OperationCode", txtInnerOperation.Text));
                                if (CheckQc == 1)
                                {
                                    Btnparameter.Enabled = true;
                                }
                                else
                                {
                                    Btnparameter.Enabled = false;
                                }

                                if (BtnSubmit.Text == "&Submit")
                                {
                                    if (CheckQc == 1)
                                    {
                                        InnerDataDel(DtData2);
                                        DataTable dt = new DataTable();
                                        dt = BL.EnquirySelected("SelectOperationParameter", txtInnerOperation.Text, "", "", "", "");
                                        if (dt.Rows.Count > 0)
                                        {
                                            //InnerDataDel(DtData2);
                                            for (int i = 0; i < dt.Rows.Count; i++)
                                            {
                                                DRow2 = DtData2.NewRow();
                                                DRow2["ItemCode"] = TxtInnerItemCode.Text;
                                                DRow2["ItemName"] = txtInnerItemName.Text;
                                                DRow2["OpCode"] = dt.Rows[i]["OpCode"].ToString();
                                                DRow2["Type"] = dt.Rows[i]["Type"].ToString();
                                                DRow2["Characters"] = dt.Rows[i]["Characters"].ToString();
                                                DRow2["Specification"] = dt.Rows[i]["Specification"].ToString();
                                                DRow2["TMinSign"] = dt.Rows[i]["TMinSign"].ToString();
                                                DRow2["TolMinimum"] = dt.Rows[i]["TolMinimum"].ToString();
                                                DRow2["TMaxSign"] = dt.Rows[i]["TMaxSign"].ToString();
                                                DRow2["TolMaximum"] = dt.Rows[i]["TolMaximum"].ToString();
                                                DRow2["MethOfCheck"] = dt.Rows[i]["MethOfCheck"].ToString();
                                                DRow2["SINo"] = dt.Rows[i]["SINo"].ToString();
                                                // DRow2["RowNo"] = dt.Rows[i]["RowNo"].ToString();
                                                DtData2.Rows.Add(DRow2);
                                            }

                                            //if (DtData2.Rows.Count >= 1)
                                            //{
                                            //    var Results = from row in DtData2.AsEnumerable()
                                            //                  where
                                            //                      ((row.Field<String>("OpCode") == txtInnerOperation.Text))
                                            //                  select row;
                                            //    DataTable DTVocuher = new DataTable();
                                            //    if (Results.Any())
                                            //    {
                                            //        DTVocuher = Results.CopyToDataTable();
                                            //    }
                                            //    DtData2 = DTVocuher.Copy();
                                            //}
                                            //else
                                            //{
                                            //DtData2 = dt.Copy();
                                            //}

                                        }
                                    }
                                }
                                //if (ChkInnerData(DtData1, "DtData1", TxtInnerItemCode.Text, txtInnerOperation.Text) == true)
                                //{
                                if (DtData1.Rows.Count > 0)
                                {
                                    FillScrapGrid(DtData1, "DtData1");
                                }
                                //}
                            }
                            else
                            {
                                InnerDataScrapNEw(DtData1);
                            }
                        }
                    }
                }
            }
        }
        private void InnerDataScrapNEw(DataTable DT1)
        {
            try
            {
                int SelectedRow = c1FlexGridClassic1.Row;
                int SelectedCols = c1FlexGridClassic1.Col;
                string InternalWono = TxtWoNo.Text;
                string OperationCode = Convert.ToString(c1FlexGridClassic1[0, SelectedCols]);
                string Itemcode = Convert.ToString(c1FlexGridClassic1[SelectedRow, 1]);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {

                        if ((DtData1.Rows[j - 1]["InternalWono"].ToString() == InternalWono && DtData1.Rows[j - 1]["MouldNo"].ToString() == Convert.ToString(TxtMould.Text)
                             && DtData1.Rows[j - 1]["OperationCode"].ToString() == Convert.ToString(OperationCode)
                             && DtData1.Rows[j - 1]["ItemCode"].ToString() == Convert.ToString(Itemcode)))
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
        private bool ChkInnerGridSuppQty(DataTable DataTab)
        {
            string ItemCode;
            Double  SchDtQty = 0;
            bool StrFlag = true;
            try
            {
                for (int j = 2; j < c1FlexGridClassic1.Rows.Count; j++)
                {

                    ItemCode = Convert.ToString(c1FlexGridClassic1[j, 1]);
                     
                        StrFlag = true;
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        SchDtQty = 0;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ((DataTab.Rows[inti]["ItemCode"].ToString() == ItemCode))
                            {
                                SchDtQty = SchDtQty + Convert.ToDouble(DataTab.Rows[inti]["FirstOperation"].ToString());                              
                                intr += 1;
                            }
                        }
                        if (1 != Math.Round(SchDtQty, 2))
                        {
                            MessageBox.Show("First operation should not Empty : " + ItemCode + " ", SW.strCompanyName);
                            StrFlag = false;
                            goto End;
                        }                       

                        SchDtQty = 0;    
                    
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        End:
            return StrFlag;
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    StrAction = "Save";
                }
                else if (BtnSubmit.Text == "&Submit1")
                {
                    StrAction = "Save1";
                }
                else
                {
                    StrAction = "Update";
                }
                if (ChkInnerGridSuppQty(DtData1) == false)
                {
                    return;
                }

                if (TxtLocCode.Text == "")
                {
                    MessageBox.Show("LocationCode Should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtLocCode.Focus();
                    return;
                }

                if (TxtWoNo.Text == "")
                {
                    MessageBox.Show("WoNo Should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtWoNo.Focus();
                    return;
                }

                if (SW.ValidateForm(this))
                {

                    if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        ChangeRecord(StrAction);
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
        public void ChangeRecord(String StrAction)
        {
            String StrFlagtype = "";
            if (StrAction == "Save")
            {
                StrFlagtype = "Insert";
                InsertTable(StrFlagtype);
            }
            if (StrAction == "Save1")
            {
                StrFlagtype = "Insert";
                InsertTable1(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertTable(StrFlagtype);
            }
        }
        private void InsertTable1(string FlagType)
        {
            DataTable dt = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            string com = TxtWoNo.Text;
            string Item = TxtMould.Text;
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("InternalWoNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("MouldNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("OperationCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("ItemCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("ItemName", typeof(string)));

            if (c1FlexGridClassic1.Rows.Count > 2)
            {
                for (int i = 2; i < c1FlexGridClassic1.Rows.Count; i++)
                {
                    for (int j = 3; j < c1FlexGridClassic1.Cols.Count; j++)
                    {
                        if (Convert.ToString(c1FlexGridClassic1[i, j]) == "True")
                        {
                            DRow = DtData.NewRow();
                            DRow["InternalWoNo"] = Convert.ToString(com);
                            DRow["MouldNo"] = Convert.ToString(Item);
                            DRow["OperationCode"] = Convert.ToString(c1FlexGridClassic1[0, j]);
                            DRow["ItemCode"] = Convert.ToString(c1FlexGridClassic1[i, 1]);
                            DRow["ItemName"] = Convert.ToString(c1FlexGridClassic1[i, 2]);
                            DtData.Rows.Add(DRow);
                            DtAllocate = DtData;
                        }
                    }
                }
            }
            DtAllocate1 = DtData1;
            DtAllocate2 = DtData2;
            DtAllocate6 = DtData6;
            DataTable DtData3 = new DataTable();
            DataTable DtAllocate3 = new DataTable();
          
            DataRow DRow3 = null;
            DtData3.Columns.Add(new DataColumn("InternalWoNo", typeof(string)));
            DtData3.Columns.Add(new DataColumn("FGItemCode", typeof(string)));
            DtData3.Columns.Add(new DataColumn("CategoryCode", typeof(string)));
            DtData3.Columns.Add(new DataColumn("ItemCode", typeof(string)));
            DtData3.Columns.Add(new DataColumn("ItemName", typeof(string)));
            DtData3.Columns.Add(new DataColumn("CustomerPartNo", typeof(string)));
            DtData3.Columns.Add(new DataColumn("MaterialCode", typeof(string)));
            DtData3.Columns.Add(new DataColumn("MaterialName", typeof(string)));
            DtData3.Columns.Add(new DataColumn("MaterialShape", typeof(string)));
            DtData3.Columns.Add(new DataColumn("Standard", typeof(String)));
            DtData3.Columns.Add(new DataColumn("Grade", typeof(String)));
            DtData3.Columns.Add(new DataColumn("QtyinNos", typeof(double)));
            DtData3.Columns.Add(new DataColumn("QtyinWeight", typeof(double)));
            DtData3.Columns.Add(new DataColumn("BLength", typeof(double)));
            DtData3.Columns.Add(new DataColumn("BWidth", typeof(double)));
            DtData3.Columns.Add(new DataColumn("BThickness", typeof(double)));
            DtData3.Columns.Add(new DataColumn("TotalQty", typeof(double)));
            DtData3.Columns.Add(new DataColumn("PurchaseQty", typeof(double)));
            DtData3.Columns.Add(new DataColumn("ActualDimension", typeof(String)));

            for (int i = 0; i < FlxToolBOM.Rows.Count - 1; i++)
            {
                DRow3 = DtData3.NewRow();
                DRow3["InternalWoNo"] = Convert.ToString(com);
                DRow3["FGItemCode"] = Convert.ToString(Item);
                DRow3["CategoryCode"] = Convert.ToString(FlxToolBOM[i + 1, 1]);
                DRow3["ItemCode"] = Convert.ToString(FlxToolBOM[i + 1, 2]);
                DRow3["ItemName"] = Convert.ToString(FlxToolBOM[i + 1, 3]);
                DRow3["CustomerPartNo"] = Convert.ToString(FlxToolBOM[i + 1, 4]);
                DRow3["MaterialCode"] = Convert.ToString(FlxToolBOM[i + 1, 5]);
                DRow3["MaterialName"] = Convert.ToString(FlxToolBOM[i + 1, 6]);
                DRow3["MaterialShape"] = Convert.ToString(FlxToolBOM[i + 1, 7]);
                DRow3["Standard"] = Convert.ToString(FlxToolBOM[i + 1, 8]);
                DRow3["Grade"] = Convert.ToString(FlxToolBOM[i + 1, 9]);
                DRow3["QtyinNos"] = Convert.ToDouble(FlxToolBOM[i + 1, 10]);
                DRow3["QtyinWeight"] = Convert.ToDouble(FlxToolBOM[i + 1, 11]);
                DRow3["BLength"] = Convert.ToDouble(FlxToolBOM[i + 1, 12]);
                DRow3["BWidth"] = Convert.ToDouble(FlxToolBOM[i + 1, 13]);
                DRow3["BThickness"] = Convert.ToDouble(FlxToolBOM[i + 1, 14]);
                DRow3["TotalQty"] = Convert.ToDouble(FlxToolBOM[i + 1, 15]);
                DRow3["PurchaseQty"] = Convert.ToDouble(FlxToolBOM[i + 1, 16]);
                DRow3["ActualDimension"] = Convert.ToString(FlxToolBOM[i + 1, 17]);


                DtData3.Rows.Add(DRow3);
                DtAllocate3 = DtData3;
            }
            
            DataTable DtAllocate115 = new DataTable();
            dt = BL.AutoDashcreation(TxtLocCode.Text, TxtWoNo.Text, TxtWoDate.Text, TxtCustCode.Text, TxtMould.Text, MdlAuto.StrUserName, SW.SWDateNow(),
                MdlAuto.StrAccYearNew, MdlAuto.SystemIP, FlagType, DtAllocate, DtAllocate1, DtAllocate2, DtAllocate3, DtAllocate3, "", "", "", DtAllocate115, BOMType,
                TxtValue1.Text, TxtValue2.Text, txtValue3.Text, DtAllocate6);
            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("This Entry" + " " + com + " " + "" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
               
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                c1FlexGridClassic1.Rows.Count = 0;
                c1FlexGridClassic1.Cols.Count = 0;
                DtData.Rows.Clear();
                DtData1.Rows.Clear();
                DtData2.Rows.Clear();
                DtAllocate.Rows.Clear();
                DtAllocate1.Rows.Clear();
                DtAllocate2.Rows.Clear();
                this.Close();
                FrmStorageLocationRpt InvoiceItemGraph = new FrmStorageLocationRpt();
                InvoiceItemGraph.WindowState = FormWindowState.Maximized;
                InvoiceItemGraph.Show();
                InvoiceItemGraph.BringToFront(); 
            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
        }

        private void InsertTable(string FlagType)
        {
            DataTable dt = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            string com = TxtWoNo.Text;
            string Item = TxtMould.Text;
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("InternalWoNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("MouldNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("OperationCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("ItemCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("ItemName", typeof(string)));

            if (c1FlexGridClassic1.Rows.Count > 2)
            {
                for (int i = 2; i < c1FlexGridClassic1.Rows.Count; i++)
                {
                    for (int j = 3; j < c1FlexGridClassic1.Cols.Count; j++)
                    {
                        if (Convert.ToString(c1FlexGridClassic1[i, j]) == "True")
                        {
                            DRow = DtData.NewRow();
                            DRow["InternalWoNo"] = Convert.ToString(com);
                            DRow["MouldNo"] = Convert.ToString(Item);
                            DRow["OperationCode"] = Convert.ToString(c1FlexGridClassic1[0, j]);
                            DRow["ItemCode"] = Convert.ToString(c1FlexGridClassic1[i, 1]) ;
                            DRow["ItemName"] = Convert.ToString(c1FlexGridClassic1[i, 2]);
                            DtData.Rows.Add(DRow);
                            DtAllocate = DtData;
                        }
                    }
                }
            }
            DtAllocate1 = DtData1;
            DtAllocate2 = DtData2;

            DataTable DtData3 = new DataTable();
            DataTable DtAllocate3 = new DataTable();

            DataRow DRow3 = null;
            DtData3.Columns.Add(new DataColumn("InternalWoNo", typeof(string)));
            DtData3.Columns.Add(new DataColumn("FGItemCode", typeof(string)));
            DtData3.Columns.Add(new DataColumn("CategoryCode", typeof(string)));
            DtData3.Columns.Add(new DataColumn("ItemCode", typeof(string)));
            DtData3.Columns.Add(new DataColumn("ItemName", typeof(string)));
            DtData3.Columns.Add(new DataColumn("CustomerPartNo", typeof(string)));
            DtData3.Columns.Add(new DataColumn("MaterialCode", typeof(string)));
            DtData3.Columns.Add(new DataColumn("MaterialName", typeof(string)));
            DtData3.Columns.Add(new DataColumn("MaterialShape", typeof(string)));
            DtData3.Columns.Add(new DataColumn("Standard", typeof(String)));
            DtData3.Columns.Add(new DataColumn("Grade", typeof(String)));
            DtData3.Columns.Add(new DataColumn("QtyinNos", typeof(double)));
            DtData3.Columns.Add(new DataColumn("QtyinWeight", typeof(double)));
            DtData3.Columns.Add(new DataColumn("BLength", typeof(double)));
            DtData3.Columns.Add(new DataColumn("BWidth", typeof(double)));
            DtData3.Columns.Add(new DataColumn("BThickness", typeof(double)));
            DtData3.Columns.Add(new DataColumn("TotalQty", typeof(double)));
            DtData3.Columns.Add(new DataColumn("PurchaseQty", typeof(double)));
            DtData3.Columns.Add(new DataColumn("ActualDimension", typeof(String)));
            DtData3.Columns.Add(new DataColumn("MGrade", typeof(String)));
            DtData3.Columns.Add(new DataColumn("MShearingSize", typeof(String)));


            for (int i = 0; i < FlxToolBOM.Rows.Count - 1; i++)
            {
                DRow3 = DtData3.NewRow();
                DRow3["InternalWoNo"] = Convert.ToString(com);
                DRow3["FGItemCode"] = Convert.ToString(Item);
                DRow3["CategoryCode"] = Convert.ToString(FlxToolBOM[i + 1, 1]);
                DRow3["ItemCode"] = Convert.ToString(FlxToolBOM[i + 1, 2]);
                DRow3["ItemName"] = Convert.ToString(FlxToolBOM[i + 1, 3]);
                DRow3["CustomerPartNo"] = Convert.ToString(FlxToolBOM[i + 1, 4]);
                //DRow3["MaterialCode"] = Convert.ToString(FlxToolBOM[i + 1, 5]);
                //DRow3["MaterialName"] = Convert.ToString(FlxToolBOM[i + 1, 6]);
                //DRow3["MaterialShape"] = Convert.ToString(FlxToolBOM[i + 1, 7]);
                //DRow3["Standard"] = Convert.ToString(FlxToolBOM[i + 1, 8]);
                //DRow3["Grade"] = Convert.ToString(FlxToolBOM[i + 1, 9]);
                //DRow3["QtyinNos"] = Convert.ToDouble(FlxToolBOM[i + 1, 10]);
                //DRow3["QtyinWeight"] = Convert.ToDouble(FlxToolBOM[i + 1, 11]);
                //DRow3["BLength"] = Convert.ToDouble(FlxToolBOM[i + 1, 12]);
                //DRow3["BWidth"] = Convert.ToDouble(FlxToolBOM[i + 1, 13]);
                //DRow3["BThickness"] = Convert.ToDouble(FlxToolBOM[i + 1, 14]);
                //DRow3["TotalQty"] = Convert.ToDouble(FlxToolBOM[i + 1, 15]);
                //DRow3["PurchaseQty"] = Convert.ToDouble(FlxToolBOM[i + 1, 16]);
                //DRow3["ActualDimension"] = Convert.ToString(FlxToolBOM[i + 1, 17]);
                DRow3["MGrade"] = Convert.ToString(FlxToolBOM[i + 1, 18]);
                DRow3["MShearingSize"] = Convert.ToString(FlxToolBOM[i + 1, 21]);

                DtData3.Rows.Add(DRow3);
                DtAllocate3 = DtData3;
            }
            DataTable DtData4 = new DataTable();
            DataTable DtAllocate4 = new DataTable();

            DataRow DRow4 = null;
            DtData4.Columns.Add(new DataColumn("Itemcode", typeof(string)));
            DtData4.Columns.Add(new DataColumn("VendorCode", typeof(string)));
            DtData4.Columns.Add(new DataColumn("VendorName", typeof(string)));


            //for (int i = 0; i < GrdVendor.Rows.Count - 1; i++)
            //{
            //    DRow4 = DtData4.NewRow();
            //    DRow4["Itemcode"] = Convert.ToString(GrdVendor[i + 1, 1]);
            //    DRow4["VendorCode"] = Convert.ToString(GrdVendor[i + 1, 2]);
            //    DRow4["VendorName"] = Convert.ToString(GrdVendor[i + 1, 3]);
            //    DtData4.Rows.Add(DRow4);
            //    DtAllocate4 = DtData4;
            //}
            for (int i = 0; i < FlxToolBOM.Rows.Count - 1; i++)
            {
                if (Convert.ToString(FlxToolBOM[i + 1, 19]) != "")
                {
                    DRow4 = DtData4.NewRow();
                    DRow4["Itemcode"] = Convert.ToString(FlxToolBOM[i + 1, 2]);
                    DRow4["VendorCode"] = Convert.ToString(FlxToolBOM[i + 1, 19]);
                    DRow4["VendorName"] = Convert.ToString(FlxToolBOM[i + 1, 20]);
                    DtData4.Rows.Add(DRow4);
                    DtAllocate4 = DtData4;
                }
            }

            


            DataTable DtData5 = new DataTable();
            DataTable DtAllocate5 = new DataTable();

            DataRow DRow5 = null;
            DtData5.Columns.Add(new DataColumn("Spec", typeof(string)));
            DtData5.Columns.Add(new DataColumn("value", typeof(string)));

            for (int i = 0; i < GrdSpec.Rows.Count - 1; i++)
            {
                DRow5 = DtData5.NewRow();
                DRow5["Spec"] = Convert.ToString(GrdSpec[i + 1, 1]);
                DRow5["value"] = Convert.ToString(GrdSpec[i + 1, 2]);
                DtData5.Rows.Add(DRow5);
                DtAllocate5 = DtData5;
            }

            DataTable DtData6 = new DataTable();
            DataTable DtAllocate6 = new DataTable();

            DataRow DRow6 = null;
            DtData6.Columns.Add(new DataColumn("ShearingSize", typeof(string)));
            DtData6.Columns.Add(new DataColumn("Standard", typeof(string)));
            DtData6.Columns.Add(new DataColumn("Grade", typeof(string)));

            for (int i = 0; i < c1FlexGrid1.Rows.Count - 1; i++)
            {
                DRow6 = DtData6.NewRow();
                DRow6["ShearingSize"] = Convert.ToString(c1FlexGrid1[i + 1, 1]);
                DRow6["Standard"] = Convert.ToString(c1FlexGrid1[i + 1, 2]);
                DRow6["Grade"] = Convert.ToString(c1FlexGrid1[i + 1, 3]);
                DtData6.Rows.Add(DRow6);
                DtAllocate6 = DtData6;
            }

            String Hold1 ="";
            if(ChkHold.Checked==true)
            {
                Hold1="1";
            }
            else
            {
                  Hold1="0";
            }

            dt = BL.AutoDashcreation(TxtLocCode.Text, TxtWoNo.Text, TxtWoDate.Text, TxtCustCode.Text, TxtMould.Text, MdlAuto.StrUserName, SW.SWDateNow(),
                MdlAuto.StrAccYearNew, MdlAuto.SystemIP, FlagType, DtAllocate, DtAllocate1,
                DtAllocate2, DtAllocate3, DtAllocate4, TxtPriority.Text, Hold1, TxtQty.Text, DtAllocate5, BOMType, TxtValue1.Text, TxtValue2.Text, txtValue3.Text, DtAllocate6);
            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("This Entry" + " " + com + " " + "" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
              
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                c1FlexGridClassic1.Rows.Count = 0;
                c1FlexGridClassic1.Cols.Count = 0;
                FlxToolBOM.Rows.Count = 1;
                GrdVendor.Rows.Count = 1;
                c1FlexGrid1.Rows.Count = 1;
                GrdSpec.Rows.Count = 1;
                FlexDwgExcel.Rows.Count = 1;
                DtData.Rows.Clear();
                DtData1.Rows.Clear();
                DtData2.Rows.Clear();
                DtData3.Rows.Clear();
                DtData4.Rows.Clear();
                DtData5.Rows.Clear();
                DtAllocate.Rows.Clear();
                DtAllocate1.Rows.Clear();
                DtAllocate2.Rows.Clear();
                DtAllocate3.Rows.Clear();
                DtAllocate4.Rows.Clear();
                DtAllocate5.Rows.Clear();
                this.Close();
                FrmStorageLocationRpt InvoiceItemGraph = new FrmStorageLocationRpt();
                InvoiceItemGraph.WindowState = FormWindowState.Maximized;
                InvoiceItemGraph.Show();
                InvoiceItemGraph.BringToFront();
            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
        }

        private void tabControl1_SelectedIndexChanged(object sender, EventArgs e)
        {
            FillGrid();
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            FillGrid();
            TxtSLoc.Clear();
            TxtsLocName.Clear();
            TxtSWoNo.Clear();
        }

        private void button1_Click(object sender, EventArgs e)
        {
            GetData();
        }
        public void DisplayHeaderTable(string Wono)
        {
            int CurrentRow = ToolFlowEdit.Row;
            DataTable dt = new DataTable();
            dt = BL.FlowProcessSelected("SelectHDNew", "", Wono, "", "", "");
            if (dt.Rows.Count > 0)
            {
                TxtLocCode.Text = dt.Rows[0]["Location"].ToString();
                TxtLocName.Text = dt.Rows[0]["LocationName"].ToString(); //SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", dt.Rows[0]["Location"].ToString());
                TxtWoNo.Text = dt.Rows[0]["InternalWoNo"].ToString();
                TxtWoDate.Text = (Convert.ToDateTime(dt.Rows[0]["InternalWoDate"]).ToString("dd/MM/yyyy"));

                TxtCustCode.Text = SW.SWGet_Name("CustomerCode", "Tbl_InternalWorkOrder", "InternalWono", dt.Rows[0]["InternalWono"].ToString()); //dt.Rows[0]["CustomerCode"].ToString();
                TxtCustName.Text = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", TxtCustCode.Text);  //dt.Rows[0]["CustomerName"].ToString();
                TxtMould.Text = dt.Rows[0]["InternalItemCode"].ToString();
                txtMouldName.Text = dt.Rows[0]["ItemName"].ToString(); //ItemNameSW.SWGet_Name("ItemName", "Tbl_Itemhd", "ItemCode", dt.Rows[0]["InternalItemCode"].ToString()); //dt.Rows[0]["ItemName"].ToString();
                TxtQty.Text = dt.Rows[0]["Quantity"].ToString();
            }
        }

        public void DisplayHeaderTableEnq(string Wono,String Mould,String JC)
        {
            int CurrentRow = ToolFlowEdit.Row;
            DataTable dt = new DataTable();
            dt = BL.EnquirySelected("SelectHDFP", Mould, Wono, "", "", "");
            if (dt.Rows.Count > 0)
            {
                TxtLocCode.Text = dt.Rows[0]["LocationCode"].ToString();
                TxtLocName.Text = dt.Rows[0]["LocationName"].ToString();
                TxtWoNo.Text = JC;
                TxtWoDate.Text = (Convert.ToDateTime(SW.SWGet_Name("InternalWoDate", "tbl_internalworkorder", "InternalWono", JC)).ToString("dd/MM/yyyy"));
                TxtCustCode.Text = dt.Rows[0]["CustomerCode"].ToString();
                TxtCustName.Text = dt.Rows[0]["CustomerName"].ToString();
                TxtMould.Text = dt.Rows[0]["MouldNo"].ToString();
                txtMouldName.Text = dt.Rows[0]["ItemName"].ToString();
              
            }
        }
        public void DisplayHeaderTableEnqDirect(string Wono, String Mould, String JC)
        {
            int CurrentRow = ToolFlowEdit.Row;
            DataTable dt = new DataTable();
            dt = BL.EnquirySelected("SelectHDFPDirect", Mould, Wono, JC, "", "");
            if (dt.Rows.Count > 0)
            {
                TxtLocCode.Text = dt.Rows[0]["LocationCode"].ToString();
                TxtLocName.Text = dt.Rows[0]["LocationName"].ToString();
                TxtWoNo.Text = JC;
                TxtWoDate.Text = (Convert.ToDateTime(SW.SWGet_Name("InternalWoDate", "tbl_internalworkorder", "InternalWono", JC)).ToString("dd/MM/yyyy"));
                TxtCustCode.Text = dt.Rows[0]["CustomerCode"].ToString();
                TxtCustName.Text = dt.Rows[0]["CustomerName"].ToString();
                TxtMould.Text = dt.Rows[0]["MouldNo"].ToString();
                txtMouldName.Text = dt.Rows[0]["ItemName"].ToString();
            }
        }
        public void DisplayHeaderTableEnqDirectWithoutFlow(string Wono, String Mould, String JC)
        {
            int CurrentRow = ToolFlowEdit.Row;
            DataTable dt = new DataTable();
            dt = BL.EnquirySelected("SelectHDFPDirectWithoutFlow", Mould, Wono, JC, "", "");
            if (dt.Rows.Count > 0)
            {
                TxtLocCode.Text = dt.Rows[0]["LocationCode"].ToString();
                TxtLocName.Text = dt.Rows[0]["LocationName"].ToString();
                TxtWoNo.Text = JC;
                TxtWoDate.Text = (Convert.ToDateTime(SW.SWGet_Name("InternalWoDate", "tbl_internalworkorder", "InternalWono", JC)).ToString("dd/MM/yyyy"));
                TxtCustCode.Text = dt.Rows[0]["CustomerCode"].ToString();
                TxtCustName.Text = dt.Rows[0]["CustomerName"].ToString();
                TxtMould.Text = dt.Rows[0]["MouldNo"].ToString();
                txtMouldName.Text = dt.Rows[0]["ItemName"].ToString();
            }
        }
        private void ToolFlowEdit_MouseClick(object sender, MouseEventArgs e)
        {
            int CurrentRow = ToolFlowEdit.Row;

            if (ToolFlowEdit.MouseRow > 0)
            {
                if (CurrentRow >= 1)
                {
                    if (Convert.ToString(ToolFlowEdit[CurrentRow, 2]) != "")
                    {
                        if (ToolFlowEdit.ColSel == 4)
                        {                           
                           StrAction = "Update";
                           BtnSubmit.Text = "&Update";
                           DisplayHeaderTable(Convert.ToString(ToolFlowEdit[CurrentRow, 2]));
                           DisplayDtTableEdit(Convert.ToString(ToolFlowEdit[CurrentRow, 2]));
                           DisplayDtTableSpecNew(Convert.ToString(ToolFlowEdit[CurrentRow, 2]));
                           DisplayDt2NewTable(Convert.ToString(ToolFlowEdit[CurrentRow, 2]));
                           //DisplayDtTable(Convert.ToString(ToolFlowEdit[CurrentRow, 2]));
                           //Displayinner("", Convert.ToString(ToolFlowEdit[CurrentRow, 2]), "");
                           //DisplayParameters("", Convert.ToString(ToolFlowEdit[CurrentRow, 2]), "");
                           tabControl1.SelectedTab = Add;
                           TxtLocCode.Focus();
                           SW.SWFormButtonStatus(this, "Update");
                           ToolFlowEdit.Col = 1;
                        }
                        else if (ToolFlowEdit.ColSel == 5)
                        {
                          
                            if (MdlAuto.StrDelete == "0")
                            {
                                MessageBox.Show("Delete not allowed", CompanyName);
                                return;
                            }
                            //if (SW.ChkReverseData("This Internal Work Order", "Tbl_MatReqHd", "JobInitiationNo", Convert.ToString(ToolFlowEdit[CurrentRow, 2]), "RequestType", "Descriptive Request", "Tool Material request"))
                            //{
                            //    if (SW.ChkReverseData("This Internal Work Order", "Tbl_ToolPrdEntHd", "InternalWoNo", Convert.ToString(ToolFlowEdit[CurrentRow, 2]), "", "", "Tool Production Entry"))
                            //    {
                                    if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                    {
                                        String StrDeleteErrorResult;
                                        DataTable DeleteDtData = new DataTable();
                                        DeleteDtData = BL.FlowProcessSelected("Delete", "", Convert.ToString(ToolFlowEdit[CurrentRow, 2]), "", "", "");
                                        StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                        ToolFlowEdit.Col = 1;

                                        if (StrDeleteErrorResult == "547")
                                        {
                                            MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                        }
                                        else if (StrDeleteErrorResult == "No Error")
                                        {
                                            MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                            SW.SWCntrlsClear(this);
                                            FillGrid();

                                        }
                                        else
                                        {
                                            MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                                        }
                                    }
                                }
                            }
                            ToolFlowEdit.Col = 1;
                    //    }
                    //}
                }
            }

        }

        private void TxtSLoc_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("FlowLocation");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ToolFlowProcess");
            FrmV.ShowDialog(this);
        }

        private void TxtSLoc_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("FlowLocation");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ToolFlowProcess");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtSLoc_KeyPress(object sender, KeyPressEventArgs e)
        {

            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("FlowLocation");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ToolFlowProcess");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

        private void TxtSLoc_Enter(object sender, EventArgs e)
        {
            label15.Visible = true;
        }

        private void TxtSLoc_Leave(object sender, EventArgs e)
        {
            label15.Visible = false;
        }

        private void TxtSWoNo_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("FlowWoNo");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ToolFlowProcess");
            FrmV.ShowDialog(this);

        }

        private void TxtSWoNo_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("FlowWoNo");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ToolFlowProcess");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtSWoNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("FlowWoNo");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ToolFlowProcess");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

        private void TxtSWoNo_Enter(object sender, EventArgs e)
        {
            label8.Visible = true;
        }

        private void TxtSWoNo_Leave(object sender, EventArgs e)
        {
            label8.Visible = false;
        }

        private void flowgridinner_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (flowgridinner.CurrentCell.ColumnIndex == 1)
                {
                    Callsearch("Character");
                    SWOT_MFG.FrmViewNew FrmV = new FrmViewNew(this, "ToolFlowProcess");
                    FrmV.ShowDialog(this);
                }
                else if (flowgridinner.CurrentCell.ColumnIndex == 8)
                {
                    Callsearch("MethodCheck");
                    SWOT_MFG.FrmViewNew FrmV = new FrmViewNew(this, "ToolFlowProcess");
                    FrmV.ShowDialog(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void flowgridinner_CellLeave(object sender, DataGridViewCellEventArgs e)
        {

        }

        private void flowgridinner_CellEnter(object sender, DataGridViewCellEventArgs e)
        {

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
                        SWOT_MFG.FrmViewNew FrmV = new FrmViewNew(this, "ToolFlowProcess");
                        FrmV.ShowDialog(this);
                    }
                    else if (flowgridinner.CurrentCell.ColumnIndex == 8)
                    {
                        Callsearch("MethodCheck");
                        SWOT_MFG.FrmViewNew FrmV = new FrmViewNew(this, "ToolFlowProcess");
                        FrmV.ShowDialog(this);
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
                    //InnerDataDelF2(DtData2, Convert.ToString(flowgrid.CurrentRow.Cells[0].Value), Convert.ToString(flowgrid.CurrentRow.Cells[7].Value));
                }
                SW.SWRowHeaderNo(flowgridinner);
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

      

        public void DataTable_Read()
        {
            try
            {
                InnerDataDel(DtData2);
                for (int i = 0; i < flowgridinner.RowCount - 1; i++)
                {
                    DRow2 = DtData2.NewRow();
                    DRow2["ItemCode"] = TxtInnerItemCode.Text;
                    DRow2["ItemName"] = txtInnerItemName.Text;
                    DRow2["OpCode"] = txtInnerOperation.Text; 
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

        private void InnerDataDel(DataTable DT1)
        {
            try
            {
                string VntGrnNo;
                VntGrnNo = Convert.ToString(TxtInnerItemCode.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        string OpCode = Convert.ToString(txtInnerOperation.Text); //Convert.ToString(txtInnerOperation.CurrentRow.Cells[0].Value);
                       // string RetItmCode = txtretitmcode.Text;
                        if ((DtData2.Rows[j - 1]["ItemCode"].ToString() == VntGrnNo & DtData2.Rows[j - 1]["OpCode"].ToString() == OpCode))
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

        private void InnerDataDelF2(DataTable DT1, String OperCode, String RetItemCode)
        {
            try
            {
                string VntGrnNo = Convert.ToString(RetItemCode);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData2.Rows[j - 1][0].ToString() == VntGrnNo & (DtData2.Rows[j - 1][1].ToString() == OperCode)))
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
        private void ChkInprocess_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkInprocess.Checked == true)
            {
                Btnparameter.Enabled = true;
            }
            else
            {
                Btnparameter.Enabled = false;
            }
        }

        private void Btnparameter_Click(object sender, EventArgs e)
        {
            TxtInnPartNo.Text = TxtInnerItemCode.Text;
            TxtInnPartName.Text = txtInnerItemName.Text;
            TxtOpCode.Text = txtInnerOperation.Text;
            TxtOpName.Text = TxtInnerOpName.Text;
            InnerPanel.Visible = true;
            InnerPanel.BringToFront();
            if (DtData2.Rows.Count >= 1)
            {
                FillInnerGridInsp(DtData2, "DtData2");
            }
        }
        private void FillInnerGridInsp(DataTable DataTab, String st)
        {
            try
            {
                //if (flowgrid.CurrentRow.Cells[0].Value != String.Empty && flowgrid.CurrentRow.Cells[5].Value != String.Empty)
                //if (!string.IsNullOrEmpty(Convert.ToString(flowgrid.CurrentRow.Cells[0].Value)) || !string.IsNullOrEmpty(Convert.ToString(flowgrid.CurrentRow.Cells[7].Value)))
                //{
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
                            if ((DtData2.Rows[inti]["ItemCode"].ToString() == TxtInnerItemCode.Text & (DtData2.Rows[inti]["OpCode"].ToString() == txtInnerOperation.Text) ))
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
                //}
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void BtnParOK_Click(object sender, EventArgs e)
        {
            DataTable_Read();
            InnerPanel.Visible = false;
            InnerPanel.BringToFront();
        }

        private void BtnParCancel_Click(object sender, EventArgs e)
        {
            InnerPanel.Visible = false;
            InnerPanel.BringToFront();
        }

        private void TxtPriority_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(TxtPriority.Text, e);
        }

        private void GrdVendor_DoubleClick(object sender, EventArgs e)
        {
            if (GrdVendor.ColSel == 2)
            {
                //if (ChkOpenPo.Checked == false)
                {
                    Callsearch("VendorDetailsFP");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ToolFpDash");
                    FrmV.ShowDialog(this);
                }
            }
        }

        private void GrdVendor_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (GrdVendor.ColSel == 2)
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    Callsearch("VendorDetailsFP");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ToolFpDash");
                    FrmV.ShowDialog(this);
                }
            }
        }

        private void GrdVendor_KeyDown(object sender, KeyEventArgs e)
        {
            int selectedRow = GrdVendor.Row;
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                if (GrdVendor.ColSel == 2)
                {
                    //if (ChkOpenPo.Checked == false)
                    {
                        Callsearch("VendorDetailsFP");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ToolFpDash");
                        FrmV.ShowDialog(this);
                    }
                }
            }
        }

        private void FlxToolBOM_AfterEdit(object sender, RowColEventArgs e)
        {

            DataTable DtData31 = new DataTable();
            DataTable DtAllocate31 = new DataTable();
            DataRow DRow31 = null;
            String S = BOMType;
            DtData31.Columns.Add(new DataColumn("ItemCode", typeof(string)));
            DtData31.Columns.Add(new DataColumn("Category", typeof(string)));

            for (int i = 0; i < FlxToolBOM.Rows.Count - 1; i++)
            {
               
                //if (Convert.ToString(FlxToolBOM[i + 1, 1]) == "BoughtOut")
                //{
                    DRow31 = DtData31.NewRow();
                    DRow31["ItemCode"] = Convert.ToString(FlxToolBOM[i + 1, 2]);
                    DRow31["Category"] = Convert.ToString(FlxToolBOM[i + 1, 1]);
                    DtData31.Rows.Add(DRow31);
                    DtAllocate31 = DtData31;
               // }
               
            }
            DataTable DtData41 = new DataTable();
            DataTable DtAllocate41 = new DataTable();

            DataRow DRow41 = null;
            DtData41.Columns.Add(new DataColumn("Itemcode", typeof(string)));
            DtData41.Columns.Add(new DataColumn("VendorCode", typeof(string)));
            DtData41.Columns.Add(new DataColumn("VendorName", typeof(string)));


            for (int i = 0; i < GrdVendor.Rows.Count - 1; i++)
            {
                DRow41 = DtData41.NewRow();
                DRow41["Itemcode"] = Convert.ToString(GrdVendor[i + 1, 1]);
                DRow41["VendorCode"] = Convert.ToString(GrdVendor[i + 1, 2]);
                DRow41["VendorName"] = Convert.ToString(GrdVendor[i + 1, 3]);
                DtData41.Rows.Add(DRow41);
                DtAllocate41 = DtData41;
            }

             DataTable Dt2 = new DataTable();
             Dt2 = BL.SelectBO("BomFill", DtAllocate31, DtAllocate41, TxtEnq.Text, TxtMould.Text,"");
                if (Dt2.Rows.Count > 0)
                {
                    GrdVendor.Rows.Count = 1;

                    for (int i = 0; i < Dt2.Rows.Count; i++)
                        {
                            GrdVendor.Rows.Add();
                            GrdVendor[i + 1, 1] = Dt2.Rows[i]["Itemcode"].ToString();
                            GrdVendor[i + 1, 2] = Dt2.Rows[i]["VendorCode"].ToString();
                            GrdVendor[i + 1, 3] = Dt2.Rows[i]["VendorName"].ToString();
                        }


                        SW.SWRowHeaderNocomp(GrdVendor);
                    
                }
                if (BOMType == "Direct")
                {
                    DisplayDtBomFillNew(DtAllocate31, DtAllocate41);
                }
                if (BOMType == "Without Flow Process")
                {
                    DisplayDtBomFillWithoutFlow(DtAllocate31, DtAllocate41);
                }
                else
                {
                    DisplayDtBomFill(DtAllocate31, DtAllocate41);

                }
            String GrdITem="",GrdCategory="";
            String SItem="",SCategory="";
                for (int i = 0; i < FlxToolBOM.Rows.Count - 1; i++)
                {                   
                    GrdITem = Convert.ToString(FlxToolBOM[i + 1, 2]);
                    GrdCategory = Convert.ToString(FlxToolBOM[i + 1, 1]);

                    SCategory = SW.SWGet_NameTwo("CategoryCode", "T001_ToolBomDT", "ItemCode", GrdITem, "InternalWoNo", TxtWoNo.Text);

                    if (SCategory == "Manfacturing")
                    {
                        if (GrdCategory != SCategory)
                        {
                            DataTable dt = new DataTable();
                            dt = BL.FlowProcessSelected("ProductionCompleted", GrdITem, TxtWoNo.Text, "", "", "");
                            if (dt.Rows.Count > 0)
                            {
                                FlxToolBOM[i + 1, 1] = SCategory;
                                MessageBox.Show("Production already Done... For this Item  " + GrdITem + " ");                                
                                return;
                            }
                        }
                    }
                    if (SCategory == "Subcontractor")
                    {
                        if (GrdCategory != SCategory)
                        {
                            DataTable dt = new DataTable();
                            dt = BL.FlowProcessSelected("ScDcCompleted", GrdITem, TxtWoNo.Text, "", "", "");
                            if (dt.Rows.Count > 0)
                            {
                                FlxToolBOM[i + 1, 1] = SCategory;
                                MessageBox.Show("Subcntrator DC already Done... For this Item  " + GrdITem + " ");
                                return;
                            }
                        }
                    }

                    if (SCategory == "BoughtOut")
                    {
                        if (GrdCategory != SCategory)
                        {
                            DataTable dt = new DataTable();
                            dt = BL.FlowProcessSelected("POCompleted", GrdITem, TxtWoNo.Text, "", "", "");
                            if (dt.Rows.Count > 0)
                            {
                                FlxToolBOM[i + 1, 1] = SCategory;
                                MessageBox.Show("Supplier Purchase order already Done... For this Item  " + GrdITem + " ");
                                return;
                            }
                        }
                    }
                }



        }
        public void DisplayDtBomFillNew(DataTable D1, DataTable D2)
        {
            DataTable dt = new DataTable();
            dt = BL.SelectBO("FlowProcessEditNew", D1, D2, TxtEnq.Text, TxtMould.Text,TxtWoNo.Text);
            DataTable dtEop = new DataTable();
            dtEop = BL.SelectBO("FlowProcessEditopNew", D1, D2, TxtEnq.Text, TxtMould.Text, TxtWoNo.Text);
            DataTable dtEop1 = new DataTable();
            dtEop1 = BL.SelectBO("FlowProcessoperationNew", D1, D2, TxtEnq.Text, TxtMould.Text, TxtWoNo.Text);
            if (dtEop.Rows.Count > 0)
            {
                c1FlexGridClassic1.AllowMerging = AllowMergingEnum.FixedOnly;
                c1FlexGridClassic1.Rows.Count = 2;
                c1FlexGridClassic1.Rows.Fixed = 2;
                c1FlexGridClassic1.Cols.Count = 3;
                c1FlexGridClassic1.Cols.Fixed = 3;
                c1FlexGridClassic1[0, 0] = "SL.No";
                c1FlexGridClassic1[0, 1] = "Operation Code";
                c1FlexGridClassic1[0, 2] = "Operation Name";
                c1FlexGridClassic1[1, 0] = "SL.No";
                c1FlexGridClassic1[1, 1] = "Operation Code";
                c1FlexGridClassic1[1, 2] = "Operation Name";

                for (int i = 0; i < dtEop1.Rows.Count; i++)
                {
                    c1FlexGridClassic1.Cols.Count += 1;
                    c1FlexGridClassic1[0, c1FlexGridClassic1.Cols.Count - 1] = dtEop1.Rows[i]["OperationCode"].ToString(); //dt.Rows[i]["ItemCode"].ToString();
                    c1FlexGridClassic1[1, c1FlexGridClassic1.Cols.Count - 1] = dtEop1.Rows[i]["OperationName"].ToString(); //dt.Rows[i]["ItemName"].ToString();
                    c1FlexGridClassic1.Cols[c1FlexGridClassic1.Cols.Count - 1].DataType = typeof(Boolean);
                }
                for (int k1 = 0; k1 < dt.Rows.Count; k1++)
                {
                    c1FlexGridClassic1.Rows.Count += 1;
                    c1FlexGridClassic1[c1FlexGridClassic1.Rows.Count - 1, 0] = k1 + 1;
                    c1FlexGridClassic1[c1FlexGridClassic1.Rows.Count - 1, 1] = dt.Rows[k1]["ItemCode"].ToString();  //dtEop1.Rows[k1]["OperationCode"].ToString();
                    c1FlexGridClassic1[c1FlexGridClassic1.Rows.Count - 1, 2] = dt.Rows[k1]["ItemName"].ToString(); // dtEop1.Rows[k1]["OperationName"].ToString();
                    if (dtEop.Rows.Count > 0)
                    {

                        //for (int k = 0; k < dtEop.Rows.Count; k++)
                        //{

                        for (int j = 3; j < c1FlexGridClassic1.Cols.Count; j++)
                        {
                            var Results = from Row in dtEop.AsEnumerable()
                                          where Row.Field<string>("OperationCode") == Convert.ToString(c1FlexGridClassic1[0, j]) &&
                                          Row.Field<string>("ItemCode") == Convert.ToString(dt.Rows[k1]["ItemCode"].ToString())
                                          select Row;
                            DataTable Found1 = new DataTable();
                            if (Results.Any())
                            {
                                Found1 = Results.CopyToDataTable();
                            }
                            if (Found1.Rows.Count > 0)
                            {
                                c1FlexGridClassic1[c1FlexGridClassic1.Rows.Count - 1, j] = true;
                            }

                        }
                        //}
                    }
                }




                //for (int j = 0; j < dt.Tables[1].Rows.Count; j++)
                //{
                //    c1FlexGridClassic1.Rows.Count += 1;
                //    c1FlexGridClassic1[c1FlexGridClassic1.Rows.Count - 1, 0] = dt.Tables[1].Rows[j]["SlNo"].ToString();
                //    c1FlexGridClassic1[c1FlexGridClassic1.Rows.Count - 1, 1] = dt.Tables[1].Rows[j]["OperationCode"].ToString();
                //    c1FlexGridClassic1[c1FlexGridClassic1.Rows.Count - 1, 2] = dt.Tables[1].Rows[j]["OperationName"].ToString();
                //    if (j == 0)
                //    {

                //        for (int i = 0; i < dt.Tables[0].Rows.Count; i++)
                //        {
                //            c1FlexGridClassic1.Cols.Count += 1;
                //            c1FlexGridClassic1[0, c1FlexGridClassic1.Cols.Count - 1] = dt.Tables[0].Rows[i]["ItemCode"].ToString();
                //            c1FlexGridClassic1[1, c1FlexGridClassic1.Cols.Count - 1] = dt.Tables[0].Rows[i]["ItemName"].ToString();
                //            c1FlexGridClassic1.Cols[c1FlexGridClassic1.Cols.Count - 1].DataType = typeof(Boolean);
                //            //c1FlexGridClassic1[c1FlexGridClassic1.Rows.Count-1,c1FlexGridClassic1.Cols.Count-1] = true;
                //        }
                //    }
                //}
                //for (int m = 0; m < c1FlexGridClassic1.Rows.Count - 2; m++)
                //{
                //    for (int n = 1; n < c1FlexGridClassic1.Cols.Count - 2; n++)
                //    {

                //        var Results = from Row in dt.Tables[2].AsEnumerable()
                //                      where Row.Field<string>("ItemCode") == Convert.ToString(c1FlexGridClassic1[0, n + 2]) &&
                //                      Row.Field<string>("OperationCode") == Convert.ToString(c1FlexGridClassic1[m + 2, 1])
                //                      select Row;
                //        DataTable Found1 = new DataTable();
                //        if (Results.Any())
                //        {
                //            Found1 = Results.CopyToDataTable();
                //        }
                //        if (Found1.Rows.Count > 0)
                //        {
                //            c1FlexGridClassic1[m + 2, n + 2] = true;
                //        }
                //    }
                //}
                c1FlexGridClassic1.AllowMerging = AllowMergingEnum.FixedOnly;
                c1FlexGridClassic1.AllowMerging = AllowMergingEnum.Free;
                c1FlexGridClassic1.Rows[0].AllowMerging = true;
                c1FlexGridClassic1.Rows[1].AllowMerging = true;
                c1FlexGridClassic1.Cols[0].AllowMerging = true;
                c1FlexGridClassic1.Cols[1].AllowMerging = true;
                c1FlexGridClassic1.Cols[2].AllowMerging = true;
                c1FlexGridClassic1.Rows[0].TextAlign = TextAlignEnum.CenterCenter;


            }


        }
        public void DisplayDtBomFillWithoutFlow(DataTable D1, DataTable D2)
        {

            DataTable dt = new DataTable();
            dt = BL.SelectBO("FlowProcessEditWithoutFlow", D1, D2, TxtEnq.Text, TxtMould.Text,TxtWoNo.Text);
            DataTable dtop = new DataTable();
            dtop = BL.SelectBO("FlowProcessEditopWithoutFlow", D1, D2, TxtEnq.Text, TxtMould.Text,TxtWoNo.Text);
            if (dtop.Rows.Count > 0)
            {
                c1FlexGridClassic1.AllowMerging = AllowMergingEnum.FixedOnly;
                c1FlexGridClassic1.Rows.Count = 2;
                c1FlexGridClassic1.Rows.Fixed = 2;
                c1FlexGridClassic1.Cols.Count = 3;
                c1FlexGridClassic1.Cols.Fixed = 3;
                c1FlexGridClassic1[0, 0] = "SL.No";
                c1FlexGridClassic1[0, 1] = "Item Code";
                c1FlexGridClassic1[0, 2] = "Item Name";
                c1FlexGridClassic1[1, 0] = "SL.No";
                c1FlexGridClassic1[1, 1] = "Item Code";
                c1FlexGridClassic1[1, 2] = "Item Name";
                for (int j = 0; j < dt.Rows.Count; j++)
                {
                    c1FlexGridClassic1.Rows.Count += 1;
                    c1FlexGridClassic1[c1FlexGridClassic1.Rows.Count - 1, 0] = dt.Rows[j]["SlNo"].ToString();
                    c1FlexGridClassic1[c1FlexGridClassic1.Rows.Count - 1, 1] = dt.Rows[j]["ItemCode"].ToString();
                    c1FlexGridClassic1[c1FlexGridClassic1.Rows.Count - 1, 2] = dt.Rows[j]["ItemName"].ToString();
                    if (j == 0)
                    {

                        for (int i = 0; i < dtop.Rows.Count; i++)
                        {
                            c1FlexGridClassic1.Cols.Count += 1;
                            c1FlexGridClassic1[0, c1FlexGridClassic1.Cols.Count - 1] = dtop.Rows[i]["OperationCode"].ToString();
                            c1FlexGridClassic1[1, c1FlexGridClassic1.Cols.Count - 1] = dtop.Rows[i]["OperationName"].ToString();
                            c1FlexGridClassic1.Cols[c1FlexGridClassic1.Cols.Count - 1].DataType = typeof(Boolean);

                        }
                    }
                }



            }
            c1FlexGridClassic1.AllowMerging = AllowMergingEnum.FixedOnly;
            c1FlexGridClassic1.AllowMerging = AllowMergingEnum.Free;
            c1FlexGridClassic1.Rows[0].AllowMerging = true;
            c1FlexGridClassic1.Rows[1].AllowMerging = true;
            c1FlexGridClassic1.Cols[0].AllowMerging = true;
            c1FlexGridClassic1.Cols[1].AllowMerging = true;
            c1FlexGridClassic1.Cols[2].AllowMerging = true;
            c1FlexGridClassic1.Rows[0].TextAlign = TextAlignEnum.CenterCenter;

        




            //DataTable dt = new DataTable();
            //dt = BL.SelectBO("FlowProcessEditWithoutFlow", D1, D2, TxtEnq.Text, TxtMould.Text);
            //DataTable dtEop = new DataTable();
            //dtEop = BL.SelectBO("FlowProcessEditop", D1, D2, TxtEnq.Text, TxtMould.Text);
            //DataTable dtEop1 = new DataTable();
            //dtEop1 = BL.SelectBO("FlowProcessoperation", D1, D2, TxtEnq.Text, TxtMould.Text);
            //if (dtEop.Rows.Count > 0)
            //{
            //    c1FlexGridClassic1.AllowMerging = AllowMergingEnum.FixedOnly;
            //    c1FlexGridClassic1.Rows.Count = 2;
            //    c1FlexGridClassic1.Rows.Fixed = 2;
            //    c1FlexGridClassic1.Cols.Count = 3;
            //    c1FlexGridClassic1.Cols.Fixed = 3;
            //    c1FlexGridClassic1[0, 0] = "SL.No";
            //    c1FlexGridClassic1[0, 1] = "Operation Code";
            //    c1FlexGridClassic1[0, 2] = "Operation Name";
            //    c1FlexGridClassic1[1, 0] = "SL.No";
            //    c1FlexGridClassic1[1, 1] = "Operation Code";
            //    c1FlexGridClassic1[1, 2] = "Operation Name";

            //    for (int i = 0; i < dtEop1.Rows.Count; i++)
            //    {
            //        c1FlexGridClassic1.Cols.Count += 1;
            //        c1FlexGridClassic1[0, c1FlexGridClassic1.Cols.Count - 1] = dtEop1.Rows[i]["OperationCode"].ToString(); //dt.Rows[i]["ItemCode"].ToString();
            //        c1FlexGridClassic1[1, c1FlexGridClassic1.Cols.Count - 1] = dtEop1.Rows[i]["OperationName"].ToString(); //dt.Rows[i]["ItemName"].ToString();
            //        c1FlexGridClassic1.Cols[c1FlexGridClassic1.Cols.Count - 1].DataType = typeof(Boolean);
            //    }
            //    for (int k1 = 0; k1 < dt.Rows.Count; k1++)
            //    {
            //        c1FlexGridClassic1.Rows.Count += 1;
            //        c1FlexGridClassic1[c1FlexGridClassic1.Rows.Count - 1, 0] = k1 + 1;
            //        c1FlexGridClassic1[c1FlexGridClassic1.Rows.Count - 1, 1] = dt.Rows[k1]["ItemCode"].ToString();  //dtEop1.Rows[k1]["OperationCode"].ToString();
            //        c1FlexGridClassic1[c1FlexGridClassic1.Rows.Count - 1, 2] = dt.Rows[k1]["ItemName"].ToString(); // dtEop1.Rows[k1]["OperationName"].ToString();
            //        if (dtEop.Rows.Count > 0)
            //        {

            //            //for (int k = 0; k < dtEop.Rows.Count; k++)
            //            //{

            //            for (int j = 3; j < c1FlexGridClassic1.Cols.Count; j++)
            //            {
            //                var Results = from Row in dtEop.AsEnumerable()
            //                              where Row.Field<string>("OperationCode") == Convert.ToString(c1FlexGridClassic1[0, j]) &&
            //                              Row.Field<string>("ItemCode") == Convert.ToString(dt.Rows[k1]["ItemCode"].ToString())
            //                              select Row;
            //                DataTable Found1 = new DataTable();
            //                if (Results.Any())
            //                {
            //                    Found1 = Results.CopyToDataTable();
            //                }
            //                if (Found1.Rows.Count > 0)
            //                {
            //                    c1FlexGridClassic1[c1FlexGridClassic1.Rows.Count - 1, j] = true;
            //                }

            //            }
            //            //}
            //        }
            //    }




            //    //for (int j = 0; j < dt.Tables[1].Rows.Count; j++)
            //    //{
            //    //    c1FlexGridClassic1.Rows.Count += 1;
            //    //    c1FlexGridClassic1[c1FlexGridClassic1.Rows.Count - 1, 0] = dt.Tables[1].Rows[j]["SlNo"].ToString();
            //    //    c1FlexGridClassic1[c1FlexGridClassic1.Rows.Count - 1, 1] = dt.Tables[1].Rows[j]["OperationCode"].ToString();
            //    //    c1FlexGridClassic1[c1FlexGridClassic1.Rows.Count - 1, 2] = dt.Tables[1].Rows[j]["OperationName"].ToString();
            //    //    if (j == 0)
            //    //    {

            //    //        for (int i = 0; i < dt.Tables[0].Rows.Count; i++)
            //    //        {
            //    //            c1FlexGridClassic1.Cols.Count += 1;
            //    //            c1FlexGridClassic1[0, c1FlexGridClassic1.Cols.Count - 1] = dt.Tables[0].Rows[i]["ItemCode"].ToString();
            //    //            c1FlexGridClassic1[1, c1FlexGridClassic1.Cols.Count - 1] = dt.Tables[0].Rows[i]["ItemName"].ToString();
            //    //            c1FlexGridClassic1.Cols[c1FlexGridClassic1.Cols.Count - 1].DataType = typeof(Boolean);
            //    //            //c1FlexGridClassic1[c1FlexGridClassic1.Rows.Count-1,c1FlexGridClassic1.Cols.Count-1] = true;
            //    //        }
            //    //    }
            //    //}
            //    //for (int m = 0; m < c1FlexGridClassic1.Rows.Count - 2; m++)
            //    //{
            //    //    for (int n = 1; n < c1FlexGridClassic1.Cols.Count - 2; n++)
            //    //    {

            //    //        var Results = from Row in dt.Tables[2].AsEnumerable()
            //    //                      where Row.Field<string>("ItemCode") == Convert.ToString(c1FlexGridClassic1[0, n + 2]) &&
            //    //                      Row.Field<string>("OperationCode") == Convert.ToString(c1FlexGridClassic1[m + 2, 1])
            //    //                      select Row;
            //    //        DataTable Found1 = new DataTable();
            //    //        if (Results.Any())
            //    //        {
            //    //            Found1 = Results.CopyToDataTable();
            //    //        }
            //    //        if (Found1.Rows.Count > 0)
            //    //        {
            //    //            c1FlexGridClassic1[m + 2, n + 2] = true;
            //    //        }
            //    //    }
            //    //}
            //    c1FlexGridClassic1.AllowMerging = AllowMergingEnum.FixedOnly;
            //    c1FlexGridClassic1.AllowMerging = AllowMergingEnum.Free;
            //    c1FlexGridClassic1.Rows[0].AllowMerging = true;
            //    c1FlexGridClassic1.Rows[1].AllowMerging = true;
            //    c1FlexGridClassic1.Cols[0].AllowMerging = true;
            //    c1FlexGridClassic1.Cols[1].AllowMerging = true;
            //    c1FlexGridClassic1.Cols[2].AllowMerging = true;
            //    c1FlexGridClassic1.Rows[0].TextAlign = TextAlignEnum.CenterCenter;


            //}


        }
        public void DisplayDtBomFill(DataTable D1,DataTable D2)
        {
            DataTable dt = new DataTable();
            dt = BL.SelectBO("FlowProcessEdit", D1, D2, TxtEnq.Text, TxtMould.Text,TxtWoNo.Text);
            DataTable dtEop = new DataTable();
            dtEop = BL.SelectBO("FlowProcessEditop", D1, D2, TxtEnq.Text, TxtMould.Text, TxtWoNo.Text); ;
            DataTable dtEop1 = new DataTable();
            dtEop1 = BL.SelectBO("FlowProcessoperation", D1, D2, TxtEnq.Text, TxtMould.Text, TxtWoNo.Text);
            if (dtEop.Rows.Count > 0)
            {
                c1FlexGridClassic1.AllowMerging = AllowMergingEnum.FixedOnly;
                c1FlexGridClassic1.Rows.Count = 2;
                c1FlexGridClassic1.Rows.Fixed = 2;
                c1FlexGridClassic1.Cols.Count = 3;
                c1FlexGridClassic1.Cols.Fixed = 3;
                c1FlexGridClassic1[0, 0] = "SL.No";
                c1FlexGridClassic1[0, 1] = "Operation Code";
                c1FlexGridClassic1[0, 2] = "Operation Name";
                c1FlexGridClassic1[1, 0] = "SL.No";
                c1FlexGridClassic1[1, 1] = "Operation Code";
                c1FlexGridClassic1[1, 2] = "Operation Name";

                for (int i = 0; i < dtEop1.Rows.Count; i++)
                {
                    c1FlexGridClassic1.Cols.Count += 1;
                    c1FlexGridClassic1[0, c1FlexGridClassic1.Cols.Count - 1] = dtEop1.Rows[i]["OperationCode"].ToString(); //dt.Rows[i]["ItemCode"].ToString();
                    c1FlexGridClassic1[1, c1FlexGridClassic1.Cols.Count - 1] = dtEop1.Rows[i]["OperationName"].ToString(); //dt.Rows[i]["ItemName"].ToString();
                    c1FlexGridClassic1.Cols[c1FlexGridClassic1.Cols.Count - 1].DataType = typeof(Boolean);
                }
                for (int k1 = 0; k1 < dt.Rows.Count; k1++)
                {
                    c1FlexGridClassic1.Rows.Count += 1;
                    c1FlexGridClassic1[c1FlexGridClassic1.Rows.Count - 1, 0] = k1 + 1;
                    c1FlexGridClassic1[c1FlexGridClassic1.Rows.Count - 1, 1] = dt.Rows[k1]["ItemCode"].ToString();  //dtEop1.Rows[k1]["OperationCode"].ToString();
                    c1FlexGridClassic1[c1FlexGridClassic1.Rows.Count - 1, 2] = dt.Rows[k1]["ItemName"].ToString(); // dtEop1.Rows[k1]["OperationName"].ToString();
                    if (dtEop.Rows.Count > 0)
                    {

                        //for (int k = 0; k < dtEop.Rows.Count; k++)
                        //{

                        for (int j = 3; j < c1FlexGridClassic1.Cols.Count; j++)
                        {
                            var Results = from Row in dtEop.AsEnumerable()
                                          where Row.Field<string>("OperationCode") == Convert.ToString(c1FlexGridClassic1[0, j]) &&
                                          Row.Field<string>("ItemCode") == Convert.ToString(dt.Rows[k1]["ItemCode"].ToString())
                                          select Row;
                            DataTable Found1 = new DataTable();
                            if (Results.Any())
                            {
                                Found1 = Results.CopyToDataTable();
                            }
                            if (Found1.Rows.Count > 0)
                            {
                                c1FlexGridClassic1[c1FlexGridClassic1.Rows.Count - 1, j] = true;
                            }

                        }
                        //}
                    }
                }




                //for (int j = 0; j < dt.Tables[1].Rows.Count; j++)
                //{
                //    c1FlexGridClassic1.Rows.Count += 1;
                //    c1FlexGridClassic1[c1FlexGridClassic1.Rows.Count - 1, 0] = dt.Tables[1].Rows[j]["SlNo"].ToString();
                //    c1FlexGridClassic1[c1FlexGridClassic1.Rows.Count - 1, 1] = dt.Tables[1].Rows[j]["OperationCode"].ToString();
                //    c1FlexGridClassic1[c1FlexGridClassic1.Rows.Count - 1, 2] = dt.Tables[1].Rows[j]["OperationName"].ToString();
                //    if (j == 0)
                //    {

                //        for (int i = 0; i < dt.Tables[0].Rows.Count; i++)
                //        {
                //            c1FlexGridClassic1.Cols.Count += 1;
                //            c1FlexGridClassic1[0, c1FlexGridClassic1.Cols.Count - 1] = dt.Tables[0].Rows[i]["ItemCode"].ToString();
                //            c1FlexGridClassic1[1, c1FlexGridClassic1.Cols.Count - 1] = dt.Tables[0].Rows[i]["ItemName"].ToString();
                //            c1FlexGridClassic1.Cols[c1FlexGridClassic1.Cols.Count - 1].DataType = typeof(Boolean);
                //            //c1FlexGridClassic1[c1FlexGridClassic1.Rows.Count-1,c1FlexGridClassic1.Cols.Count-1] = true;
                //        }
                //    }
                //}
                //for (int m = 0; m < c1FlexGridClassic1.Rows.Count - 2; m++)
                //{
                //    for (int n = 1; n < c1FlexGridClassic1.Cols.Count - 2; n++)
                //    {

                //        var Results = from Row in dt.Tables[2].AsEnumerable()
                //                      where Row.Field<string>("ItemCode") == Convert.ToString(c1FlexGridClassic1[0, n + 2]) &&
                //                      Row.Field<string>("OperationCode") == Convert.ToString(c1FlexGridClassic1[m + 2, 1])
                //                      select Row;
                //        DataTable Found1 = new DataTable();
                //        if (Results.Any())
                //        {
                //            Found1 = Results.CopyToDataTable();
                //        }
                //        if (Found1.Rows.Count > 0)
                //        {
                //            c1FlexGridClassic1[m + 2, n + 2] = true;
                //        }
                //    }
                //}
                c1FlexGridClassic1.AllowMerging = AllowMergingEnum.FixedOnly;
                c1FlexGridClassic1.AllowMerging = AllowMergingEnum.Free;
                c1FlexGridClassic1.Rows[0].AllowMerging = true;
                c1FlexGridClassic1.Rows[1].AllowMerging = true;
                c1FlexGridClassic1.Cols[0].AllowMerging = true;
                c1FlexGridClassic1.Cols[1].AllowMerging = true;
                c1FlexGridClassic1.Cols[2].AllowMerging = true;
                c1FlexGridClassic1.Rows[0].TextAlign = TextAlignEnum.CenterCenter;


            }


        }
        public void innerEnq(DataTable D1, DataTable D2)
        {
            try
            {
                DataTable dtinner = new DataTable();
                dtinner = BL.SelectBO("FlowProcessEdit", D1, D2, TxtEnq.Text, TxtMould.Text, TxtWoNo.Text); ; 
                //EnquirySelected("SelectinnerFP", "", EntryNo, ScrapCode, "", "");
                DtData1 = dtinner;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void DisplayParametersEnq(DataTable D1, DataTable D2)
        {
            try
            {
                DtData2 = new DataTable();
                DtData2 = BL.SelectBO("FlowProcessEdit", D1, D2, TxtEnq.Text, TxtMould.Text, TxtWoNo.Text); ; 
                //BL.EnquirySelected("SelectParameterFP", "", Wono, PartNo, "", "");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtOpNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(TxtOpNo.Text, e);
        }

        private void TxtOpNo_Leave(object sender, EventArgs e)
        {
            if (TxtOpNo.Text == "1")
            {
                ChkFirstoperation.Checked = true;
            }
            else
            {
                ChkFirstoperation.Checked = false;
            }
        }

        private void TxtOpNo_Enter(object sender, EventArgs e)
        {
            if (TxtOpNo.Text == "1")
            {
                ChkFirstoperation.Checked = true;
            }
            else
            {
                ChkFirstoperation.Checked = false;
            }
        }

        private void c1FlexGrid1_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F2)
            {
                if (c1FlexGrid1.Rows.Count > 1)
                {
                    SW.C1RowDelete(c1FlexGrid1);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(c1FlexGrid1);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(c1FlexGrid1, c1FlexGrid1.Cols.Count, 13);
            }
        }

        private void FlexDwgExcel_Click(object sender, EventArgs e)
        {
            int selectedRow = FlexDwgExcel.Row;
            if (FlexDwgExcel.ColSel == 7)
            {
                if (Convert.ToString(FlexDwgExcel[selectedRow, 8]) != "")
                {
                    DataSet DS = new DataSet();
                    DS = BL.Salessettingscreen("Selecthd", "");
                    int row = DS.Tables[0].Rows.Count;
                    if (row > 0)
                    {
                        if (Convert.ToString(DS.Tables[0].Rows[0]["AttchDoc"]) == "1")
                        {
                            if (Convert.ToString(FlexDwgExcel[selectedRow, 8]) != "")
                            {
                                string PAth = Convert.ToString(FlexDwgExcel[selectedRow, 8]);
                                string targetURL = "http:" + PAth;
                                System.Diagnostics.Process.Start(targetURL);
                                //System.Diagnostics.Process.Start(Convert.ToString(GrdFeasibilityRev.CurrentRow.Cells[4].Value));
                            }
                        }
                        else
                        {
                            System.Diagnostics.Process.Start(Convert.ToString(FlexDwgExcel[selectedRow, 8]));
                        }
                    }
                    else
                    {
                        System.Diagnostics.Process.Start(Convert.ToString(FlexDwgExcel[selectedRow, 8]));
                    }

                }
            }
        }

        private void btnatch_Click(object sender, EventArgs e)
        {
            TxtInnPartCode.Text = TxtMould.Text;
            PalExcel.Visible = true;
            FlexDwgExcel.Visible = true;
            PalExcel.BringToFront();
            FlexDwgExcel.BringToFront();
            FlexDwgExcel.Rows.Count = 1;
            DataTable DtAttch = new DataTable();
            DtAttch = BL.ToolBomSelect("SelectEnquiryAttachement", TxtMould.Text, TxtWoNo.Text, "", "", "");
            if (DtAttch.Rows.Count > 0)
            {
                for (int i = 0; i < DtAttch.Rows.Count; i++)
                {

                    FlexDwgExcel.Rows.Count += 1;
                    FlexDwgExcel[FlexDwgExcel.Rows.Count - 1, 1] = Convert.ToString(DtAttch.Rows[i]["DrawingNo"]);
                    FlexDwgExcel[FlexDwgExcel.Rows.Count - 1, 8] = Convert.ToString(DtAttch.Rows[i]["Path"]);
                    FlexDwgExcel[FlexDwgExcel.Rows.Count - 1, 2] = Convert.ToString(DtAttch.Rows[i]["DrawingRevisionNo"]);
                    if (Convert.ToString(DtAttch.Rows[i]["CreatedDate"]) != "")
                    {
                        FlexDwgExcel[FlexDwgExcel.Rows.Count - 1, 3] = Convert.ToDateTime(DtAttch.Rows[i]["CreatedDate"]).ToString("dd/MM/yyyy");
                    }
                    else
                    {
                        FlexDwgExcel[FlexDwgExcel.Rows.Count - 1, 3] = "";
                    }
                    FlexDwgExcel[FlexDwgExcel.Rows.Count - 1, 4] = Convert.ToString(DtAttch.Rows[i]["DrawingOwner"]);
                    FlexDwgExcel[FlexDwgExcel.Rows.Count - 1, 5] = Convert.ToString(DtAttch.Rows[i]["DrawingBy"]);
                    i += 1;

                }
            }
        }

        private void button3_Click(object sender, EventArgs e)
        {
            PalExcel.Visible = false;
            PalExcel.SendToBack();
               
        }

        private void FlxToolBOM_DoubleClick(object sender, EventArgs e)
        {
            int SelectedRow = FlxToolBOM.Row;
            if (FlxToolBOM.ColSel == 18)
            {
                //if (ChkOpenPo.Checked == false)
                {
                    Callsearch("Grade");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ToolFpDash");
                    FrmV.ShowDialog(this);
                }
            }
            if (FlxToolBOM.ColSel == 19)
            {//BoughtOut
                if (Convert.ToString(FlxToolBOM[SelectedRow, 1]) == "BoughtOut")
                {
                    Callsearch("VendorDetailsFP");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ToolFpDash");
                    FrmV.ShowDialog(this);
                }
                else if (Convert.ToString(FlxToolBOM[SelectedRow, 1]) == "SubContractor")
                {
                    Callsearch("VendorDetailsSC");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ToolFpDash");
                    FrmV.ShowDialog(this);
                }
            }
        }

        private void FlxToolBOM_KeyDown(object sender, KeyEventArgs e)
        {
            int SelectedRow = FlxToolBOM.Row;
           
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                if (FlxToolBOM.ColSel == 18)
                {
                    //if (ChkOpenPo.Checked == false)
                    {
                        Callsearch("Grade");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ToolFpDash");
                        FrmV.ShowDialog(this);
                    }
                }
            }

            if ((int)e.KeyCode == keyCode)
            {
                if (FlxToolBOM.ColSel == 19)
                {
                    if (Convert.ToString(FlxToolBOM[SelectedRow, 1]) == "BoughtOut")
                    {
                        Callsearch("VendorDetailsFP");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ToolFpDash");
                        FrmV.ShowDialog(this);
                    }
                    else if (Convert.ToString(FlxToolBOM[SelectedRow, 1]) == "SubContractor")
                    {
                        Callsearch("VendorDetailsSC");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ToolFpDash");
                        FrmV.ShowDialog(this);
                    }
                }
            }
        }

        private void FlxToolBOM_KeyPress(object sender, KeyPressEventArgs e)
        {
            int SelectedRow = FlxToolBOM.Row;
            if (FlxToolBOM.ColSel == 18)
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    Callsearch("Grade");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ToolFpDash");
                    FrmV.ShowDialog(this);
                }
            }

            if (FlxToolBOM.ColSel == 19)
            {
                if (Convert.ToString(FlxToolBOM[SelectedRow, 1]) == "BoughtOut")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                    {
                        Callsearch("VendorDetailsFP");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ToolFpDash");
                        FrmV.ShowDialog(this);
                    }
                }
                else if (Convert.ToString(FlxToolBOM[SelectedRow, 1]) == "SubContractor")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                    {
                        Callsearch("VendorDetailsSC");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ToolFpDash");
                        FrmV.ShowDialog(this);
                    }
                }
            }
        }

        private void ToolFlowEdit_Click(object sender, EventArgs e)
        {

        }
    }
}
