using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using C1.Win.C1FlexGrid;
using System.Data.SqlClient;

namespace SWOT_MFG
{
    public partial class FrmToolFlowProcess : Form
    {
        String ItemCode = ""; String ProjectFlowProcess = "";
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
        String Approve = "1";
        int OperationParameter = 0;
        int ItemSpec = 1;
        public FrmToolFlowProcess(string WoNo = "", string Itemcode = "", string ItemName = "",String Item="")
        {
            InitializeComponent();
            if (!String.IsNullOrEmpty(WoNo) && String.IsNullOrEmpty(Itemcode))
            {
                DisplayHeaderTable(WoNo,ItemCode);
                DisplayDtTable(WoNo, Itemcode);
                BtnSubmit.Text = "&Submit1";
                StrAction = "Save1";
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
                    for (int j = 0; j < 1; j++)
                    {
                        c1FlexGridClassic1.Rows.Count += 1;
                        c1FlexGridClassic1[c1FlexGridClassic1.Rows.Count - 1, 0] = '1';
                        c1FlexGridClassic1[c1FlexGridClassic1.Rows.Count - 1, 1] = Itemcode;
                        c1FlexGridClassic1[c1FlexGridClassic1.Rows.Count - 1, 2] = ItemName;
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
                c1FlexGridClassic1.AutoSizeCols();
                c1FlexGridClassic1.AllowMerging = AllowMergingEnum.FixedOnly;
                c1FlexGridClassic1.AllowMerging = AllowMergingEnum.Free;
                c1FlexGridClassic1.Rows[0].AllowMerging = true;
                c1FlexGridClassic1.Rows[1].AllowMerging = true;
                c1FlexGridClassic1.Cols[0].AllowMerging = true;
                c1FlexGridClassic1.Cols[1].AllowMerging = true;
                c1FlexGridClassic1.Cols[2].AllowMerging = true;
                c1FlexGridClassic1.Rows[0].TextAlign = TextAlignEnum.CenterCenter;

            }
            else if (!String.IsNullOrEmpty(Itemcode))
            {
                DisplayHeaderTableEnq(Itemcode, ItemName,WoNo);
                DisplayDtTableEnq(Itemcode, ItemName, Item);
                DisplayinnerEnq("", Itemcode, Item);
                DisplayParametersEnq("", Itemcode, Item);
                BtnSubmit.Text = "&Submit";
                StrAction = "Save";
                Approve = "0";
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
        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "LOCATION":
                    SW.SWComSearch("T002_ToolBomCallSearch", "LOCATION", "LOCATION", "", "", "", "", "", "", "", "", "");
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
                case "ItemHdFlow":
                    if (ChkDirect.Checked == true)
                    {
                        SW.SWComSearch("T002_ToolBomCallSearch", "ItemHdFlow", "ItemHdFlow", "", "", "", "", "", "", "", "", "");
                    }
                    break;

                case "SubassJcNo":
                    SW.SWComSearch("T002_ToolBomCallSearch", "SubassJcNo", "SubassJcNo", TxtSWoNo.Text, "", "", "", "", "", "", "", "");
                    break;



            }
        }

        public void DisplayDtTableEnqRevisonK(string WoNo, String Itemcode)
        {
            DataTable dt = new DataTable();
            dt = BL.FlowProcessSelected("FlowProcessEditRevS", "", TxtWoNo.Text, "", "",Itemcode);

            DataTable dtEop = new DataTable();
            dtEop = BL.FlowProcessSelected("FlowProcessEditoprevision", "", TxtWoNo.Text, "", "", Itemcode);

            DataTable dtEopRev = new DataTable();
            dtEopRev = BL.FlowProcessSelected("FlowProcessop", "", TxtWoNo.Text, "", "", Itemcode);
            // All Operation
            DataTable dtEop1 = new DataTable();
            dtEop1 = BL.FlowProcessSelected("FlowProcessoperation", "", TxtWoNo.Text, "", "", Itemcode);
            if (dtEopRev.Rows.Count > 0)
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

                for (int i = 0; i < dtEopRev.Rows.Count; i++)
                {
                    c1FlexGridClassic1.Cols.Count += 1;
                    c1FlexGridClassic1[0, c1FlexGridClassic1.Cols.Count - 1] = dtEopRev.Rows[i]["OperationCode"].ToString(); //dt.Rows[i]["ItemCode"].ToString();
                    c1FlexGridClassic1[1, c1FlexGridClassic1.Cols.Count - 1] = dtEopRev.Rows[i]["OperationName"].ToString(); //dt.Rows[i]["ItemName"].ToString();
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
        public void DisplayDtTable(string WoNo,String Itemcode)
        {
            DataTable dt = new DataTable();
            dt = BL.FlowProcessSelected("FlowProcessEdit", "", WoNo, "", "", Itemcode);
            DataTable dtEop = new DataTable();
            dtEop = BL.FlowProcessSelected("FlowProcessEditop", "", WoNo, "", "", Itemcode);
            DataTable dtEop1 = new DataTable();
            dtEop1 = BL.FlowProcessSelected("FlowProcessoperation", "", WoNo, "", "", Itemcode);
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
                case "ItemHdFlow":
                    TxtMould.Text = FrmViewNew.listvar;
                    txtMouldName.Text = FrmViewNew.ListSubVar;
                       DataTable dtDir = new DataTable();
                       dtDir = BL.FlowProcessSelected("DirectFlowProcess", "", "", "", "", FrmViewNew.listvar);
                       DataTable dtopDir = new DataTable();
                       dtopDir = BL.FlowProcessSelected("FlowProcessop", "", "", "", "", FrmViewNew.listvar);
                       DataTable dtopWOOPE = new DataTable();
                       dtopWOOPE = BL.FlowProcessSelected("DirectFlowProcessWOOPE", "", "", "", "", FrmViewNew.listvar);
                       if (dtopDir.Rows.Count > 0)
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
                           for (int j = 0; j < dtDir.Rows.Count; j++)
                           {
                               c1FlexGridClassic1.Rows.Count += 1;
                               c1FlexGridClassic1[c1FlexGridClassic1.Rows.Count - 1, 0] = dtDir.Rows[j]["SlNo"].ToString();
                               c1FlexGridClassic1[c1FlexGridClassic1.Rows.Count - 1, 1] = dtDir.Rows[j]["ItemCode"].ToString();
                               c1FlexGridClassic1[c1FlexGridClassic1.Rows.Count - 1, 2] = dtDir.Rows[j]["ItemName"].ToString();
                               if (j == 0)
                               {

                                   for (int i = 0; i < dtopDir.Rows.Count; i++)
                                   {
                                       c1FlexGridClassic1.Cols.Count += 1;
                                       c1FlexGridClassic1[0, c1FlexGridClassic1.Cols.Count - 1] = dtopDir.Rows[i]["OperationCode"].ToString();
                                       c1FlexGridClassic1[1, c1FlexGridClassic1.Cols.Count - 1] = dtopDir.Rows[i]["OperationName"].ToString();
                                       c1FlexGridClassic1.Cols[c1FlexGridClassic1.Cols.Count - 1].DataType = typeof(Boolean);
                                       c1FlexGridClassic1.AutoSizeCols();

                                   }
                                 
                               }
                           }

                         
                       }
                       if (dtopWOOPE.Rows.Count > 0)
                       {
                           for (int h = 0; h < c1FlexGridClassic1.Rows.Count; h++)
                           {
                               for (int k = 3; k < c1FlexGridClassic1.Cols.Count; k++)
                               {
                                   var Results = from Row in dtopWOOPE.AsEnumerable()
                                                 where Row.Field<string>("OperationCode") == Convert.ToString(c1FlexGridClassic1[0, k]) &&
                                                 Row.Field<string>("ItemCode") == Convert.ToString(c1FlexGridClassic1[h, 1])
                                                 select Row;
                                   DataTable Found1 = new DataTable();
                                   if (Results.Any())
                                   {
                                       Found1 = Results.CopyToDataTable();
                                   }
                                   if (Found1.Rows.Count > 0)
                                   {
                                       c1FlexGridClassic1[h, k] = true;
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
                    c1FlexGridClassic1.AutoSizeCols();
                    break;
                case "FlowWoNo":
                    TxtSWoNo.Text = FrmViewNew.listvar;
                    break;
                case "FlowWorkOrderNo":
                    OperationParameter = 1;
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
                       DataTable dtopWOOPEnew = new DataTable();
                       dtopWOOPEnew = BL.FlowProcessSelected("DirectFlowProcessWOOPE", "", "", "", "", FrmViewNew.listvar);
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
                    if (dtopWOOPEnew.Rows.Count > 0)
                    {
                        for (int h = 0; h < c1FlexGridClassic1.Rows.Count; h++)
                        {
                            for (int k = 3; k < c1FlexGridClassic1.Cols.Count; k++)
                            {
                                var Results = from Row in dtopWOOPEnew.AsEnumerable()
                                              where Row.Field<string>("OperationCode") == Convert.ToString(c1FlexGridClassic1[0, k]) &&
                                              Row.Field<string>("ItemCode") == Convert.ToString(c1FlexGridClassic1[h, 1])
                                              select Row;
                                DataTable Found1 = new DataTable();
                                if (Results.Any())
                                {
                                    Found1 = Results.CopyToDataTable();
                                }
                                if (Found1.Rows.Count > 0)
                                {
                                    c1FlexGridClassic1[h, k] = true;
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


                case "SubassJcNo":
                    TxtSubassJcNo.Text = FrmViewNew.listvar;
                    break;

            }

        }
     

        private void FrmFlowProcess_Load(object sender, EventArgs e)
        {
         
            ProjectFlowProcess = SW.SWGet_Name("ProjectFlowProcessRev", "Tbl_SalesSettingScreen", "ProjectFlowProcessRev", "Yes");
            if (ProjectFlowProcess == "Yes")
            {
                button2.Visible = true;
                BtnSpec.Visible = false;
            }
            else
            {
                button2.Visible = false;
            }
            SW.SetFunctionalrights("Tool Maintenance", "Tool Flow Process");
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
                DtData1.Columns.Add(new DataColumn("StartDate", typeof(DateTime)));
                DtData1.Columns.Add(new DataColumn("EndDate", typeof(DateTime)));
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
        public void DisplayinnerRev(String Type, string EntryNo, String ScrapCode)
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
        private void FillGridRev()
        {
            ToolFlowEdit.Rows.Count = 1;
            DataTable dt = new DataTable();
            dt = BL.FlowProcessSelected("FillGridRev", "", "", "", "", "");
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
        private void GetDataRevision()
        {
            ToolFlowEdit.Rows.Count = 1;
            DataTable dt = new DataTable();
            dt = BL.FlowProcessSelected("GetRevision", TxtSLoc.Text, TxtSWoNo.Text, TxtSubassJcNo.Text, "", "");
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
            SW.SetFunctionalrights("Tool Maintenance", "Tool Flow Process");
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
                               && (row.Field<decimal>("FirstOperation") == 1))
                               select row;
                //var Results3 = from row in DtData1.AsEnumerable()
                //               where ((row.Field<string>("ItemCode") == TxtInnerItemCode.Text)
                //               && (row.Field<string>("FirstOperation") == 1))
                //               select row;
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
          TxtInnerItemCode.Text=TxtInnerItemCode.Text;
          txtInnerItemName.Text=txtInnerItemName.Text;
          txtInnerOperation.Text = txtInnerItemName.Text;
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
                                && (DtData1.Rows[inti]["MouldNo"].ToString() == Convert.ToString(TxtInnerItemCode.Text)))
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
                                ToolFlowEdit.Rows.Count = 1;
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
                                        dt = BL.FlowProcessSelected("SelectOperationParameter",txtInnerOperation.Text,"", "", "", "");
                                        if (dt.Rows.Count > 0)
                                        {
                                            //DtData2.Rows.Clear();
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
                                                //DRow2["RowNo"] = dt.Rows[i]["RowNo"].ToString();
                                                DtData2.Rows.Add(DRow2);
                                            }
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
                    if (ChkRev.Checked == false && txtRevisionReason.Text == "")
                    {
                        MessageBox.Show("Revision Reason Should Be Must", SW.strCompanyName);
                        txtRevisionReason.Focus();
                        return;
                    }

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
                if (ChkDirect.Checked == false)
                {
                    if (TxtWoNo.Text == "")
                    {
                        MessageBox.Show("WoNo Should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                        TxtWoNo.Focus();
                        return;
                    }

                }
                ///////////////////////////////////////
                if (MdlAuto.CompanyName == "Kusakabe India Private Limited")
                {

                    if (SW.ValidateForm(this))
                    {

                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            ChangeRecord(StrAction);
                        }
                    }
                }
                ///////////////////////////////////////
                else
                {
                    if (ItemCode != "")
                    {
                        if (SW.ValidateForm(this))
                        {

                            if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                ChangeRecord(StrAction);
                            }

                        }
                    }
                    else
                    {
                        MessageBox.Show("Kindly Update Specification", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                        BtnSpec.Focus();
                        return;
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
            int sChkDefault;
            if (ChkDirect.Checked == true)
            {
                sChkDefault = 1;
            }
            else
            {
                sChkDefault = 0;
            }
            dt = BL.ToolFlowProcess1(TxtLocCode.Text, TxtWoNo.Text, TxtWoDate.Text, TxtCustCode.Text, TxtMould.Text, MdlAuto.StrUserName, SW.SWDateNow(),
                MdlAuto.StrAccYearNew, MdlAuto.SystemIP, FlagType, DtAllocate, DtAllocate1, DtAllocate2, sChkDefault);
            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("This Entry" + " " + com + " " + "" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Tool Maintenance", "Tool Flow Process");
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
                OperationParameter = 0;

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


            //if (OperationParameter == 1)
            //{
            //    InnerDataDelOperation(DtData2);
            //}
            //else
            //{
            //    InnerDataDel(DtData2);
            //}
            //for (int i = 0; i < flowgridinner.RowCount - 1; i++)
            //{
            //    DRow2 = DtData2.NewRow();
            //    DRow2["ItemCode"] = TxtInnerItemCode.Text;
            //    DRow2["ItemName"] = txtInnerItemName.Text;
            //    DRow2["OpCode"] = txtInnerOperation.Text;
            //    DRow2["Type"] = Convert.ToString(flowgridinner.Rows[i].Cells[0].Value);
            //    DRow2["Characters"] = Convert.ToString(flowgridinner.Rows[i].Cells[1].Value);
            //    DRow2["Specification"] = Convert.ToString(flowgridinner.Rows[i].Cells[2].Value);
            //    DRow2["TMinSign"] = Convert.ToString(flowgridinner.Rows[i].Cells[3].Value);
            //    DRow2["TolMinimum"] = Convert.ToDouble(flowgridinner.Rows[i].Cells[4].Value);
            //    DRow2["TMaxSign"] = Convert.ToString(flowgridinner.Rows[i].Cells[5].Value);
            //    DRow2["TolMaximum"] = Convert.ToDouble(flowgridinner.Rows[i].Cells[6].Value);
            //    DRow2["Classification"] = Convert.ToString(flowgridinner.Rows[i].Cells[7].Value);
            //    DRow2["MethOfCheck"] = Convert.ToString(flowgridinner.Rows[i].Cells[8].Value);
            //    DRow2["SINo"] = Convert.ToInt16(i + 1);
            //    DtData2.Rows.Add(DRow2);
            //    DtAllocate2 = DtData2;
            //}
            //flowgridinner.Rows.Clear();

            DtAllocate1 = DtData1;
            DtAllocate2 = DtData2;
            int sChkDefault;
            if (ChkDirect.Checked == true)
            {
                sChkDefault = 1;
            }
            else
            {
                sChkDefault = 0;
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

            dt = BL.ToolFlowProcess(TxtLocCode.Text,TxtWoNo.Text,TxtWoDate.Text,TxtCustCode.Text,TxtMould.Text,MdlAuto.StrUserName,SW.SWDateNow(),
                MdlAuto.StrAccYearNew, MdlAuto.SystemIP, FlagType, DtAllocate, DtAllocate1, DtAllocate2, sChkDefault, Srevflag,
                txtCustRev.Text, txtRevDt.Text, txtRevisionReason.Text);
            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("This Entry" + " " + com + " " + "" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Tool Maintenance", "Tool Flow Process");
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
                OperationParameter = 0;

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
            ProjectFlowProcess = SW.SWGet_Name("ProjectFlowProcessRev", "Tbl_SalesSettingScreen", "ProjectFlowProcessRev", "Yes");
            if (ProjectFlowProcess == "Yes")
            {
                FillGridRev();
                TxtSLoc.Clear();
                TxtsLocName.Clear();
                TxtSWoNo.Clear();
            }
            else
            {
                FillGrid();
                GetData();
            }

          
        }

        private void button1_Click(object sender, EventArgs e)
        {
            ProjectFlowProcess = SW.SWGet_Name("ProjectFlowProcessRev", "Tbl_SalesSettingScreen", "ProjectFlowProcessRev", "Yes");
            if (ProjectFlowProcess == "Yes")
            {
                GetDataRevision();
            }
            else
            {
                GetData();
            }

           
        }
        public void DisplayHeaderTable(string Wono, String Mould)
        {
            int CurrentRow = ToolFlowEdit.Row;
            DataTable dt = new DataTable();
            dt = BL.FlowProcessSelected("SelectHD", "", Wono, "", "", Mould);
            if (dt.Rows.Count > 0)
            {
                TxtLocCode.Text = dt.Rows[0]["LocationCode"].ToString();
                TxtLocName.Text = dt.Rows[0]["LocationName"].ToString();
                TxtWoNo.Text = dt.Rows[0]["InternalWoNo"].ToString();
                TxtWoDate.Text = (Convert.ToDateTime(dt.Rows[0]["InternalWoDate"]).ToString("dd/MM/yyyy"));
                TxtCustCode.Text = dt.Rows[0]["CustomerCode"].ToString();
                TxtCustName.Text = dt.Rows[0]["CustomerName"].ToString();
                TxtMould.Text = dt.Rows[0]["MouldNo"].ToString();
                txtMouldName.Text = dt.Rows[0]["ItemName"].ToString();
                if (Convert.ToString(dt.Rows[0]["ChkDirect"].ToString()) == "1")
                {
                    ChkDirect.Checked = true;
                }
                else
                {
                    ChkDirect.Checked = false;
                }


                //txtCustRev.Text = dt.Rows[0]["RevNo"].ToString();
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
                TxtWoDate.Text = (Convert.ToDateTime(SW.SWGet_Name("JobCardDate", "ViwJobCard", "SubAssJobCardNo", JC)).ToString("dd/MM/yyyy"));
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
                    //if (Convert.ToString(ToolFlowEdit[CurrentRow, 2]) != "")
                    //{
                        if (ToolFlowEdit.ColSel == 4)
                        {
                            SW.SetFunctionalrights("Tool Maintenance", "Tool Flow Process");
                           StrAction = "Update";
                           BtnSubmit.Text = "&Update";
                           DisplayHeaderTable(Convert.ToString(ToolFlowEdit[CurrentRow, 2]), Convert.ToString(ToolFlowEdit[CurrentRow, 3]));
                           DisplayDtTable(Convert.ToString(ToolFlowEdit[CurrentRow, 2]), Convert.ToString(ToolFlowEdit[CurrentRow, 3]));
                           Displayinner("", Convert.ToString(ToolFlowEdit[CurrentRow, 2]), Convert.ToString(ToolFlowEdit[CurrentRow, 3]));
                           DisplayParameters("", Convert.ToString(ToolFlowEdit[CurrentRow, 2]), Convert.ToString(ToolFlowEdit[CurrentRow, 3]));
                           tabControl1.SelectedTab = Add;
                           TxtLocCode.Focus();
                           SW.SWFormButtonStatus(this, "Update");
                           ToolFlowEdit.Col = 1;
                           OperationParameter = 0;
                        }
                        else if (ToolFlowEdit.ColSel == 5)
                        {
                            SW.SetFunctionalrights("Tool Maintenance", "Tool Flow Process");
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
                            //ToolFlowEdit.Col = 1;
                    //    }
                    //}
                //}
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
                //if(OperationParameter == 1)
                //{
                //    InnerDataDelOperation(DtData2);
                //}
                //else
                //{
                InnerDataDel(DtData2);
                //}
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
        private void InnerDataDelOperation(DataTable DT1)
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
                        if ((DtData2.Rows[j - 1]["OpCode"].ToString() == OpCode))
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
            //if (OperationParameter == 1)
            //{
            //    if (DtData2.Rows.Count >= 1)
            //    {
            //        FillInnerGridOperationParaInsp(DtData2, "DtData2");
            //    }
            //}
            //else
            //{

                if (DtData2.Rows.Count >= 1)
                {
                    FillInnerGridInsp(DtData2, "DtData2");
                }
            //}
        }


        private void FillInnerGridOperationParaInsp(DataTable DataTab, String st)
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
                        if (((DtData2.Rows[inti]["OpCode"].ToString() == txtInnerOperation.Text)))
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

        private void ChkDirect_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkDirect.Checked == true)
            {
                TxtWoNo.Enabled = false;
                TxtWoDate.Enabled = false;
                TxtCustCode.Enabled = false;
                TxtCustName.Enabled = false;
            }
            else
            {
                TxtWoNo.Enabled = true;
                TxtWoDate.Enabled = true;
                TxtCustCode.Enabled = true;
                TxtCustName.Enabled = true;
               
            }
        }

        private void TxtMould_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("ItemHdFlow");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ToolFlowProcess");
            FrmV.ShowDialog(this);
        }

        private void TxtMould_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("ItemHdFlow");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ToolFlowProcess");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtMould_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("ItemHdFlow");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ToolFlowProcess");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

        private void BtnSpec_Click(object sender, EventArgs e)
        {
            ItemCode = Convert.ToString(TxtMould.Text);
            FrmItemSpec ItemSpec = new FrmItemSpec(ItemCode);
            ItemSpec.Dock = DockStyle.None;
            ItemSpec.Location = new Point(1, 0);
            ItemSpec.StartPosition = FormStartPosition.CenterParent;
            ItemSpec.Show();
            ItemSpec.BringToFront();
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

        private void button2_Click(object sender, EventArgs e)
        {
            DisplayDtTableEnqRevisonK(TxtWoNo.Text, TxtMould.Text);
            DisplayinnerRev("",TxtWoNo.Text, TxtMould.Text);
        }

        private void button3_Click(object sender, EventArgs e)
        {

        }

        private void ChkRev_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkRev.Checked == true)
            {
                LblRevNo.Visible = true;
                LblRevDate.Visible = true;
                lblRevReason.Visible = true;
                txtCustRev.Visible = true;
                txtRevDt.Visible = true;
                txtRevisionReason.Visible = true;

                int count = 0;
                SqlConnection con;
                con = SW.SwotConnection();
                con.Open();
                DataSet DS = new DataSet();
                SqlDataAdapter SDA = new SqlDataAdapter("select MAX(CONVERT(numeric(18,0),RevNo)) as 'RevNo' from T002_ToolFlowProcessDtRev where MouldNo='" + TxtMould.Text + "'", con);
                SDA.Fill(DS, "T002_ToolFlowProcessDtRev");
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
            }
        }

        private void TxtSubassJcNo_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("SubassJcNo");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ToolFlowProcess");
            FrmV.ShowDialog(this);
        }

        private void TxtSubassJcNo_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("SubassJcNo");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ToolFlowProcess");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtSubassJcNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("SubassJcNo");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ToolFlowProcess");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

       

       
    }
}
