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
using CrystalDecisions.Shared;
using CrystalDecisions.CrystalReports.Engine;
using System.IO;
using ZXing;

namespace SWOT_MFG
{
    public partial class FrmShearingProdEntryDB : Form
    {
        SWOTCommon SW = new SWOTCommon();       
        Blayer BL = new Blayer();
        int _intIncNo;
        String StrAction, ErrorResult;
        DataTable DtData1 = new DataTable();
        DataTable DtData2 = new DataTable();
        DataTable DtAllocate1 = new DataTable();
        DataTable DtAllocate2 = new DataTable();
        DataTable DtDataReq = new DataTable();
        ReportDocument RptOut = new ReportDocument();
        DataRow DRow1, DRow2;
        Boolean ChkStFlag = true;
        int LotCount = 1;
        String MacCode = "";
        String MacName = "";
        int L1 = 0;
        bool Flag = true;
        Double Total = 0.00;
        int MachineCount = 0;
        public FrmShearingProdEntryDB(String MachineCode, String MachineName)
        {
            InitializeComponent();
            MacCode = MachineCode;
            MacName = MachineName;
            //TxtLocationCode.Text = LocationCode;
            //TxtLocationName.Text = LocationName;
            //TxtIssueNo.Text = jobcard;
            //TxtReqNo.Text = Itemcode;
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

        private void FrmMatIssue_Load(object sender, EventArgs e)
        {
            DateTime a;
            try
            {
                ConfigGen(MacCode, MacName);
                SW.SetFunctionalrights("Production", "Shearing Production Entry");
               // SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                SW.SWDatePicker(this);
                SW.SWGridColor(GrdMatIssue);
                SW.SWGridColor(GrdIssueItem);
                SW.SWGridColor(GrdOperation);
                GrdMatIssue.Enabled = true;
                SW.SWRowHeaderNo(GrdMatIssue);
                SW.SWRowHeaderNo(GrdIssueItem);
                SW.SWRowHeaderNo(GrdOperation);
                SW.SWFormButtonStatus(this, "");

                DtData1.Columns.Add(new DataColumn("EntryNo", typeof(string)));
                DtData1.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                DtData1.Columns.Add(new DataColumn("IssueQty", typeof(string)));
                DtData1.Columns.Add(new DataColumn("MaterialCode", typeof(string)));
                DtData1.Columns.Add(new DataColumn("MaterialName", typeof(string)));
                DtData1.Columns.Add(new DataColumn("UOM", typeof(string)));
                DtData1.Columns.Add(new DataColumn("ReqQty", typeof(string)));
                DtData1.Columns.Add(new DataColumn("Length", typeof(string)));
                DtData1.Columns.Add(new DataColumn("Width", typeof(string)));
                DtData1.Columns.Add(new DataColumn("Thickness", typeof(string)));
                DtData1.Columns.Add(new DataColumn("Weight", typeof(string)));
                DtData1.Columns.Add(new DataColumn("Scrapweightbom", typeof(string)));
                DtData1.Columns.Add(new DataColumn("StockType", typeof(string)));            
                DtData1.Columns.Add(new DataColumn("SLNO", typeof(string)));
                DtData1.Columns.Add(new DataColumn("RowNo", typeof(string)));
                DtData1.Columns.Add(new DataColumn("LotNo", typeof(string)));
                DtData1.Columns.Add(new DataColumn("BarCode", typeof(string)));
                DtData1.Columns.Add(new DataColumn("NCPB", typeof(string)));
                DtData1.Columns.Add(new DataColumn("MGrnno", typeof(string)));
                DtData1.Columns.Add(new DataColumn("MItemcode", typeof(string)));

                DtData2.Columns.Add(new DataColumn("EntryNo", typeof(string)));
                DtData2.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                DtData2.Columns.Add(new DataColumn("ScrapItemCode", typeof(string)));
                DtData2.Columns.Add(new DataColumn("ScrapWeight", typeof(string)));
                DtData2.Columns.Add(new DataColumn("Deviation", typeof(string)));
                DtData2.Columns.Add(new DataColumn("ComponentWeight", typeof(string)));
                DtData2.Columns.Add(new DataColumn("CutBitWeight", typeof(string)));
                DtData2.Columns.Add(new DataColumn("ScrapPer", typeof(string)));
                DtData2.Columns.Add(new DataColumn("TotalWeight", typeof(string)));
                DtData2.Columns.Add(new DataColumn("PType", typeof(string)));
                DtData2.Columns.Add(new DataColumn("NCPB", typeof(string)));
                DtData2.Columns.Add(new DataColumn("MGrnno", typeof(string)));
                DtData2.Columns.Add(new DataColumn("MItemcode", typeof(string)));
            
                DTP5.MinDate = new DateTime(Convert.ToInt32(SW.AccountYear().ToString().Substring(0, 4)), 04, 01);
                a = new DateTime(Convert.ToInt32(SW.AccountYear().ToString().Substring(5, 4)), 03, 31);
                DTP6.MinDate = new DateTime(Convert.ToInt32(SW.AccountYear().ToString().Substring(0, 4)), 04, 01);
                TxtLocationCode.Focus();
                TxtScrapCode.Clear();
                TxtScrapItemName.Clear();
                TxtScrapWeight.Clear();
                txtscraptotal.Clear();
               // GetBarCount();
                CodeGenNew();
               // DtData2.Clear();
                
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }
        private void ConfigGen(String M1, String M2)
        {
            try
            {
                for (int i = 1; i < 20; i++)
                {
                    foreach (Control Btn in this.MasterPanel.Controls)
                    {
                        if (Btn is Button)
                        {
                            MasterPanel.Controls.Remove(Btn);
                            Btn.Dispose();
                        }
                    }
                }
                String JB = "";
                String JB1 = "";
                lblmacnew.Text = M1;
                LblMacName.Text = M2;
                lblts.Text = M1 + "-" + M2;
                int MaxLocCount = 0, BayXAxies = 200, MaxLevelCount = 0;
                int levelYAxies = 0;
                string BayCode = "", LocCode = "";
                DataTable Dt1 = new DataTable();
                DataTable Dt2 = new DataTable();
                DataTable Dt3 = new DataTable();
                int k = 0;
                levelYAxies = 60;
                Dt2 = BL.SelectStorageReportProd(M1, "", "MachineCount", "");
                if (Dt2.Rows.Count > 0)
                {
                    MachineCount = Convert.ToInt32(Dt2.Rows[0]["MCount"]);
                }
                Dt1 = BL.SelectStorageReportProd(M1, "", "Operator", "");
                if (Dt1.Rows.Count > 0)
                {
                    for (int j = 0; j < Dt1.Rows.Count; j++)
                    {


                        if (j % 1 == 0)
                        {
                            BayXAxies = 10;
                            k = 0;
                            levelYAxies = 60;
                        }

                        Button BayButton = new Button();
                        BayButton.Width = 280;
                        BayButton.Height = 110;
                        BayButton.Location = new Point(BayXAxies + 280 * k, levelYAxies + 110 * j);

                        //  NEWLY ADDED HEMA
                        String OperationName = "";
                        OperationName = SW.SWGet_Name("OperationName", "Tbl_Operation", "OperationCode", Convert.ToString(Dt1.Rows[j]["OperationCode"]));
                        BayButton.Text = "Jobcard No : " + Convert.ToString(Dt1.Rows[j]["InternalWoNo"]) + Environment.NewLine + "Item Code : " + Convert.ToString(Dt1.Rows[j]["ItemCode"]) + "," + " Item Name : " + Convert.ToString(Dt1.Rows[j]["ItemName"]) + Environment.NewLine + "Opeartion :" + OperationName + " ";// + Environment.NewLine + "DueDate :";
                       
                        //  NEWLY ADDED HEMA

                        JB1 = SW.SWGet_Name("JobCardNo", "Viwjobcard", "SubAssJobCardNo", Convert.ToString(Dt1.Rows[j]["InternalWoNo"]));
                        if (j == 0)
                        {
                            JB = SW.SWGet_Name("JobCardNo", "Viwjobcard", "SubAssJobCardNo", Convert.ToString(Dt1.Rows[j]["InternalWoNo"]));
                            BayButton.Enabled = true;
                        }
                        else
                        {
                            if (JB == JB1)
                            {
                                BayButton.Enabled = true;
                            }
                            else
                            {
                                BayButton.Enabled = false;
                            }
                        }
                        //BayButton.Text = "Jobcard No : " + Convert.ToString(Dt1.Rows[j]["InternalWoNo"]) + Environment.NewLine + "Item :" + Convert.ToString(Dt1.Rows[j]["ItemName"]) + Environment.NewLine + "Opeartion :" + Convert.ToString(Dt1.Rows[j]["OperationCode"]) + " ";// + Environment.NewLine + "DueDate :";
                      
                        BayButton.TextAlign = System.Drawing.ContentAlignment.MiddleLeft;
                        BayButton.Name = Convert.ToString(Dt1.Rows[j]["StkLabel"]);
                        //if (Convert.ToDouble(Dt1.Rows[j]["Qty"]) > 0)
                        //{
                        BayButton.BackColor = Color.Orange;
                        BayButton.ForeColor = Color.White;
                        //}
                        //else
                        //{
                        //    BayButton.BackColor = Color.Orange;
                        //    BayButton.ForeColor = Color.White;
                        //}
                        k = k + 1;
                        //  BayButton.BackgroundImage = ((System.Drawing.Image)(Resources.green));
                        MasterPanel.Controls.Add(BayButton);
                        BayButton.Click += new EventHandler(NewButton_Click);

                    }
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }
        private void NewButton_Click(object sender, EventArgs e)
        {
            Button btn1 = (Button)sender;

            DataTable Dt1 = new DataTable();
            DataTable DtShearing1 = new DataTable();

            Dt1 = BL.SelectStorageReportProd(btn1.Name, "", "OperatorData", "");
            if (Dt1.Rows.Count > 0)
            {
                TxtJobcard.Text = Dt1.Rows[0]["internalWono"].ToString();
                TxtReqNo.Text= Dt1.Rows[0]["itemcode"].ToString();
                TxtLocationCode.Text = SW.SWGet_Name("LocationCode", "ViwJobCard", "SubAssJobCardNo", TxtJobcard.Text);
                TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                String opcode = "";
                String Qty = "";
                opcode = Dt1.Rows[0]["OperationCode"].ToString();
                TxtOpCode.Text = opcode;
                DataTable InspParam = new DataTable();
                Qty = Dt1.Rows[0]["Quantity"].ToString();
                //InspParam = BL.SelectStorageReportProd(TxtWorkOrderNo.Text, TxtItemCode.Text, "InspectionParameterDetails", txtopcode.Text);
                //if (InspParam.Rows.Count > 0)
                //{
                //    for (int i = 0; i < InspParam.Rows.Count; i++)
                //    {
                //        GrdRecInsp.Rows.Add();
                //        GrdRecInsp.Rows[i].Cells[0].Value = Convert.ToString(InspParam.Rows[i]["Characters"]);
                //        GrdRecInsp.Rows[i].Cells[1].Value = Convert.ToString(InspParam.Rows[i]["Specification"]);
                //        GrdRecInsp.Rows[i].Cells[2].Value = Convert.ToString(InspParam.Rows[i]["TolMinimum"]);
                //        GrdRecInsp.Rows[i].Cells[3].Value = Convert.ToString(InspParam.Rows[i]["TolMaximum"]);
                //        GrdRecInsp.Rows[i].Cells[4].Value = Convert.ToString(InspParam.Rows[i]["MethOfCheck"]);
                //    }
                //}
                String InternalWono = Dt1.Rows[0]["JobCardNo"].ToString();
                string Req = SW.SWGet_Name("RequestNo", "Tbl_Shearingreqhd", "jobcardno", TxtJobcard.Text);
                if (Req != "")
                {
                    String Issueno = SW.SWGet_Name("IssueNo", "Tbl_matissHD", "RequestNo", Req);
                    TxtIssueNo.Text = Issueno;
                    string Issue = SW.SWGet_Name("Itemcode", "Tbl_matissDt", "IssueNo", TxtIssueNo.Text);
                    if (Issue != "")
                    {
                        BtnSubmit.Enabled = true;
                        btnMatReq.Enabled = false;
                    }
                    else
                    {
                        BtnSubmit.Enabled = false;
                        btnMatReq.Enabled = false;
                    }
                }
                else
                {
                    btnMatReq.Enabled = true;
                    BtnSubmit.Enabled = false;
                }
                //////DataTable Dt2 = new DataTable();
                //////Dt2 = BL.SelectStorageReportProd(InternalWono, TxtItemCode.Text, "OperatorDatalink", "");
                //////if (Dt2.Rows.Count > 0)
                //////{
                //////    if (Dt2.Rows[0]["FilePath"].ToString() != "")
                //////    {
                //////        string ext = Path.GetExtension(Dt2.Rows[0]["FilePath"].ToString());
                //////        if (ext != ".pdf")
                //////        {
                //////            Picbox2.Visible = false;
                //////            pictureBox1.ImageLocation = Dt2.Rows[0]["FilePath"].ToString();
                //////            pictureBox1.SizeMode = PictureBoxSizeMode.StretchImage;
                //////        }
                //////        else
                //////        {
                //////            Picbox2.Visible = true;
                //////            Filepath = Dt2.Rows[0]["FilePath"].ToString();
                //////        }
                //////        //string filename = Dt2.Rows[0]["FilePath"].ToString();
                //////        //FileStream fs = new FileStream(filename, FileMode.Open, FileAccess.Read); //set file stream
                //////        //Byte[] bindata = new byte[Convert.ToInt32(fs.Length)];
                //////        //fs.Read(bindata, 0, Convert.ToInt32(fs.Length));
                //////        //MemoryStream stream = new MemoryStream(bindata);//load picture 
                //////        //stream.Position = 0;
                //////        //pictureBox1.Image = Image.FromStream(stream);
                //////        // System.Diagnostics.Process.Start(Dt2.Rows[0]["FilePath"].ToString());
                //////        //PdfReader reader = new PdfReader(GetURI("test.pdf"));
                //////        //reader.getPageN(1);

                //////    }
                //////}
            }
            DtShearing1 = BL.SelectStorageReportProd(TxtJobcard.Text, TxtReqNo.Text, "OperatorDatashearingRM", "");
            FlxTerms.Rows.Count = 1;
            if (DtShearing1.Rows.Count > 0)
            {
                for (int i = 0; i < DtShearing1.Rows.Count; i++)
                {
                    FlxTerms.Rows.Count += 1;
                    FlxTerms[i + 1, 1] = DtShearing1.Rows[i]["ShearingSize"].ToString();

                }
            }
            SW.SWRowHeaderNoComp(FlxTerms);
            if (FlxTerms.Rows.Count == 1)
            {
                FlxTerms.Rows.Count = 1;
                FlxTerms.Rows.Count = 2;
            }
            if (StrAction == "Save")
            {
                CodeGenNew();
            }
            MasterPanel.Visible = false;
            MasterPanel.SendToBack();
            //Form11 Frm = new Form11(btn1.Text);
            //Frm.Dock = DockStyle.None;
            //Frm.Location = new Point(1, 0);
            //Frm.StartPosition = FormStartPosition.CenterParent;
            //Frm.Show();
            //Frm.BringToFront();
            //ConfigGen1(btn1.Text);
        }
        public void GetBarCount()
        {
            DataTable D1 = new DataTable();
            D1 = BL.selectShearingProdEntry("GetMaxLot", "", "", "", "", "", "","");
            if (D1.Rows.Count > 0 && D1.Rows[0]["LotMax"].ToString() != null && D1.Rows[0]["LotMax"].ToString() != "")
            {
                LotCount = Convert.ToInt32(D1.Rows[0]["LotMax"].ToString())+1;
            }
            else
            {
                LotCount = 1;
            }
        }
        private void FillGrid()
        {
            DataTable DTFill = new DataTable();
            DTFill = BL.selectShearingProdEntry("FillGrid", TxtSIssueNo.Text, TxtSLocCode.Text, TxtSEntryNo.Text, TxtFrom.Text, TxtTo.Text,TxtSItemCode.Text,"");
            GrdOperation.DataSource = DTFill;
        }

        private void FillGrid1()
        {
            DataTable DTFill = new DataTable();
            DTFill = BL.selectShearingProdEntry("FillShow", TxtIssueNo.Text, "", "", "", "",TxtSItemCode.Text,"");
            GrdOperation.AutoGenerateColumns = false;
            GrdOperation.DataSource = DTFill;
        }


        private void CodeGenNew()
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (TxtLocationCode.Text != "")
                    {
                        _intIncNo = SW.SWGetMaxCode("ShearingProdEntryHd", "IncNo", "LocationCode", "AccYear", TxtAccYear.Text, TxtLocationCode.Text);
                        TxtEntryNo.Text ="PE"+ Convert.ToString(string.Format("{0:D5}", _intIncNo));
                        TxtEntryDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                        TxtAccYear.Text = MdlAuto.StrAccYear;
                        if (SW.SWValidateDate(Convert.ToDateTime(TxtEntryDt.Text).ToString("MM/dd/yyyy")) == false)
                        {
                            TxtEntryDt.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                        }
                    }
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        public void ChangeRecord(String StrAction)
        {
            try
            {
                String Type = "";
                if (StrAction == "Save")
                {
                    Type = "Insert";
                    InsertTable(Type);
                }
                else if (StrAction == "Update")
                {
                    Type = "Update";
                    InsertTable(Type);
                }
    
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void InsertTable(String Type)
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
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            string com = TxtLocationCode.Text + TxtEntryNo.Text + "/" + TxtAccYear.Text;
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("ItemCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("Qty", typeof(string)));
            DtData.Columns.Add(new DataColumn("PLength", typeof(string)));
            DtData.Columns.Add(new DataColumn("Width", typeof(string)));
            DtData.Columns.Add(new DataColumn("Thickness", typeof(string)));
            DtData.Columns.Add(new DataColumn("Density", typeof(string)));
            DtData.Columns.Add(new DataColumn("SurfaceArea", typeof(string)));
            DtData.Columns.Add(new DataColumn("Remarks", typeof(string)));
            DtData.Columns.Add(new DataColumn("MGrnno", typeof(string)));
            DtData.Columns.Add(new DataColumn("MItemcode", typeof(string)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(string)));

            for (int i = 0; i < GrdMatIssue.RowCount - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["ItemCode"] = Convert.ToString(GrdMatIssue.Rows[i].Cells[0].Value);
                DRow["Qty"] = Convert.ToString(GrdMatIssue.Rows[i].Cells[2].Value);
                DRow["PLength"] = Convert.ToString(GrdMatIssue.Rows[i].Cells[4].Value);
                DRow["Width"] = Convert.ToString(GrdMatIssue.Rows[i].Cells[5].Value);
                DRow["Thickness"] = Convert.ToString(GrdMatIssue.Rows[i].Cells[6].Value);
                DRow["Density"] = Convert.ToString(GrdMatIssue.Rows[i].Cells[7].Value);
                DRow["SurfaceArea"] = Convert.ToString(GrdMatIssue.Rows[i].Cells[8].Value);
                DRow["Remarks"] = Convert.ToString(GrdMatIssue.Rows[i].Cells[10].Value);
                DRow["MGrnno"] = Convert.ToString(GrdMatIssue.Rows[i].Cells[11].Value);
                DRow["MItemcode"] = Convert.ToString(GrdMatIssue.Rows[i].Cells[12].Value); 
                DRow["SINO"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }

           
           
            DtAllocate1 = DtData1;
            DtAllocate2 = DtData2;
            DtInsert = BL.InsertShearingProdEntryDB(com.ToString(), TxtEntryDt.Text, TxtIssueNo.Text, _intIncNo.ToString(),
                TxtAccYear.Text, TxtLocationCode.Text, SWOT_MFG.MdlAuto.StrUserName, Type, DtAllocate, DtAllocate1, DtAllocate2, imgbyte1,
                CmbShift.Text,TxtJobcard.Text,TxtOpCode.Text);
         
            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            //FillGrid();
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("Entry No  : " + com + " " + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                GenerateBarCode();
                ///print();
                TxtScrapCode.Clear();
                TxtScrapItemName.Clear();
                DtData1.Rows.Clear();
                DtData2.Rows.Clear();
                GrdIssueItem.Rows.Clear();
                GrdMatIssue.Rows.Clear();
                DtAllocate1.Clear();
                DtAllocate2.Clear();
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Production", "Shearing Production Entry");
               // StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                CodeGenNew();
              //  GetBarCount();
                
                TxtScrapWeight.Clear();
                txtscraptotal.Clear();
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }
      
        private void TxtIssno_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtIssueNo.Text != "")
                {
                    if (BtnSubmit.Text == "&Submit")
                    {
                        if (SW.ChkRepeatData("ShearingProdEntryHd", "IssueNo", TxtIssueNo.Text) == false)
                        {
                            TxtIssueNo.Text = "";
                            TxtIssueNo.Focus();
                        }
                    }
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }
      
        public void Callsearch(String _strOpt)
        {
            try
            {               
                switch (_strOpt)
                {
 
                    case "SLocation":
                        string str = "select distinct A.LocationCode,B.LocationName from ShearingProdEntryHd A,ShearingProdEntryDt c,Tbl_Location B where a.EntryNo=c.EntryNo and A.LocationCode = B.LocationCode and a.AccYear='" + SW.AccountYear() + "' and a.EntryDate  between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                        if (TxtSEntryNo.Text != "")
                        {
                            str = str + "and" + " " + "a.EntryNo=" + "'" + TxtSEntryNo.Text + "'";
                        }
                        if (TxtSIssueNo.Text != "")
                        {
                            str = str + "and" + " " + "a.IssueNo=" + "'" + TxtSIssueNo.Text + "'";
                        }
                        if (TxtSItemCode.Text != "")
                        {
                            str = str + "and" + " " + "c.ItemCode=" + "'" + TxtSItemCode.Text + "'";
                        }
                      
                        SW.SWComSearch(str, "SLocation", "A.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "EntryNo":
                        string str1 = "select distinct A.EntryNo,a.EntryDate from ShearingProdEntryHd A,ShearingProdEntryDt c,Tbl_Location B where a.EntryNo=c.EntryNo and A.LocationCode = B.LocationCode and a.AccYear='" + SW.AccountYear() + "' and a.EntryDate  between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                        if (TxtSLocCode.Text != "")
                        {
                            str1 = str1 + "and" + " " + "a.LocationCode=" + "'" + TxtSLocCode.Text + "'";
                        }
                        if (TxtSIssueNo.Text != "")
                        {
                            str1 = str1 + "and" + " " + "a.IssueNo=" + "'" + TxtSIssueNo.Text + "'";
                        }
                        if (TxtSItemCode.Text != "")
                        {
                            str1 = str1 + "and" + " " + "c.ItemCode=" + "'" + TxtSItemCode.Text + "'";
                        }

                        SW.SWComSearch(str1, "EntryNo", "A.EntryNo", "a.EntryDate", this, "where", "Entry No", "Entry Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "SIssueNo":
                        string str2 = "select distinct A.IssueNo,d.IssueDate from ShearingProdEntryHd A,ShearingProdEntryDt c,Tbl_Location B,Tbl_MatIssHd d where a.IssueNo=d.IssueNo and a.EntryNo=c.EntryNo and A.LocationCode = B.LocationCode and a.AccYear='" + SW.AccountYear() + "' and a.EntryDate  between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                        if (TxtSLocCode.Text != "")
                        {
                            str2 = str2 + "and" + " " + "a.LocationCode=" + "'" + TxtSLocCode.Text + "'";
                        }
                        if (TxtSEntryNo.Text != "")
                        {
                            str2 = str2 + "and" + " " + "a.EntryNo=" + "'" + TxtSEntryNo.Text + "'";
                        }
                        if (TxtSItemCode.Text != "")
                        {
                            str2 = str2 + "and" + " " + "c.ItemCode=" + "'" + TxtSItemCode.Text + "'";
                        }

                        SW.SWComSearch(str2, "SIssueNo", "A.IssueNo", "d.IssueDate", this, "where", "Issue No", "Issue Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "SItem":
                        string str3 = "select distinct c.ItemCode,d.ItemName,d.CustomerPartNo from ShearingProdEntryHd A,ShearingProdEntryDt c,Tbl_Location B,Tbl_ItemHd d where c.ItemCode=d.ItemCode and a.EntryNo=c.EntryNo and A.LocationCode = B.LocationCode and a.AccYear='" + SW.AccountYear() + "' and a.EntryDate  between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                        if (TxtSLocCode.Text != "")
                        {
                            str3 = str3 + "and" + " " + "a.LocationCode=" + "'" + TxtSLocCode.Text + "'";
                        }
                        if (TxtSEntryNo.Text != "")
                        {
                            str3 = str3 + "and" + " " + "a.EntryNo=" + "'" + TxtSEntryNo.Text + "'";
                        }
                        if (TxtSIssueNo.Text != "")
                        {
                            str3 = str3 + "and" + " " + "a.IssueNo=" + "'" + TxtSIssueNo.Text + "'";
                        }

                        SW.SWComSearch(str3, "SItem", "c.ItemCode", "d.ItemName", this, "where", "Item Code", "Item Name", "Desc", "d.CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Requisition":
                        //SW.SWComSearch("select IssueNo,IssueDate,RequestNo from Tbl_MatIssHd where issueType='Shearing Request' and AccYear='" + MdlAuto.StrAccYear + "' and LocationCode='" + TxtLocationCode.Text + "'and IssueNo not in(select IssueNo from ShearingProdEntryHd where AccYear='" + MdlAuto.StrAccYear + "' and LocationCode='" + TxtLocationCode.Text + "')", "Requisition", "IssueNo", "IssueDate", this, "where", "Issue No", "Issue Date", "Desc", "RequestNo", "Request No", "", "", "", "", "", "", "", "", "", 0, "");
                        SW.SWComSearch("select distinct a.IssueNo,a.IssueDate,a.RequestNo,a.Type from ViwShearingIssueCallsearch a where  a.LocationCode='" + TxtLocationCode.Text + "' and a.AccYear='" + MdlAuto.StrAccYear + "'", "Requisition", "a.IssueNo", "a.IssueDate", this, "where", "Issue No", "Issue Date", "Desc", "a.RequestNo", "Request No", "a.Type", "Type", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Location":
                        SW.SWComSearch("SELECT distinct A.LocationCode ,B.LocationName FROM UserLocation A JOIN Tbl_Location B ON A.LocationCode = B.LocationCode WHERE A.UserName= '" + MdlAuto.StrUserName + "'", "Location", "A.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "InnerItem":
                        //SW.SWComSearch("select a.ItemCode,a.ItemName,a.UOM,a.CustomerPartNo from Tbl_ItemHd  a inner join EnquiryBomDT b on a.ItemCode=b.MaterialCode where b.ItemCode='" + TxtReqNo.Text + "' ", "InnerItem", "a.ItemCode", "a.ItemName", this, "", "Item Code", "Item Name", "Desc", "a.UOM", "UOM", "a.CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", 0, "");
                        //break;
                        String Jobn = SW.SWGet_Name("JobCardNo", "ViwJobCard", "SubAssJobCardNo", TxtJobcard.Text);
                        SW.SWComSearch("select Distinct  a.ItemCode,a.ItemName,a.UOM,a.CustomerPartNo from Tbl_ItemHd  a inner join T001_ToolBomDT b on a.ItemCode=b.MaterialCode where b.InternalWoNo='" + Jobn + "' and  b.ItemCode='" + TxtReqNo.Text + "' ", "InnerItem", "a.ItemCode", "a.ItemName", this, "", "Item Code", "Item Name", "Desc", "a.UOM", "UOM", "a.CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Sheet":
                        String Str = "select a.ItemCode ,a.ItemName ,a.StockQuantity ,a.Sp7, a.Sp4  ,a.Sp1 ,a.CustomerPartNo from   (select distinct a.ItemCode,a.ItemName,sum(b.Quantity) StockQuantity,a.Sp7,a.Sp4,a.Sp1,CustomerPartNo from (select distinct ItemCode,ItemName,UOM,Sp7,Sp4,Sp1,CustomerPartNo from Tbl_ItemHd where ISNULL(Inactivate,0)='0' and ItemShape<>'Profilling Component'  and  category='Raw Material'   and ItemCode  in (Select ItemCode from Tbl_ItemApproval)    and MainGroup='RM' )a left join Tbl_ItemStock b on a.ItemCode=b.ItemCode and b.LocationCode='" +TxtLocationCode.Text + "'  group by a.ItemCode,a.ItemName,a.Sp7,a.Sp4,a.Sp1,CustomerPartNo )a where 1=1";
                        SW.SWComSearch(Str, "Sheet", "a.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Desc", "StockQuantity", "Stock Quantity", "a.Sp7", "Length", "a.Sp4", "Width", "a.Sp1", "Thickness", "a.CustomerPartNo", "Customer PartNo", "", 0, "");

                        break;
                    case "RMCOVERSION":
                        SW.SWComSearch("select ItemCode,ItemName,UOM,CustomerPartNo from Tbl_ItemHd where ItemCode='"+TxtPartNo.Text+"'" , "RMCOVERSION", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Desc", "UOM", "UOM", "CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "ScrapCode":
                        SW.SWComSearch("select ItemCode,ItemName,UOM,CustomerPartNo from Tbl_ItemHd where Category='Scrap' ", "ScrapCode", "ItemCode", "ItemName", this, "Where", "Item Code", "Item Name", "Desc", "UOM", "UOM", "CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", 0, "");
                        break;

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        Double z = 0.00;
        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "ScrapCode":
                    TxtScrapCode.Text = FrmView.listvar;
                    TxtScrapItemName.Text = FrmView.ListSubVar;
                    break;

                case "SLocation":
                    TxtSLocCode.Text = FrmView.listvar;
                    TxtSLocName.Text = FrmView.ListSubVar;
                    break;

                case "EntryNo":
                    TxtSEntryNo.Text = FrmView.listvar;
                    break;

                case "SIssueNo":
                    TxtSIssueNo.Text = FrmView.listvar;
                    break;

                case "SItem":
                    TxtSItemCode.Text = FrmView.listvar;
                    TxtSItemName.Text = FrmView.ListSubVar;
                    break;

                case "Location":
                    TxtLocationCode.Text = FrmView.listvar;
                    TxtLocationName.Text = FrmView.ListSubVar;
                    break;

                case "MaterialIss":                   
                    TxtSEntryNo.Text = FrmView.listvar;
                    break;

                case "Sheet":
                    int RowCount1 = GrdMatIssue.RowCount;
                    if ((GrdMatIssue.CurrentCell.RowIndex + 1) == RowCount1)
                    {
                        if (SW.SWGridCheckReapted(GrdMatIssue, FrmView.listvar, 0))
                        {
                            RowCount1 = GrdMatIssue.RowCount;
                            GrdMatIssue.Rows.Add();
                            GrdMatIssue.Rows[RowCount1 - 1].Cells[0].Value = FrmView.listvar;
                            GrdMatIssue.Rows[RowCount1 - 1].Cells[1].Value = FrmView.ListSubVar;
                            //GrdMaterial.Rows[RowCount - 1].Cells[2].Value = FrmViewNew.ListSubVar1;
                            GrdMatIssue.Rows[RowCount1 - 1].Cells[3].Value = SW.SWGet_Name("UOM", "Tbl_ItemHd", "ItemCode", FrmView.listvar);
                            GrdMatIssue.Rows[RowCount1 - 1].Cells[4].Value = FrmView.ListSubVar2;

                            GrdMatIssue.Rows[RowCount1 - 1].Cells[5].Value = FrmView.ListSubVar3;
                            GrdMatIssue.Rows[RowCount1 - 1].Cells[6].Value = FrmView.ListSubVar4;

                            GrdMatIssue.Rows[RowCount1 - 1].Cells[7].Value = SW.SWGet_Name("Density", "Tbl_ItemHd", "ItemCode", FrmView.listvar);
                            GrdMatIssue.Rows[RowCount1 - 1].Cells[13].Value = FrmView.ListSubVar1;
                            GrdMatIssue.Rows[RowCount1 - 1].Cells[2].Selected = true;
                            GrdMatIssue.CurrentCell = GrdMatIssue.Rows[RowCount1 - 1].Cells[2];
                        }
                        else
                        {
                            MessageBox.Show("Item Code Already Exists", SW.strCompanyName);
                        }
                    }
                    else
                    {
                        if (SW.SWGridCheckReapted(GrdMatIssue, FrmView.listvar, 0))
                        {
                            GrdMatIssue.CurrentRow.Cells[0].Value = FrmView.listvar;
                            GrdMatIssue.CurrentRow.Cells[1].Value = FrmView.ListSubVar;
                            //GrdMaterial.CurrentRow.Cells[2].Value = FrmViewNew.ListSubVar1;
                            GrdMatIssue.CurrentRow.Cells[3].Value = SW.SWGet_Name("UOM", "Tbl_ItemHd", "ItemCode", FrmView.listvar);

                            GrdMatIssue.CurrentRow.Cells[4].Value = FrmView.ListSubVar2;
                            GrdMatIssue.CurrentRow.Cells[5].Value = FrmView.ListSubVar3;
                            GrdMatIssue.CurrentRow.Cells[6].Value = FrmView.ListSubVar4;

                            GrdMatIssue.CurrentRow.Cells[7].Value = SW.SWGet_Name("Density", "Tbl_ItemHd", "ItemCode", FrmView.listvar);
                            GrdMatIssue.CurrentRow.Cells[13].Value = FrmView.ListSubVar1;
                            GrdMatIssue.CurrentRow.Cells[2].Selected = true;
                            GrdMatIssue.CurrentCell = GrdMatIssue.CurrentRow.Cells[2];
                        }
                        else
                        {
                            MessageBox.Show("Item Code Already Exists", SW.strCompanyName);
                        }
                    }
                    break;



                case "InnerItem":
                    int RowCount = GrdIssueItem.RowCount;
                    if ((GrdIssueItem.CurrentCell.RowIndex + 1) == RowCount)
                    {
                        if (SW.SWGridCheckReapted(GrdIssueItem, FrmView.listvar, 0))
                        {
                             String RMS = SW.SWGet_Name("Type", "Tbl_BomHd", "PartCode", FrmView.listvar);
                             if (Convert.ToString(RMS) != "RM CONVERSION")
                             {
                                 string BomPart = SW.SWGet_Name("PartCode", "Tbl_BomHd", "PartCode", FrmView.listvar);
                                 if (Convert.ToString(BomPart) != "")
                                 {
                                     MessageBox.Show("This item have bom,please update", SW.strCompanyName);
                                     return;
                                 }
                             }
                            RowCount = GrdIssueItem.RowCount;
                        
                            

                            GrdIssueItem.Rows.Add();
                            GrdIssueItem.Rows[RowCount - 1].Cells[0].Value = FrmView.listvar;
                            GrdIssueItem.Rows[RowCount - 1].Cells[1].Value = FrmView.ListSubVar;
                            GrdIssueItem.Rows[RowCount - 1].Cells[2].Value = FrmView.ListSubVar1;
                            GrdIssueItem.Rows[RowCount - 1].Cells[4].Value = SW.SWGet_Name("Sp7", "Tbl_ItemHd", "ItemCode", FrmView.listvar);
                            GrdIssueItem.Rows[RowCount - 1].Cells[5].Value = SW.SWGet_Name("Sp4", "Tbl_ItemHd", "ItemCode", FrmView.listvar);
                            GrdIssueItem.Rows[RowCount - 1].Cells[6].Value = SW.SWGet_Name("Sp1", "Tbl_ItemHd", "ItemCode", FrmView.listvar);
                          //  GrdIssueItem.Rows[RowCount - 1].Cells[8].Value = FrmView.ListSubVar2;
                            GrdIssueItem.Rows[RowCount - 1].Cells[8].Value = SW.SWGet_NameTwo("scrapper", "Tbl_BOMDt", "PartCode", FrmView.listvar, "MaterialCode", TxtPartNo.Text);
                            GrdIssueItem.Rows[RowCount - 1].Cells[9].Value = "Component";
                            GrdIssueItem.Rows[RowCount - 1].Cells[3].Selected = true;
                            GrdIssueItem.CurrentCell = GrdIssueItem.Rows[RowCount - 1].Cells[3];

                            string a = SW.SWGet_Name("LotNoRequired", "Tbl_ItemHd", "ItemCode", Convert.ToString(GrdIssueItem.CurrentRow.Cells[0].Value));
                            if (a == "Yes" && (Convert.ToString(GrdIssueItem.CurrentRow.Cells[9].Value) == "Component"))
                            {
                                InnerLot();

                            }
                            else
                            {
                                if(a !="Yes")
                                {
                                    GrdIssueItem.CurrentRow.Cells[11].ReadOnly = true;
                                }

                            }

                         
                            //DRow1["ReqQty"] = Qty.ToString("0.00");



                            //if ((GrdIssueItem.CurrentRow.Cells[9].Value.ToString()) == "Component")
                            //{
                                
                                //string s = (SW.SWDateNow().ToString("yyyy"));

                                //int f = GrdIssueItem.CurrentCell.RowIndex;
                                //if (string.IsNullOrEmpty(Convert.ToString(GrdIssueItem.CurrentRow.Cells[11].Value)))
                                //{
                                //    LotCount++;
                                    
                                //   // GrdIssueItem.Rows[""].Cells[10].Value = LotCount;
                                //    string Barcode = "R" + TxtLocationCode.Text + s.Substring(2, 2) + LotCount;
                                //    GrdIssueItem.CurrentRow.Cells[11].Value = Barcode.ToString();
                                //}
                                //else
                                //{
                                //    //  LotCount--;

                            ////    //}
                            ////}
                            ////else
                            ////{
                                
                            ////    GrdIssueItem.CurrentRow.Cells[11].Value = "";
                            ////    GrdIssueItem.CurrentRow.Cells[10].Value = "";
                            ////    //LotCount--;
                            ////}
                        }
                        else
                        {
                            MessageBox.Show("Item Code Already Exist", SW.strCompanyName);
                        }
                    }
                    else
                    {
                        if (SW.SWGridCheckReapted(GrdIssueItem, FrmView.listvar, 0))
                        {
                             String RMS = SW.SWGet_Name("Type", "Tbl_BomHd", "PartCode", FrmView.listvar);
                             if (Convert.ToString(RMS) != "RM CONVERSION")
                             {
                                 string BomPart = SW.SWGet_Name("PartCode", "Tbl_BomHd", "PartCode", FrmView.listvar);
                                 if (Convert.ToString(BomPart) != "")
                                 {
                                     MessageBox.Show("This item have bom,please update", SW.strCompanyName);
                                     return;
                                 }
                             }
                            RowCount = GrdIssueItem.RowCount;
                            GrdIssueItem.CurrentRow.Cells[0].Value = FrmView.listvar;
                            GrdIssueItem.CurrentRow.Cells[1].Value = FrmView.ListSubVar;
                            GrdIssueItem.CurrentRow.Cells[2].Value = FrmView.ListSubVar1;
                            GrdIssueItem.CurrentRow.Cells[4].Value = SW.SWGet_Name("Sp7", "Tbl_ItemHd", "ItemCode", FrmView.listvar);
                            GrdIssueItem.CurrentRow.Cells[5].Value = SW.SWGet_Name("Sp4", "Tbl_ItemHd", "ItemCode", FrmView.listvar);
                            GrdIssueItem.CurrentRow.Cells[6].Value = SW.SWGet_Name("Sp1", "Tbl_ItemHd", "ItemCode", FrmView.listvar);
                           // GrdIssueItem.CurrentRow.Cells[8].Value = SW.SWGet_NameTwo("scrapper", "Tbl_BOMDt", "PartCode", TxtPartNo.Text, "MaterialCode", FrmView.listvar);
                            GrdIssueItem.Rows[RowCount - 1].Cells[8].Value = SW.SWGet_NameTwo("scrapper", "Tbl_BOMDt", "PartCode", FrmView.listvar, "MaterialCode", TxtPartNo.Text);
                            GrdIssueItem.CurrentRow.Cells[9].Value = "Component";
                            GrdIssueItem.CurrentRow.Cells[3].Selected = true;
                            GrdIssueItem.CurrentCell = GrdIssueItem.CurrentRow.Cells[3];
                        }
                        else
                        {
                            MessageBox.Show("Item Code Already Exist", SW.strCompanyName);
                        }
                    }
                    break;


                case "RMCOVERSION":
                    int RowCoun = GrdIssueItem.RowCount;
                    if ((GrdIssueItem.CurrentCell.RowIndex + 1) == RowCoun)
                    {
                        if (SW.SWGridCheckReapted(GrdIssueItem, FrmView.listvar, 0))
                        {
                            String RMS = SW.SWGet_Name("Type", "Tbl_BomHd", "PartCode", FrmView.listvar);
                            if (Convert.ToString(RMS) != "RM CONVERSION")
                            {

                                string BomPart = SW.SWGet_Name("PartCode", "Tbl_BomHd", "PartCode", FrmView.listvar);
                                if (Convert.ToString(BomPart) != "")
                                {
                                    MessageBox.Show("This item have bom,please update", SW.strCompanyName);
                                    return;
                                }
                            }
                            RowCoun = GrdIssueItem.RowCount;
                            GrdIssueItem.Rows.Add();
                            GrdIssueItem.Rows[RowCoun - 1].Cells[0].Value = FrmView.listvar;
                            GrdIssueItem.Rows[RowCoun - 1].Cells[1].Value = FrmView.ListSubVar;
                            GrdIssueItem.Rows[RowCoun - 1].Cells[2].Value = FrmView.ListSubVar1;
                            GrdIssueItem.Rows[RowCoun - 1].Cells[4].Value = SW.SWGet_Name("Sp7", "Tbl_ItemHd", "ItemCode", FrmView.listvar);
                            GrdIssueItem.Rows[RowCoun - 1].Cells[5].Value = SW.SWGet_Name("Sp4", "Tbl_ItemHd", "ItemCode", FrmView.listvar);
                            GrdIssueItem.Rows[RowCoun - 1].Cells[6].Value = SW.SWGet_Name("Sp1", "Tbl_ItemHd", "ItemCode", FrmView.listvar);
                            GrdIssueItem.Rows[RowCoun - 1].Cells[8].Value = SW.SWGet_NameTwo("scrapper", "Tbl_BOMDt", "PartCode", TxtPartNo.Text, "MaterialCode", FrmView.listvar);
                            GrdIssueItem.Rows[RowCoun - 1].Cells[9].Value = "RM";
                            GrdIssueItem.Rows[RowCoun - 1].Cells[3].Selected = true;
                            GrdIssueItem.CurrentCell = GrdIssueItem.Rows[RowCoun - 1].Cells[3];
                        }
                        else
                        {
                            MessageBox.Show("Item Code Already Exist", SW.strCompanyName);
                        }
                    }
                    else
                    {
                        if (SW.SWGridCheckReapted(GrdIssueItem, FrmView.listvar, 0))
                        {
                            String RMS = SW.SWGet_Name("Type", "Tbl_BomHd", "PartCode", FrmView.listvar);
                            if (Convert.ToString(RMS) != "RM CONVERSION")
                            {

                                string BomPart = SW.SWGet_Name("PartCode", "Tbl_BomHd", "PartCode", FrmView.listvar);
                                if (Convert.ToString(BomPart) != "")
                                {
                                    MessageBox.Show("This item have bom,please update", SW.strCompanyName);
                                    return;
                                }
                            }
                            RowCoun = GrdIssueItem.RowCount;
                            GrdIssueItem.CurrentRow.Cells[0].Value = FrmView.listvar;
                            GrdIssueItem.CurrentRow.Cells[1].Value = FrmView.ListSubVar;
                            GrdIssueItem.CurrentRow.Cells[2].Value = FrmView.ListSubVar1;
                            GrdIssueItem.CurrentRow.Cells[4].Value = SW.SWGet_Name("Sp7", "Tbl_ItemHd", "ItemCode", FrmView.listvar);
                            GrdIssueItem.CurrentRow.Cells[5].Value = SW.SWGet_Name("Sp4", "Tbl_ItemHd", "ItemCode", FrmView.listvar);
                            GrdIssueItem.CurrentRow.Cells[6].Value = SW.SWGet_Name("Sp1", "Tbl_ItemHd", "ItemCode", FrmView.listvar);
                            GrdIssueItem.CurrentRow.Cells[8].Value = SW.SWGet_NameTwo("scrapper", "Tbl_BOMDt", "PartCode", TxtPartNo.Text, "MaterialCode", FrmView.listvar);
                            GrdIssueItem.CurrentRow.Cells[9].Value = "RM";
                            GrdIssueItem.CurrentRow.Cells[3].Selected = true;
                            GrdIssueItem.CurrentCell = GrdIssueItem.CurrentRow.Cells[3];
                        }
                        else
                        {
                            MessageBox.Show("Item Code Already Exist", SW.strCompanyName);
                        }
                    }
                    break;

                case "Requisition":
                    TxtIssueNo.Text = FrmView.listvar;
                    TxtIssueDt.Text =Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy");
                    TxtReqNo.Text = FrmView.ListSubVar1;
                    DisplayInitialIssue();
                    break;

             
            }
        }

       
        public void DisplayInitialIssue()
        {
            try
            {
                DataTable Data = new DataTable();
                Data = BL.selectShearingProdEntry("MatIssueList", TxtIssueNo.Text, "", "", "", "","","");
                if (Data.Rows.Count > 0)
                {
                    GrdMatIssue.Rows.Clear();
                    for (int i = 0; i < Data.Rows.Count; i++)
                    {
                        GrdMatIssue.Rows.Add();
                        GrdMatIssue.Rows[i].Cells[0].Value = Data.Rows[i]["ItemCode"].ToString();
                        GrdMatIssue.Rows[i].Cells[1].Value = Data.Rows[i]["ItemName"].ToString();
                        GrdMatIssue.Rows[i].Cells[2].Value = Data.Rows[i]["Quantity"].ToString();
                        GrdMatIssue.Rows[i].Cells[3].Value = Data.Rows[i]["UOM"].ToString();
                        GrdMatIssue.Rows[i].Cells[4].Value = Data.Rows[i]["MatLength"].ToString();
                        GrdMatIssue.Rows[i].Cells[5].Value = Data.Rows[i]["Width"].ToString();
                        GrdMatIssue.Rows[i].Cells[6].Value = Data.Rows[i]["Thickness"].ToString();
                        GrdMatIssue.Rows[i].Cells[7].Value = Data.Rows[i]["Density"].ToString();
                        GrdMatIssue.Rows[i].Cells[8].Value = Data.Rows[i]["pWeight"].ToString();

                        double Length = 0.00, Width = 0.00, Thickness = 0.00, Density = 0.00, Qty = 0.00, Weight = 0.00;
                        string uom;
                        Qty = Convert.ToDouble(GrdMatIssue.Rows[i].Cells[2].Value);
                        Length = Convert.ToDouble(GrdMatIssue.Rows[i].Cells[4].Value);
                        Width = Convert.ToDouble(GrdMatIssue.Rows[i].Cells[5].Value);
                        Thickness = Convert.ToDouble(GrdMatIssue.Rows[i].Cells[6].Value);
                        Density = Convert.ToDouble(GrdMatIssue.Rows[i].Cells[7].Value);
                        SW.MaterialWeightCalculation(Convert.ToString(GrdMatIssue.Rows[i].Cells[0].Value), Convert.ToDouble(Density), Convert.ToString(Length), Convert.ToString(Width), Convert.ToString(Thickness), out Weight);
                        uom = Convert.ToString(SW.SWGet_Name("uom", "Tbl_ItemHd", "ItemCode", Data.Rows[i]["ItemCode"].ToString()));
                        GrdMatIssue.Rows[i].Cells[8].Value = Weight * Qty;
                        if ((uom.ToUpper() == "KG") || (uom.ToUpper() == "KGS"))
                        GrdMatIssue.Rows[i].Cells[8].Value = Qty;                     
                        GrdMatIssue.Rows[i].Cells[11].Value = Data.Rows[i]["MGrnno"].ToString();
                        GrdMatIssue.Rows[i].Cells[12].Value = Data.Rows[i]["MItemcode"].ToString();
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

   
        private void TxtReqno_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                //if ((BtnSubmit.Text == "&Submit") && e.KeyCode != Keys.Escape)
                //{
                //    if (TxtLocationCode.Text != "")
                //    {
                //        int keyCode = (int)Keys.F1;
                //        if (((int)e.KeyCode == keyCode) && e.KeyCode != Keys.Escape)
                //        {
                //            Callsearch("Requisition");
                //            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RmConversionDB");
                //            FrmV.Show(this);
                //        }
                //        else
                //        {
                //            e.SuppressKeyPress = false;
                //            e.Handled = true;
                //        }
                //    }
                //    else
                //    {
                //        MessageBox.Show("Location Code should not be empty", SW.strCompanyName);
                //    }
                //}
                //e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtReqno_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                //if ((BtnSubmit.Text == "&Submit") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                //{
                //    if (TxtLocationCode.Text != "")
                //    {
                //        Callsearch("Requisition");
                //        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RmConversionDB");
                //        FrmV.Show(this);
                //        e.Handled = true;
                //    }
                //    else
                //    {
                //        MessageBox.Show("Location Code should not be empty", SW.strCompanyName);
                //    }
                //}
                //e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtReqno_Enter(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    SW.VisibleF1Hlp(lbls3, LblHelp, 0);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtReqno_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHelp.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtReqno_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                //if (BtnSubmit.Text == "&Submit")
                //{
                //    if (TxtLocationCode.Text != "")
                //    {
                //        Callsearch("Requisition");
                //        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RmConversionDB");
                //        FrmV.Show(this);
                //    }
                //    else
                //    {
                //        MessageBox.Show("Location Code should not be empty", SW.strCompanyName);
                //    }
                //}
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtIssDt_KeyPress(object sender, KeyPressEventArgs e)
        {
            //try
            //{

                e.Handled = true;

                //    int keyascii = 0;
                //    keyascii = Convert.ToInt32(e.KeyChar);
                //    if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                //    {
                //        if (SW.SWDateChar(keyascii) != 0)
                //        {
                //            e.Handled = true;
                //            SW.SWDate(keyascii, TxtIssueDt);
                //        }
                //        else
                //        {
                //            e.Handled = true;
                //        }
                //    }
                //    else
                //    {
                //        e.Handled = false;
                //    }
                //}
                //catch (Exception ex)
                //{
                //    MessageBox.Show(ex.Message.ToString());
                //}
        }
       
        private void TxtIssDt_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(lbls2, LblDate, 0);
                LblDate.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }            
        }

        private void TxtIssDt_Leave(object sender, EventArgs e)
        {
            try
            {
                LblDate.Visible = false;
                if (TxtEntryDt.Text != "")
                {
                    if (TxtEntryDt.TextLength < 10)
                    {
                        SW.IsDate(TxtEntryDt.Text);
                        TxtEntryDt.Clear();
                        TxtEntryDt.Focus();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtReqDt_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(Dtp2, LblDate, 0);
                LblDate.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }            
        }

        private void TxtReqDt_Leave(object sender, EventArgs e)
        {
            try
            {
                LblDate.Visible = false;
                if (TxtIssueDt.Text != "")
                {
                    if (TxtIssueDt.TextLength < 10)
                    {
                        SW.IsDate(TxtIssueDt.Text);
                        TxtIssueDt.Clear();
                        TxtIssueDt.Focus();
                    }
                    else if (TxtIssueDt.Text != "")
                    {
                        if (SW.EntryDtChkGrt("Requisition Date", Convert.ToDateTime(TxtEntryDt.Text), Convert.ToDateTime(TxtIssueDt.Text), "Issue Date") == false)
                        {
                            TxtIssueDt.Text = "";
                            TxtIssueDt.Focus();
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
      
        private void TxtReqDt_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;

                //try
                //{
                //    int keyascii = 0;
                //    keyascii = Convert.ToInt32(e.KeyChar);
                //    if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                //    {
                //        if (SW.SWDateChar(keyascii) != 0)
                //        {
                //            e.Handled = true;
                //            SW.SWDate(keyascii, TxtReqDt);
                //        }
                //        else
                //        {
                //            e.Handled = true;
                //        }
                //    }
                //    else
                //    {
                //        e.Handled = false;
                //    }
                //}
                //catch (Exception ex)
                //{
                //    MessageBox.Show(ex.Message.ToString());
                //}
        }

        private void Dtp1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtEntryDt.Text = Convert.ToDateTime(Dtp1.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void Dtp2_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtIssueDt.Text = Convert.ToDateTime(Dtp2.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
      
        public void DisplayHeaderTable(String EntryNO)
        {
            try
            {
                DataTable DT = BL.selectShearingProdEntry("SelectHd", "", "", EntryNO, "", "","","");
                if (DT.Rows.Count>0)
                {
                    TxtAccYear.Text = DT.Rows[0]["AccYear"].ToString();
                    if (Convert.ToString(DT.Rows[0]["EntryDate"]) == "")
                    {
                        TxtEntryDt.Text = "";
                    }
                    else
                    {
                        TxtEntryDt.Text = Convert.ToDateTime(DT.Rows[0]["EntryDate"]).ToString("dd/MM/yyyy");
                    }
                    TxtIssueDt.Text = Convert.ToDateTime(SW.SWGet_Name("IssueDate", "Tbl_MatIssHd", "IssueNo",TxtIssueNo.Text)).ToString("dd/MM/yyyy");
                    TxtReqNo.Text = SW.SWGet_Name("RequestNo", "Tbl_MatIssHd", "IssueNo", TxtIssueNo.Text);      
                 
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayDtTable(String EntryNo)
        {
            try
            {
                GrdMatIssue.Rows.Clear();
                DataTable DT = new DataTable();
                DT = BL.selectShearingProdEntry("SelectDt", "", "", EntryNo, "", "","","");
                int row = DT.Rows.Count;
                if (row>0)
                {
                    for(int i=0;i<row;i++)
                    {
                        GrdMatIssue.Rows.Add();
                        GrdMatIssue.Rows[i].Cells[0].Value = DT.Rows[i]["ItemCode"].ToString();
                        GrdMatIssue.Rows[i].Cells[1].Value = DT.Rows[i]["ItemName"].ToString();
                        GrdMatIssue.Rows[i].Cells[2].Value = DT.Rows[i]["Qty"].ToString();
                        GrdMatIssue.Rows[i].Cells[3].Value = DT.Rows[i]["Uom"].ToString();
                        GrdMatIssue.Rows[i].Cells[4].Value = DT.Rows[i]["PLength"].ToString();
                        GrdMatIssue.Rows[i].Cells[5].Value = DT.Rows[i]["Width"].ToString();
                        GrdMatIssue.Rows[i].Cells[6].Value = DT.Rows[i]["Thickness"].ToString();
                        GrdMatIssue.Rows[i].Cells[7].Value = DT.Rows[i]["Density"].ToString();
                        GrdMatIssue.Rows[i].Cells[8].Value = DT.Rows[i]["SurfaceArea"].ToString();
                        GrdMatIssue.Rows[i].Cells[10].Value = DT.Rows[i]["Remarks"].ToString();
                        GrdMatIssue.Rows[i].Cells[11].Value = DT.Rows[i]["MGrnno"].ToString();
                        GrdMatIssue.Rows[i].Cells[12].Value = DT.Rows[i]["MItemcode"].ToString();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DisplayInnerTable(String EntryNo)
        {
            DtData1 = BL.selectShearingProdEntry("SelectDt1", "", "", EntryNo, "", "","","");
            DtData2 = BL.selectShearingProdEntry("SelectDt2", "", "", EntryNo, "", "", "","");
        }

        private void CboPoType_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmMatIssue_KeyPress(object sender, KeyPressEventArgs e)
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
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdMatIssue_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdMatIssue.RowCount > 1)
                {
                    //LblDelRow.Visible = true;
                }
                else
                {
                  //  LblDelRow.Visible = false;
                }
                if (Convert.ToString(GrdMatIssue.CurrentRow.Cells[0].Value) == "")
                {
                    GrdMatIssue.CurrentRow.Cells[9].ReadOnly = true;
                }
                else
                {
                    GrdMatIssue.CurrentRow.Cells[9].ReadOnly = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }   

        private void GrdMatIssue_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdMatIssue.RowCount > 1)
                {
               //     LblDelRow.Visible = true;
                }
                else
                {
                 //   LblDelRow.Visible = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdMatIssue_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdMatIssue, 0, 13);
                }
                if (e.KeyCode == Keys.F2)
                {
                    String JobCardNo, PartCode;
                    JobCardNo = Convert.ToString(GrdMatIssue.CurrentRow.Cells[0].Value);
                    PartCode = Convert.ToString(GrdMatIssue.CurrentRow.Cells[3].Value);
                    InnerDataDelF2(DtData1, JobCardNo, PartCode);
                    InnerDataDelF21(DtData2, JobCardNo, PartCode);
                    SW.STRowDelete(GrdMatIssue);
                }                
                SW.SWRowHeaderNo(GrdMatIssue);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdMatIssue_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdMatIssue);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        //private void calQty()
        //{
        //    Total = 0.00;
            
        //        for (int i = 0; i < GrdIssueItem.Rows.Count - 1; i++)
        //        {

        //            Total = Convert.ToDouble(GrdIssueItem.Rows[i].Cells[2].Value);
        //        }
          
           
        //}

        private void GrdMatIssue_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            Double Qty = 0, Matqty = 0, a = 0.00, b=0;

            if (GrdMatIssue.CurrentCell.ColumnIndex == 9)
            {
                if (Convert.ToString(GrdMatIssue.CurrentRow.Cells[0].Value.ToString()) != "")
                {
                    GB1.Visible = false;
                    GB2.Visible = false;
                    GB3.Visible = false;
                    GB5.Visible = false;
                    GBPic.Visible = false;
                    GB4.Visible = true;
                    TxtPartNo.Text = (Convert.ToString(GrdMatIssue.CurrentRow.Cells[0].Value));
                    TxtPartName.Text = (Convert.ToString(GrdMatIssue.CurrentRow.Cells[1].Value));
                    txtLength.Text = (Convert.ToString(GrdMatIssue.CurrentRow.Cells[4].Value));
                    TxtWidth.Text = (Convert.ToString(GrdMatIssue.CurrentRow.Cells[5].Value));
                    TxtThickness.Text = (Convert.ToString(GrdMatIssue.CurrentRow.Cells[6].Value));
                    Txtweight.Text = (Convert.ToString(GrdMatIssue.CurrentRow.Cells[8].Value));
                    TxtQty.Text = (Convert.ToString(GrdMatIssue.CurrentRow.Cells[2].Value));
                    txtMGrnno.Text = (Convert.ToString(GrdMatIssue.CurrentRow.Cells[11].Value));
                    TxtMitemcode.Text = (Convert.ToString(GrdMatIssue.CurrentRow.Cells[12].Value));
                    Qty = Convert.ToDouble(TxtQty.Text);
                    TxtStandard.Text = SW.SWGet_Name("Standard", "Tbl_ItemHd", "ItemCode", TxtPartNo.Text);
                    txtGrade.Text = SW.SWGet_Name("Grade", "Tbl_ItemHd", "ItemCode", TxtPartNo.Text);
                    txtStdname.Text = SW.SWGet_Name("StandardName", "Tbl_StandardMaster", "StandardCode", TxtStandard.Text);
                    txtGradename.Text = SW.SWGet_Name("GradeName", "Tbl_GradeMaster", "GradeCode", txtGrade.Text);                   
                    GrdIssueItem.Rows.Clear();
                    TxtComPonent.Clear();
                    TxtTotalWeight.Text = "0.00";
                    TxtDeviation.Text = "0.00";
                    TxtCutBit.Clear();
                    Txtscrap.Clear();
                    Txtscrapper.Clear();
                    TxtScrapCode.Clear();
                    TxtScrapItemName.Clear();
                    TxtScrapCode.Text = SW.SWGet_Name("ScrapItemCode", "ShearingLayoutScrapDt", "ItemCode", TxtPartNo.Text);
                    string scrap;
                    scrap = SW.SWGet_Name("LayoutNo", "Tbl_ShearingReqItem", "ItemCode", TxtPartNo.Text);
                    TxtScrapWeight.Text = "";
                    if (scrap != "")
                    {
                        TxtScrapCode.Text = SW.SWGet_Name("ScrapItemCode", "ShearingLayoutScrapDt", "ItemCode", TxtPartNo.Text);
                        a = Convert.ToDouble(SW.SWGet_Name("ScrapWeight", "ShearingLayoutScrapDt", "ItemCode", TxtPartNo.Text));
                        b = Convert.ToDouble(a * Qty);
                        TxtScrapWeight.Text = Convert.ToString(b);
                    }
                    //TxtScrapWeight.Clear();
                    InnerDataCheck(DtData2, "DtData2");
                    if (DtData2.Rows.Count >= 1 && Flag == false)
                    {
                        FillInnerGrid1(DtData2, "DtData2");
                        Flag = true;
                        WeightTotal();
                    }
                    InnerDataCheck(DtData1, "DtData1");
                    if (DtData1.Rows.Count >= 1 && Flag == false)
                    {
                        FillInnerGrid(DtData1, "DtData1");
                        Flag = true;
                        WeightTotal();
                        return;
                    }
                }

                DataTable Data = new DataTable();
                Data = BL.selectShearingProdEntry("shearinglayout", "", "", "", "", "", "", TxtReqNo.Text);
                if (Data.Rows.Count > 0)
                {
                    GrdIssueItem.Rows.Clear();
                    for (int i = 0; i < Data.Rows.Count; i++)
                    {
                        GrdIssueItem.Rows.Add();
                        GrdIssueItem.Rows[i].Cells[0].Value = Data.Rows[i]["MaterialCode"].ToString();
                        GrdIssueItem.Rows[i].Cells[1].Value = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", Data.Rows[i]["MaterialCode"].ToString());
                        GrdIssueItem.Rows[i].Cells[2].Value = SW.SWGet_Name("UOM", "Tbl_ItemHd", "ItemCode", Data.Rows[i]["MaterialCode"].ToString());
                        //String Qty1 = Convert.ToDouble(Qty);
                        GrdIssueItem.Rows[i].Cells[3].Value = Convert.ToDouble(Data.Rows[i]["Qty"].ToString()) * Qty;
                        Matqty = Convert.ToDouble(GrdIssueItem.Rows[i].Cells[3].Value);
                        GrdIssueItem.Rows[i].Cells[4].Value = Data.Rows[i]["Length"].ToString();
                        GrdIssueItem.Rows[i].Cells[5].Value = Data.Rows[i]["Width"].ToString();
                        GrdIssueItem.Rows[i].Cells[6].Value = Data.Rows[i]["Thickness"].ToString();
                        GrdIssueItem.Rows[i].Cells[7].Value = Matqty * Convert.ToDouble(SW.SWGet_Name("WeightQty", "Tbl_ItemHd", "ItemCode", Data.Rows[i]["MaterialCode"].ToString()));
                        //Double layout = 0.00; b = 0.00;
                        //layout = Convert.ToDouble(SW.SWGet_Name("ScrapWeight", "ShearingLayoutScrapDt", "ItemCode", Convert.ToString(Data.Rows[i]["MaterialCode"].ToString())));
                        //b = Convert.ToDouble(GrdMatIssue.CurrentRow.Cells[2].Value);
                        //TxtScrapWeight.Text = Convert.ToString(layout * b);
                        //GrdIssueItem.Rows[i].Cells[8].Value = Data.Rows[i]["Weight"].ToString();
                    }
                }
            
           
            }
        }


        private void InnerDataCheck(DataTable DataTab, String st)
        {
            try
            {

                    String str = null;
                    str = DataTab.ToString();
                    if (st == "DtData1")
                    {
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ((DataTab.Rows[inti]["ItemCode"].ToString() == TxtPartNo.Text))
                            {
                                Flag = false;
                                return;
                            }
                            else
                            {
                                Flag = true;
                            }
                        }
                    }
                    else if (st == "DtData2")
                    {
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ((DataTab.Rows[inti]["ItemCode"].ToString() == TxtPartNo.Text))
                            {
                                Flag = false;
                                return;
                            }
                            else
                            {
                                Flag = true;
                            }
                        }
                    }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void InnerReqDataDel(DataTable DT2)
        {
            try
            {
                String ReqNo = Convert.ToString(TxtIssueNo.Text);
                int j = 0;
                j = DT2.Rows.Count;

                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        String JobCardNo = Convert.ToString(GrdMatIssue.CurrentRow.Cells[0].Value);
                        String ItemCode = Convert.ToString(GrdMatIssue.CurrentRow.Cells[3].Value);

                        if ((DtDataReq.Rows[j - 1][0].ToString() == ReqNo && DtDataReq.Rows[j - 1][1].ToString() == JobCardNo) && DtDataReq.Rows[j - 1][2].ToString() == ItemCode)
                        {
                            DtDataReq.Rows.Remove(DtDataReq.Rows[j - 1]);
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


        private void FillInnerGrid(DataTable DataTab, string st)
        {
            try
            {
                if (GrdMatIssue.CurrentRow.Cells[0].Value.ToString() != string.Empty)
                {
                    string str = null;
                    str = DataTab.ToString();
                    if (st == "DtData1")
                    {
                        GrdIssueItem.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ((DtData1.Rows[inti]["EntryNo"].ToString() == TxtLocationCode.Text + TxtEntryNo.Text + "/" + TxtAccYear.Text.Trim()) && (DtData1.Rows[inti]["ItemCode"].ToString() == Convert.ToString(GrdMatIssue.CurrentRow.Cells[0].Value)) && (DtData1.Rows[inti]["MGrnno"].ToString() == Convert.ToString(txtMGrnno.Text)) && (DtData1.Rows[inti]["MItemcode"].ToString() == Convert.ToString(TxtMitemcode.Text)))
                            {
                                GrdIssueItem.Rows.Add();
                                GrdIssueItem.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["MaterialCode"].ToString();
                                GrdIssueItem.Rows[intr].Cells[1].Value = DataTab.Rows[inti]["MaterialName"].ToString();
                                GrdIssueItem.Rows[intr].Cells[2].Value = DataTab.Rows[inti]["UOM"].ToString();
                                GrdIssueItem.Rows[intr].Cells[3].Value = DataTab.Rows[inti]["ReqQty"].ToString();
                                GrdIssueItem.Rows[intr].Cells[4].Value = DataTab.Rows[inti]["Length"].ToString();
                                GrdIssueItem.Rows[intr].Cells[5].Value = DataTab.Rows[inti]["Width"].ToString();
                                GrdIssueItem.Rows[intr].Cells[6].Value = DataTab.Rows[inti]["Thickness"].ToString();
                                GrdIssueItem.Rows[intr].Cells[7].Value = DataTab.Rows[inti]["Weight"].ToString();
                                GrdIssueItem.Rows[intr].Cells[8].Value = DataTab.Rows[inti]["Scrapweightbom"].ToString();
                                GrdIssueItem.Rows[intr].Cells[9].Value = DataTab.Rows[inti]["StockType"].ToString();
                                GrdIssueItem.Rows[intr].Cells[10].Value = DataTab.Rows[inti]["LotNo"].ToString();
                                GrdIssueItem.Rows[intr].Cells[11].Value = DataTab.Rows[inti]["BarCode"].ToString();
                                GrdIssueItem.Rows[intr].Cells[12].Value = DataTab.Rows[inti]["MGrnno"].ToString();
                                GrdIssueItem.Rows[intr].Cells[13].Value = DataTab.Rows[inti]["MItemcode"].ToString();

                                intr += 1;
                            }
                        }
                        SW.SWRowHeaderNo(GrdIssueItem);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FillInnerGrid1(DataTable DataTab, string st)
        {
            try
            {
                if (GrdMatIssue.CurrentRow.Cells[0].Value.ToString() != string.Empty)
                {
                    string str = null;
                    str = DataTab.ToString();
                    if (st == "DtData2")
                    {
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ((DtData2.Rows[inti]["EntryNo"].ToString() == TxtLocationCode.Text + TxtEntryNo.Text + "/" + TxtAccYear.Text.Trim()) && (DtData2.Rows[inti]["ItemCode"].ToString() == Convert.ToString(GrdMatIssue.CurrentRow.Cells[0].Value)) && (DtData2.Rows[inti]["MGrnno"].ToString() == Convert.ToString(txtMGrnno.Text)) && (DtData2.Rows[inti]["MItemcode"].ToString() == Convert.ToString(TxtMitemcode.Text)))
                            {
                                TxtScrapCode.Text = DataTab.Rows[inti]["ScrapItemCode"].ToString();
                                TxtScrapItemName.Text = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", TxtScrapCode.Text);
                                TxtScrapWeight.Text = DataTab.Rows[inti]["ScrapWeight"].ToString();
                                TxtDeviation.Text = DataTab.Rows[inti]["Deviation"].ToString();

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

        private void InnerDataDel(DataTable DT1)
        {
            try
            {
                String EntryNo = Convert.ToString(TxtLocationCode.Text + TxtEntryNo.Text + "/" + TxtAccYear.Text);
                String MGrnno = Convert.ToString(txtMGrnno.Text);
                String MItemcode = Convert.ToString(TxtMitemcode.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        String PartCode = Convert.ToString(GrdMatIssue.CurrentRow.Cells[0].Value);

                        if ((DtData1.Rows[j - 1][0].ToString() == EntryNo) && DtData1.Rows[j - 1][1].ToString() == PartCode && DtData1.Rows[j - 1]["MGrnno"].ToString() == MGrnno && DtData1.Rows[j - 1]["MItemcode"].ToString() == MItemcode)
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

        private void InnerDataDel1(DataTable DT1)
        {
            try
            {
                String EntryNo = Convert.ToString(TxtLocationCode.Text + TxtEntryNo.Text + "/" + TxtAccYear.Text);
                String MGrnno = Convert.ToString(txtMGrnno.Text);
                String MItemcode = Convert.ToString(TxtMitemcode.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        String PartCode = Convert.ToString(GrdMatIssue.CurrentRow.Cells[0].Value);

                        if ((DtData2.Rows[j - 1][0].ToString() == EntryNo) && DtData2.Rows[j - 1][1].ToString() == PartCode && DtData2.Rows[j - 1]["MGrnno"].ToString() == MGrnno && DtData2.Rows[j - 1]["MItemcode"].ToString() == MItemcode)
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

        private void InnerDataDelF2(DataTable DT1, String JobCardNo, String PartCode)
        {
            try
            {
                String VntIssueNo = Convert.ToString(TxtLocationCode.Text + TxtEntryNo.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData1.Rows[j - 1][0].ToString() == VntIssueNo) && (DtData1.Rows[j - 1][1].ToString() == PartCode))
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

        private void InnerDataDelF21(DataTable DT1, String JobCardNo, String PartCode)
        {
            try
            {
                String VntIssueNo = Convert.ToString(TxtLocationCode.Text + TxtEntryNo.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData2.Rows[j - 1][0].ToString() == VntIssueNo) && (DtData2.Rows[j - 1][1].ToString() == PartCode))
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

        private void BtnOk_Click(object sender, EventArgs e)
        {
            try
            {
                //OuterLot();
                //InnerLot();

                if(GrdIssueItem.Rows.Count >0)
                {
                    for (int j = 0; j < GrdIssueItem.Rows.Count-1;j++ )
                    {
                        if (Convert.ToString(GrdIssueItem.Rows[j].Cells[9].Value) == "Component" && Convert.ToString(GrdIssueItem.Rows[j].Cells[11].Value) != "")
                        {
                            //if (Convert.ToString(GrdIssueItem.Rows[j].Cells[10].Value) == "")
                            //{
                            //    MessageBox.Show("Lot Number Should not be Empty");
                            //    GrdIssueItem.Rows[j].Cells[10].Selected = true;
                            //    return;
                            //}
                        }
                    }
                }
                if (SW.SWGridValidate(GrdIssueItem))
                {
                    WeightTotal();
                    if (Convert.ToDouble(Txtweight.Text) != Convert.ToDouble(TxtTotalWeight.Text))
                    {
                        MessageBox.Show("Weight Mismatched", SW.strCompanyName);
                        return;
                    }
                    InnerDataDel(DtData1);
                    InnerDataDel1(DtData2);
                    string com = TxtLocationCode.Text + TxtEntryNo.Text + "/" + MdlAuto.StrAccYear;
                    //string BarCode;
                  //  BarCode = Convert.ToString("R" + TxtLocationCode.Text + "" + TxtEntryNo.Text + "" + TxtAccYear.Text.Substring(7, 2));
             
                    for (int i = 0; i < GrdIssueItem.Rows.Count - 1; i++)
                    {
                        DRow1 = DtData1.NewRow();
                        DRow1["EntryNo"] = Convert.ToString(com);
                        DRow1["ItemCode"] = GrdMatIssue.CurrentRow.Cells[0].Value;
                        DRow1["IssueQty"] = GrdMatIssue.CurrentRow.Cells[2].Value;
                        DRow1["MaterialCode"] = GrdIssueItem.Rows[i].Cells[0].Value;
                        DRow1["MaterialName"] = GrdIssueItem.Rows[i].Cells[1].Value;
                        DRow1["UOM"] = GrdIssueItem.Rows[i].Cells[2].Value;
                        DRow1["ReqQty"] = GrdIssueItem.Rows[i].Cells[3].Value;
                        DRow1["Length"] = GrdIssueItem.Rows[i].Cells[4].Value;
                        DRow1["Width"] = GrdIssueItem.Rows[i].Cells[5].Value;
                        DRow1["Thickness"] = GrdIssueItem.Rows[i].Cells[6].Value;
                        DRow1["Weight"] = GrdIssueItem.Rows[i].Cells[7].Value;
                        DRow1["Scrapweightbom"] = GrdIssueItem.Rows[i].Cells[8].Value;
                        DRow1["StockType"] = GrdIssueItem.Rows[i].Cells[9].Value;
                        DRow1["LotNo"] = GrdIssueItem.Rows[i].Cells[10].Value;
                        DRow1["BarCode"] = GrdIssueItem.Rows[i].Cells[11].Value;
                        DRow1["MGrnno"] = txtMGrnno.Text;
                        DRow1["MItemcode"] = TxtMitemcode.Text;
                       

                        //if (Convert.ToDouble(GrdIssueItem.Rows[i].Cells[12].Value) > 0)
                        //{
                        //    DRow1["NCPB"] = GrdIssueItem.Rows[i].Cells[12].Value;
                        //}
                        //else
                        //{
                        //    DRow1["NCPB"] = 0.00;
                        //}
                        DRow1["RowNo"] = Convert.ToInt16(GrdMatIssue.CurrentRow.Index + 1);
                        DRow1["SLNO"] = Convert.ToInt32(i) + 1;
                        DtData1.Rows.Add(DRow1);
                        DtAllocate1 = DtData1;
                    }
                    //if (TxtScrapCode.Text != "")
                    {
                        DRow2 = DtData2.NewRow();
                        DRow2["EntryNo"] = Convert.ToString(com);
                        DRow2["ItemCode"] = GrdMatIssue.CurrentRow.Cells[0].Value;
                        DRow2["ScrapItemCode"] = TxtScrapCode.Text ;
                        DRow2["ScrapWeight"] = TxtScrapWeight.Text == "" ? "0.00" : TxtScrapWeight.Text;
                        DRow2["Deviation"] = TxtDeviation.Text == "" ? "0.00" : TxtDeviation.Text;
                        DRow2["ComponentWeight"] = TxtComPonent.Text == "" ? "0.00" : TxtComPonent.Text;
                        DRow2["CutBitWeight"] = TxtCutBit.Text == "" ? "0.00" : TxtCutBit.Text;
                        DRow2["ScrapPer"] = Txtscrapper.Text == "" ? "0.00" : Txtscrapper.Text;
                        DRow2["TotalWeight"] = TxtTotalWeight.Text == "" ? "0.00" : TxtTotalWeight.Text;
                        DRow2["MGrnno"] = txtMGrnno.Text;
                        DRow2["MItemcode"] = TxtMitemcode.Text;
                       
                        DRow2["PType"] = "Shearing Prod Entry";
                        DtData2.Rows.Add(DRow2);
                        DtAllocate2 = DtData2;
                    }
                    //OuterLot();

                    GB1.Visible = true;
                    GB2.Visible = true;
                    GB3.Visible = true;
                    GB5.Visible = true;
                    GBPic.Visible = true;
                    GB4.Visible = false;

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void WeightTotal()
        {
            double Weight = 0.00,Component=0.00,CutBit=0.00,Scrap=0.00,Scrapbom=0.00;
            for (int i = 0; i < GrdIssueItem.Rows.Count - 1; i++)
            {
                Weight += Convert.ToDouble(GrdIssueItem.Rows[i].Cells[7].Value);
                if (Convert.ToString(GrdIssueItem.Rows[i].Cells[9].Value) == "Component")
                {
                    Component += Convert.ToDouble(GrdIssueItem.Rows[i].Cells[7].Value);
                }
                else if (Convert.ToString(GrdIssueItem.Rows[i].Cells[9].Value) == "Cut Bit")
                {
                    CutBit += Convert.ToDouble(GrdIssueItem.Rows[i].Cells[7].Value);
                }
                else if (Convert.ToString(GrdIssueItem.Rows[i].Cells[9].Value) == "Scrap")
                {
                    Scrap += Convert.ToDouble(GrdIssueItem.Rows[i].Cells[7].Value);
                }

                Scrapbom += Convert.ToDouble(GrdIssueItem.Rows[i].Cells[8].Value);
            }

            if (TxtScrapWeight.Text == "")
            {
                TxtScrapWeight.Text = "0.00";
            }
            if (TxtDeviation.Text == "")
            {
                TxtDeviation.Text = "0.00";
            }

            TxtTotalWeight.Text =Convert.ToDouble(Weight + Convert.ToDouble(TxtScrapWeight.Text) + Convert.ToDouble(TxtDeviation.Text)).ToString("0.00000");
            TxtBalance.Text = Convert.ToDouble(Convert.ToDouble(Txtweight.Text) - (Weight + Convert.ToDouble(TxtScrapWeight.Text) + Convert.ToDouble(TxtDeviation.Text))).ToString("0.00000");
            TxtComPonent.Text = Component.ToString();
            TxtCutBit.Text = CutBit.ToString();

          //  Txtscrap.Text = Convert.ToDouble(Scrap + Scrapbom+Convert.ToDouble(TxtScrapWeight.Text)).ToString() ;
           // string m = Convert.ToDouble( Scrapbom + ((Convert.ToDouble(TxtScrapWeight.Text))-Scrapbom)).ToString();
            Txtscrap.Text = Convert.ToDouble(Scrapbom + ((Convert.ToDouble(TxtScrapWeight.Text)) - Scrapbom)).ToString();
            Scrap = Convert.ToDouble(Txtscrap.Text);
            if ((Scrap ) > 0)
            {
                Txtscrapper.Text = Math.Round((Scrap / (Component + CutBit)) * 100, 2).ToString() ;
            }






















            if (Convert.ToDouble(Txtweight.Text) != Convert.ToDouble(TxtTotalWeight.Text))
            {
                TxtTotalWeight.BackColor = Color.Red;
            }
            else
            {
                TxtTotalWeight.BackColor = Color.Green;
            }
            ScrapCalculation();
        }

        private void BtnInnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                LblHelp.Visible = false;
                LblDate.Visible = false;
                //LblDelRow.Visible = false;
                GrdIssueItem.Rows.Clear();
                GB1.Visible = true;
                GB2.Visible = true;
                GB3.Visible = true;
                GB5.Visible = true;
                GBPic.Visible = true;
                GB4.Visible = false;
                DtData2.Clear();
                GrdIssueItem.Rows.Clear();
                DtAllocate2.Clear();
                //LotCount = 1;
                OuterLot();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdIssueItem_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            if (Convert.ToDouble(GrdIssueItem.CurrentRow.Cells[3].Value) > 0)
            {
                //string s = SW.SWGet_Name("NCPB", "ViewBomAlternateItemRMConv", "MaterialCode", Convert.ToString(GrdIssueItem.CurrentRow.Cells[0].Value));
                //if (s == "") s = "0";
                //z = Convert.ToDouble(s);
                //double Qty = z * Convert.ToDouble(GrdIssueItem.CurrentRow.Cells[3].Value);
                //GrdIssueItem.CurrentRow.Cells[12].Value = Qty.ToString();
            }
            BarCodeRequired();
            //LotNoRequired();
        }
        public void LotNoRequired()
        {
            //if (SW.SWGridCheckReapted(GrdIssueItem,Convert.ToString(GrdIssueItem.CurrentRow.Cells[10].Value), 10)==false)
            //{
            //    MessageBox.Show("Lot No Already Exists", SW.strCompanyName);
            //    return;
            //}
          //if (GrdIssueItem.Rows.Count > 0)
          //  {

          //      for (int i = 0; i < GrdIssueItem.Rows.Count - 1; i++)
          //      {
          //          string s = Convert.ToString(GrdIssueItem.CurrentRow.Cells[10].Value);
          //          if (Convert.ToString(GrdIssueItem.CurrentRow.Cells[10].Value) != "")
          //          {
          //              if (Convert.ToString(GrdIssueItem.Rows[i].Cells[10].Value) == s)
          //              {
          //                  MessageBox.Show("LotNo Already Exists");
          //                  return;
          //              }

          //              else
          //              {
          //                  Convert.ToString(GrdIssueItem.CurrentRow.Cells[10].Value);
          //              }
          //          }

          //      }
          //  }

        }

        private void GrdIssueItem_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            if (Convert.ToDouble(GrdIssueItem.CurrentRow.Cells[3].Value) > 0)
            {
                string strNCPB = "";
                strNCPB = SW.SWGet_Name("NCPB", "ViewBomAlternateItemRMConv", "MaterialCode", Convert.ToString(TxtPartNo.Text));
                if (strNCPB != "")
                {
                    z = Convert.ToDouble(strNCPB);
                    double Qty = z * Convert.ToDouble(GrdIssueItem.CurrentRow.Cells[3].Value);
                    GrdIssueItem.CurrentRow.Cells[12].Value = Qty.ToString();
                }
                // z = Convert.ToDouble(SW.SWGet_Name("NCPB", "Tbl_BomDt", "MaterialCode", Convert.ToString(GrdIssueItem.CurrentRow.Cells[0].Value)));
               
            }

           // LotNoRequired();
            BarCodeRequired();
        }

        private void GrdIssueItem_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode;
                if (GrdIssueItem.CurrentCell.ColumnIndex == 0)
                {

                     keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {

                        if (Convert.ToString(GrdIssueItem.CurrentRow.Cells[9].Value) == "RM")
                        {
                            //GrdIssueItem.CurrentRow.Cells[0].Value = TxtPartNo.Text;
                            //GrdIssueItem.CurrentRow.Cells[1].Value = TxtPartName.Text;
                            Callsearch("RMCOVERSION");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RmConversionDB");
                            FrmV.ShowDialog(this);
                        }
                        else
                        {
                            Callsearch("InnerItem");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RmConversionDB");
                            FrmV.ShowDialog(this);
                        }
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }

                 keyCode = (int)Keys.F2;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    
                    
                    //if (GrdIssueItem.CurrentCell.ColumnIndex==7)
                    //{
                    //    GrdIssueItem.CurrentCell = GrdIssueItem[7, GrdIssueItem.CurrentRow.Index + 1];
                    //}
                    //else
                    //{
                        SW.SWGridLastColRowGen(GrdIssueItem, 0, 13);
                        
                   // }
                }
                if ((int)e.KeyCode == keyCode)
                {
                    if (GrdIssueItem.Rows.Count > 0)
                    {
                        String JobCardNo, PartCode;
                        JobCardNo = Convert.ToString(GrdMatIssue.CurrentRow.Cells[0].Value);
                        PartCode = Convert.ToString(GrdMatIssue.CurrentRow.Cells[3].Value);
                        SW.STRowDelete(GrdIssueItem);
                        InnerDataDelF2(DtData1, JobCardNo, PartCode);
                        InnerDataDelF21(DtData2, JobCardNo, PartCode);
                        ScrapCalculation();
                    }
                }
              
                SW.SWRowHeaderNo(GrdIssueItem);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdIssueItem_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdIssueItem);
                
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void Dtp2_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtIssueDt.Text != "")
                {
                    if (SW.EntryDtChkGrt("Requisition Date", Convert.ToDateTime(TxtEntryDt.Text), Convert.ToDateTime(TxtIssueDt.Text), "Issue Date") == false)
                    {
                        TxtIssueDt.Text = "";
                        TxtIssueDt.Focus();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmMatIssue_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                DataTable Dt1 = new DataTable();
                Dt1 = BL.insertMachineStart(MacCode, "", MdlAuto.StrAccYear, MdlAuto.StrUserName, "End");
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
                e.Cancel = true;
                SW.SetFunctionalrights("Production", "Shearing Production Entry");
                SW.SWCallSave(this, "EXIT");
                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private bool ChkInnerGridQty(DataTable DataTab)
        {
            string Itemcode, ItemName, RetItmeCode;
            Double RecQty = 0, Qty = 0;
            bool StrFlag = true;
            try
            {
                for (int i = 0; i < GrdMatIssue.Rows.Count - 1; i++)
                {
                        Itemcode = Convert.ToString(GrdIssueItem.Rows[i].Cells[0].Value);
                        ItemName = Convert.ToString(GrdIssueItem.Rows[i].Cells[1].Value);
                        StrFlag = true;
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ((DtData1.Rows[inti]["EntryNo"].ToString() == TxtLocationCode.Text + TxtEntryNo.Text + "/" + TxtAccYear.Text.Trim()) && 
                                (DtData1.Rows[inti]["ItemCode"].ToString() == Convert.ToString(GrdMatIssue.Rows[i].Cells[0].Value)) 
                                )
                            {
                                Qty = Convert.ToDouble(DataTab.Rows[inti]["IssueQty"].ToString());
                                intr += 1;
                            }
                        }
                        if (Qty == 0)
                        {
                            MessageBox.Show("Inner Quantity Mismatch in Row No::" + (i + 1), SW.strCompanyName);
                            StrFlag = false;
                            goto End;
                        }
                        Qty = 0;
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
                    if (SW.ChkRepeatData("ShearingProdEntryHd", "EntryNo", TxtLocationCode.Text + TxtEntryNo.Text + "/" + TxtAccYear.Text))
                    {
                        StrAction = "Save";
                    }
                }
                else
                {
                    StrAction = "Update";

                    if (MdlAuto.StrUpate == "0")
                    {
                        MessageBox.Show("Update Not Allowed", SW.strCompanyName);
                        return;
                    }
                    StrAction = "Update";
                   
                }
                if (SW.ChkReverseData("This Item ", "Tbl_InpInspHd", "ProdNo", TxtLocationCode.Text + TxtEntryNo.Text + "/" + TxtAccYear.Text, "", "", "Inprocess Inspection") == false)
                {
                    return;
                }
                if (SW.ValidateForm(this))
                {
                    if (SW.SWGridValidate(GrdMatIssue))
                    {
                        if (ChkInnerGridQty(DtData1) == false)
                        {
                            return;
                        }
                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {

                            ChangeRecord(StrAction);
                        }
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

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    SW.SetFunctionalrights("Production", "Shearing Production Entry");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    DtData1.Rows.Clear();
                    GrdIssueItem.Rows.Clear();
                    GrdMatIssue.Rows.Clear();
                    SW.SWCntrlsClear(this);                               
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                    TxtIssueNo.Focus();

                    TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                    TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                    {
                        TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                    }
                  //  FillGrid();
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    CodeGenNew();
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSGrnNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (!String.IsNullOrEmpty(TxtSLocCode.Text))
                {
                    Callsearch("EntryNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RmConversionDB");
                    FrmV.Show(this);
                }
                else
                {
                    MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSGrnNo_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtSEntryNo, lblEdit, 0);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSGrnNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (!String.IsNullOrEmpty(TxtSLocCode.Text))
                {
                    if (e.KeyCode != Keys.Escape)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("EntryNo");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RmConversionDB");
                            FrmV.Show(this);
                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                            e.Handled = true;
                        }
                    }
                }
                else
                {
                    MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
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

        private void TxtSGrnNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (!String.IsNullOrEmpty(TxtSLocCode.Text))
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("EntryNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RmConversionDB");
                        FrmV.Show(this);
                    }
                }
                else
                {
                    MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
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

        private void TxtSGrnNo_Leave(object sender, EventArgs e)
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

        private void TxtSGrnNo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                //FillGrid();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdOperation_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdOperation.CurrentRow.Cells["EntryNo"].Value) != "" &&  Convert.ToString(GrdOperation.CurrentRow.Cells["EntryNo"].Value) != null)
                {
                    if (GrdOperation.CurrentCell.ColumnIndex == 5)
                    {
                        SW.SetFunctionalrights("Production", "Shearing Production Entry");
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        TxtLocationCode.Text = (Convert.ToString(GrdOperation.CurrentRow.Cells["LocationCode"].Value));
                        TxtLocationName.Text = (Convert.ToString(GrdOperation.CurrentRow.Cells["LocationName"].Value));
                        string sp = (Convert.ToString(GrdOperation.CurrentRow.Cells["EntryNo"].Value));
                        string[] sps;
                        sps = sp.Split("/".ToCharArray());
                        TxtEntryNo.Text = sps[0].ToString().Substring(Convert.ToUInt16(TxtLocationCode.Text.ToString().Length));
                        TxtAccYear.Text = sps[1];
                        TxtIssueNo.Text = Convert.ToString(GrdOperation.CurrentRow.Cells["IssueNo"].Value);
                        DisplayHeaderTable(Convert.ToString(GrdOperation.CurrentRow.Cells["EntryNo"].Value));
                        DisplayDtTable(Convert.ToString(GrdOperation.CurrentRow.Cells["EntryNo"].Value));
                        DisplayInnerTable(Convert.ToString(GrdOperation.CurrentRow.Cells["EntryNo"].Value));
                        TbMatIssue.SelectedTab = Add;
                        SW.SWFormButtonStatus(this, "Update");
                        TbMatIssue.Focus();
                    }
                    else if (GrdOperation.CurrentCell.ColumnIndex == 6)
                    {
                        SW.SetFunctionalrights("Production", "Shearing Production Entry");

                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete Not Allowed", SW.strCompanyName);
                            return;
                        }
                        if (SW.ChkReverseData("This Item ", "Tbl_InpInspHd", "ProdNo", Convert.ToString(GrdOperation.CurrentRow.Cells["EntryNo"].Value), "", "", "Inprocess Inspection") == false)
                        {
                            return;
                        }
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.selectShearingProdEntry("Delete", "", Convert.ToString(GrdOperation.CurrentRow.Cells["LocationCode"].Value), Convert.ToString(GrdOperation.CurrentRow.Cells["EntryNo"].Value), "", "", Convert.ToString(GrdOperation.CurrentRow.Cells["IssueNo"].Value),"");
                            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                            if (StrDeleteErrorResult == "547")
                            {
                                MessageBox.Show("Referance Key Error", SW.strCompanyName);
                            }
                            else if (StrDeleteErrorResult == "No Error")
                            {
                                MessageBox.Show( DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                FillGrid();
                            }
                            else
                            {
                                MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                            }
                           // GetBarCount();
                        }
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

        private void GrdOperation_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdOperation);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdOperation_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdOperation);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmMatIssue_Activated(object sender, EventArgs e)
        {
            String Temp = "";
            Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsSales", "Parent", "PrdEntry", "MenuName", "Update", "Count", "2", "UserName", MdlAuto.StrUserName, "", "");
            if (Temp == "")
            {
                MdlAuto.StrUpate = "0";
            }
            else
            {
                MdlAuto.StrUpate = "1";
            }
            String Temp1 = "";
            Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsSales", "Parent", "PrdEntry", "MenuName", "Delete", "Count", "2", "UserName", MdlAuto.StrUserName, "", "");
            if (Temp1 == "")
            {
                MdlAuto.StrDelete = "0";
            }
            else
            {
                MdlAuto.StrDelete = "1";
            }
        }

        private void TbMatIssue_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbMatIssue.SelectedTab.Text == "Edit")
                {
                    DtData1.Rows.Clear();
                    GrdIssueItem.Rows.Clear();
                    GrdMatIssue.Rows.Clear();
                    SW.SWCntrlsClear(this);                  
                    StrAction = "Save";
                    TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                    TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                    {
                        TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                    }
                    FillGrid1();
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    CodeGenNew();
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        DtData1.Rows.Clear();
                        DtData1.Rows.Clear();
                        GrdIssueItem.Rows.Clear();
                        GrdMatIssue.Rows.Clear();
                        SW.SWCntrlsClear(this);                       
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                        CodeGenNew();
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

        private void TxtJobCardNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtJobCardDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPartNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPartName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtIssno_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdMatIssue_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdMatIssue);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdIssueItem_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdIssueItem);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtUnit_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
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
                TxtSItemCode.Clear();
                TxtSItemName.Clear();
                TxtSLocCode.Clear();
                TxtSLocName.Clear();
                TxtSIssueNo.Clear();
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                }
                FillGrid1();
                TxtSEntryNo.Focus();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }           
        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                //if (BtnSubmit.Text == "&Submit")
                //{
                //    Callsearch("Location");
                //    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RmConversionDB");
                //    FrmV.Show(this);
                //    CodeGenNew();
                //}
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void TxtLocationCode_Enter(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    LblHp.Visible = true;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    LblHp.Visible = false;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if ((BtnSubmit.Text == "&Submit") && e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ShearingProdEntry");
                        FrmV.Show(this);
                        CodeGenNew();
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

        private void TxtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                //if ((BtnSubmit.Text == "&Submit") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                //{
                //    Callsearch("Location");
                //    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RmConversionDB");
                //    FrmV.Show(this);
                //    e.Handled = true;
                //    CodeGenNew();
                //}
                //e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_TextChanged(object sender, EventArgs e)
        {
            try
            {
                CodeGenNew();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_Validated(object sender, EventArgs e)
        {
            try
            {
                CodeGenNew();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }


        private bool ChkInnerQty()
        {

            bool ChkQty = true;

            DataTable DTMain = new DataTable();
            DataRow DRow1;

            DTMain.Columns.Add(new DataColumn("ItemCode", typeof(string)));
            DTMain.Columns.Add(new DataColumn("ReceivedQty", typeof(double)));


            for (int i = 0; i < GrdMatIssue.RowCount - 1; i++)
            {
                DRow1 = DTMain.NewRow();
                DRow1["ItemCode"] = Convert.ToString(GrdMatIssue.Rows[i].Cells[0].Value);
                DRow1["ReceivedQty"] = "0.0";
                DTMain.Rows.Add(DRow1);
            }


            DataTable DT = new DataTable();
            DT = BL.MatReqselectPending("InnerChk", "", "", "", TxtLocationCode.Text, DTMain, DtData1,"","");

            int row = DT.Rows.Count;
            if (row > 0)
            {
                if (Convert.ToString(DT.Rows[0]["Result"]) == "OK")
                {
                    ChkQty = true;
                }
                else
                {
                    MessageBox.Show("" + Convert.ToString(DT.Rows[0]["Result"]) + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    ChkQty = false;
                }
            }
             

            DTMain.Rows.Clear();
            return ChkQty;
        }



        private bool ChkInnerStockQty()
        {

            bool ChkInnerStockQty = true;

             DataTable DT = new DataTable();
             DT = BL.MatIssInnerStock("InnerChk",Convert.ToString(TxtLocationCode.Text + TxtEntryNo.Text + "/" + TxtAccYear.Text), "", "", TxtLocationCode.Text, DtData1, DtData1);

            int row = DT.Rows.Count;
            if (row > 0)
            {
                if (Convert.ToString(DT.Rows[0]["Result"]) == "OK")
                {
                    ChkInnerStockQty = true;
                }
                else
                {
                    MessageBox.Show("" + Convert.ToString(DT.Rows[0]["Result"]) + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    ChkInnerStockQty = false;
                }
            }
            return ChkInnerStockQty;
        }

        private void TxtSLocCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SLocation");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RmConversionDB");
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
            try
            {
                SW.VisibleF1Hlp(TxtSLocName, lblEdit, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void TxtSLocCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("SLocation");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RmConversionDB");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RmConversionDB");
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
            lblEdit.Visible = false;
        }

        private void TxtSLocCode_TextChanged(object sender, EventArgs e)
        {
          ///  FillGrid();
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

        private void TxtFrom_TextChanged(object sender, EventArgs e)
        {
            //FillGrid();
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

        private void TxtTo_TextChanged(object sender, EventArgs e)
        {
            //FillGrid();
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

        private void DTP6_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtTo.Text = Convert.ToDateTime(DTP6.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSItemName_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtSItemName, lblEdit, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void TxtSItemName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (!String.IsNullOrEmpty(TxtSLocCode.Text))
                {
                    Callsearch("SItem");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RmConversionDB");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void TxtSItemName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (!String.IsNullOrEmpty(TxtSLocCode.Text))
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("SItem");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RmConversionDB");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }
                else
                {
                    MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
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

        private void TxtSItemName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (!String.IsNullOrEmpty(TxtSLocCode.Text))
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("SItem");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RmConversionDB");
                        FrmV.ShowDialog(this);
                        e.Handled = true;
                    }
                }
                else
                {
                    MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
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

        private void TxtSItemName_Leave(object sender, EventArgs e)
        {
            lblEdit.Visible = false;
        }

        private void TxtSItemName_TextChanged(object sender, EventArgs e)
        {
            //FillGrid();
        }

        private void TxtSJobCard_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (!String.IsNullOrEmpty(TxtSLocCode.Text))
                {
                    Callsearch("SIssueNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RmConversionDB");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void TxtSJobCard_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtSIssueNo, lblEdit, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void TxtSJobCard_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (!String.IsNullOrEmpty(TxtSLocCode.Text))
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("SIssueNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RmConversionDB");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }
                else
                {
                    MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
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

        private void TxtSJobCard_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (!String.IsNullOrEmpty(TxtSLocCode.Text))
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("SIssueNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RmConversionDB");
                        FrmV.ShowDialog(this);
                        e.Handled = true;
                    }
                }
                else
                {
                    MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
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

        private void TxtSJobCard_Leave(object sender, EventArgs e)
        {
            lblEdit.Visible = false;
        }

        private void TxtSJobCard_TextChanged(object sender, EventArgs e)
        {
            //FillGrid();
        }

        private void BtnOk_KeyUp(object sender, KeyEventArgs e)
        {

        }

        private void GrdMatIssue_MouseClick(object sender, MouseEventArgs e)
        {

        }
        
        public void BarCodeRequired()
        {
            string a = SW.SWGet_Name("LotNoRequired", "Tbl_ItemHd", "ItemCode", Convert.ToString(GrdIssueItem.CurrentRow.Cells[0].Value));
            if (a == "Yes" && (Convert.ToString(GrdIssueItem.CurrentRow.Cells[9].Value) == "Component"))
            //if (Convert.ToString(GrdIssueItem.CurrentRow.Cells[9].Value) == "Component")
            {
                GrdIssueItem.CurrentRow.Cells[10].ReadOnly = false;
                GrdIssueItem.CurrentRow.Cells[11].ReadOnly = true;
            }
            else if(Convert.ToString(GrdIssueItem.CurrentRow.Cells[9].Value) == "RM")
            {
                 GrdIssueItem.CurrentRow.Cells[10].ReadOnly = true;
                GrdIssueItem.CurrentRow.Cells[11].ReadOnly = false;
            }
            else 
            {
                GrdIssueItem.CurrentRow.Cells[10].ReadOnly = true;
                GrdIssueItem.CurrentRow.Cells[11].ReadOnly = true;
            }


        }

        private void TxtAccYear_TextChanged(object sender, EventArgs e)
        {

        }

        private void GrdIssueItem_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            if (GrdIssueItem.CurrentCell.ColumnIndex == 0)
            {
                if (Convert.ToString(GrdIssueItem.CurrentRow.Cells[9].Value) == "RM")
                {
                    //GrdIssueItem.CurrentRow.Cells[0].Value = TxtPartNo.Text;
                    //GrdIssueItem.CurrentRow.Cells[1].Value = TxtPartName.Text;
                    Callsearch("RMCOVERSION");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RmConversionDB");
                    FrmV.ShowDialog(this);
                    
                }
                else
                {
                    Callsearch("InnerItem");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RmConversionDB");
                    FrmV.ShowDialog(this);
                }
                
            }
        }

        private void GrdIssueItem_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (GrdIssueItem.CurrentCell.ColumnIndex == 0)
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (Convert.ToString(GrdIssueItem.CurrentRow.Cells[9].Value) == "RM")
                    {
                        //GrdIssueItem.CurrentRow.Cells[0].Value = TxtPartNo.Text;
                        //GrdIssueItem.CurrentRow.Cells[1].Value = TxtPartName.Text;
                        Callsearch("RMCOVERSION");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RmConversionDB");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        Callsearch("InnerItem");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RmConversionDB");
                        FrmV.ShowDialog(this);
                        e.Handled = true;
                    }
                }
                e.Handled = true;
            
            }
        }

        private void button1_Click(object sender, EventArgs e)
        {
            FillGrid();
        }

        private void WeightCal()
        {
            double weight = 0.00, IssQty = 0.00, Area = 0.00, Density = 0.00;
            string Uom;
            if (Convert.ToString(GrdIssueItem.CurrentRow.Cells[9].Value) != "Scrap")
            {
                if (Convert.ToDouble(GrdIssueItem.CurrentRow.Cells[4].Value) > 0 && Convert.ToDouble(GrdIssueItem.CurrentRow.Cells[5].Value) > 0 && Convert.ToDouble(GrdIssueItem.CurrentRow.Cells[6].Value) > 0)
                {
                    Density = Convert.ToDouble(SW.SWGet_Name("Density", "Tbl_ItemHd", "ItemCode", TxtPartNo.Text));
                  //  weight = (Convert.ToDouble(GrdIssueItem.CurrentRow.Cells[4].Value.ToString()) * Convert.ToDouble(GrdIssueItem.CurrentRow.Cells[5].Value.ToString()) * Convert.ToDouble(GrdIssueItem.CurrentRow.Cells[6].Value.ToString()) * Density) / 1000000;
                    //GrdIssueItem.CurrentRow.Cells[8].Value = weight.ToString();
                    if (Convert.ToString(GrdIssueItem.CurrentRow.Cells[3].Value) == "")
                    {
                        GrdIssueItem.CurrentRow.Cells[3].Value = "0.00";
                    }
                    IssQty = Convert.ToDouble(GrdIssueItem.CurrentRow.Cells[3].Value);
                    //Area = ((Length * Width * Thickness * Density)/1000000) * IssQty;
                    SW.MaterialWeightCalculation(Convert.ToString(GrdIssueItem.CurrentRow.Cells[0].Value), Convert.ToDouble(Density), Convert.ToString(GrdIssueItem.CurrentRow.Cells[4].Value), Convert.ToString(GrdIssueItem.CurrentRow.Cells[5].Value), Convert.ToString(GrdIssueItem.CurrentRow.Cells[6].Value), out weight);
                    Area = weight * IssQty;

                    GrdIssueItem.CurrentRow.Cells[7].Value = Area;
                    string s = SW.SWGet_NameTwo("scrapper", "Tbl_BOMDt", "PartCode", TxtPartNo.Text, "MaterialCode", Convert.ToString(GrdIssueItem.CurrentRow.Cells[0].Value));
                    if (s == "" || s == null)
                    {
                        s = "0.00";
                    }
                    else
                    {

                    }
                    Area = Convert.ToDouble(s);
                   // Area =Convert.ToDouble(SW.SWGet_NameTwo("scrapper", "Tbl_BOMDt", "PartCode", TxtPartNo.Text, "MaterialCode", Convert.ToString(GrdIssueItem.CurrentRow.Cells[0].Value)));
                    GrdIssueItem.CurrentRow.Cells[8].Value = Area * IssQty;
                }
                else
                {
                    string data="0.00";
                    string ItemCode = Convert.ToString(GrdIssueItem.CurrentRow.Cells[0].Value);
                    if (SW.SWGet_Name("ItemShape", "Tbl_ItemHd", "ItemCode", ItemCode) == "Profilling Component")
                    {
                        data = SW.SWGet_Name("WeightQty", "Tbl_ItemHd", "ItemCode", ItemCode);
                        if (string.IsNullOrEmpty(data))
                        {
                            data = "0.00";
                        }
                    }
                    else
                    {
                        data = SW.SWGet_Name("FGWeight", "tbl_bomdt", "PartCode", ItemCode);
                        if (string.IsNullOrEmpty(data))
                        {
                            data = "0.00";
                        }
                    }
                    weight = Convert.ToDouble(data);
                    if (Convert.ToString(GrdIssueItem.CurrentRow.Cells[3].Value) == "")
                    {
                        GrdIssueItem.CurrentRow.Cells[3].Value = "0.00";
                    }
                    IssQty = Convert.ToDouble(GrdIssueItem.CurrentRow.Cells[3].Value);
                    //Area = ((Length * Width * Thickness * Density)/1000000) * IssQty;
                    Area = weight * IssQty;
                    GrdIssueItem.CurrentRow.Cells[7].Value = Area;

                    if (weight == 0.00)
                    {
                        Density = Convert.ToDouble(SW.SWGet_Name("Density", "Tbl_ItemHd", "ItemCode", TxtPartNo.Text));
                        //  weight = (Convert.ToDouble(GrdIssueItem.CurrentRow.Cells[4].Value.ToString()) * Convert.ToDouble(GrdIssueItem.CurrentRow.Cells[5].Value.ToString()) * Convert.ToDouble(GrdIssueItem.CurrentRow.Cells[6].Value.ToString()) * Density) / 1000000;
                        //GrdIssueItem.CurrentRow.Cells[8].Value = weight.ToString();
                        if (Convert.ToString(GrdIssueItem.CurrentRow.Cells[3].Value) == "")
                        {
                            GrdIssueItem.CurrentRow.Cells[3].Value = "0.00";
                        }
                        IssQty = Convert.ToDouble(GrdIssueItem.CurrentRow.Cells[3].Value);
                        //Area = ((Length * Width * Thickness * Density)/1000000) * IssQty;
                        SW.MaterialWeightCalculation(Convert.ToString(GrdIssueItem.CurrentRow.Cells[0].Value), Convert.ToDouble(Density), Convert.ToString(GrdIssueItem.CurrentRow.Cells[4].Value), Convert.ToString(GrdIssueItem.CurrentRow.Cells[5].Value), Convert.ToString(GrdIssueItem.CurrentRow.Cells[6].Value), out weight);
                        Area = weight * IssQty;
                        GrdIssueItem.CurrentRow.Cells[7].Value = Area;
                    }
                    string s = SW.SWGet_NameTwo("scrapper", "Tbl_BOMDt", "PartCode", Convert.ToString(GrdIssueItem.CurrentRow.Cells[0].Value), "MaterialCode", TxtPartNo.Text);
                    if (s == "" || s == null)
                    {
                        s = "0.00";
                    }
                    else
                    {
                      
                    }
                    Area = Convert.ToDouble(s);
                    GrdIssueItem.CurrentRow.Cells[8].Value = Area * IssQty;

                }

                if (Convert.ToString(GrdIssueItem.CurrentRow.Cells[0].Value) == "")
                {
                    string uom;
                    Density = Convert.ToDouble(SW.SWGet_Name("Density", "Tbl_ItemHd", "ItemCode", TxtPartNo.Text));
                    uom = Convert.ToString(SW.SWGet_Name("uom", "Tbl_ItemHd", "ItemCode", TxtPartNo.Text));
                    
                    if (Convert.ToString(GrdIssueItem.CurrentRow.Cells[3].Value) == "")
                    {
                        GrdIssueItem.CurrentRow.Cells[3].Value = "0.00";
                    }
                    IssQty = Convert.ToDouble(GrdIssueItem.CurrentRow.Cells[3].Value);
                    SW.MaterialWeightCalculation(Convert.ToString(GrdMatIssue.CurrentRow.Cells[0].Value), Convert.ToDouble(Density), Convert.ToString(GrdIssueItem.CurrentRow.Cells[4].Value), Convert.ToString(GrdIssueItem.CurrentRow.Cells[5].Value), Convert.ToString(GrdIssueItem.CurrentRow.Cells[6].Value), out weight);
                    Area = weight * IssQty;
                    GrdIssueItem.CurrentRow.Cells[7].Value = Area;
                    if ((uom.ToUpper() == "KG") || (uom.ToUpper()== "KGS"))
                        GrdIssueItem.CurrentRow.Cells[7].Value = IssQty;
                }
            }

            if (Convert.ToDouble(GrdIssueItem.CurrentRow.Cells[3].Value) > 0)
            {
                //string s = SW.SWGet_Name("NCPB", "ViewBomAlternateItemRMConv", "MaterialCode", Convert.ToString(GrdIssueItem.CurrentRow.Cells[0].Value));
                //if (s == "") s = "0";
                //z = Convert.ToDouble(s);
                //double Qty = z * Convert.ToDouble(GrdIssueItem.CurrentRow.Cells[3].Value);
                //GrdIssueItem.CurrentRow.Cells[12].Value = Qty.ToString();
            }
            WeightTotal();
          
        }

        private void GrdIssueItem_CellEndEdit(object sender, DataGridViewCellEventArgs e)
        {
            if (GrdIssueItem.CurrentCell.ColumnIndex == 3 || GrdIssueItem.CurrentCell.ColumnIndex == 4 || GrdIssueItem.CurrentCell.ColumnIndex == 5 || GrdIssueItem.CurrentCell.ColumnIndex == 6)
            {
                WeightCal();
              
            }
            else if (GrdIssueItem.CurrentCell.ColumnIndex == 7)
            {
                WeightTotal();
            }
            else if (GrdIssueItem.CurrentCell.ColumnIndex == 9)
            {
                int a = GrdIssueItem.CurrentCell.RowIndex;
                int b = GrdIssueItem.Rows.Count - 2;

                string data = SW.SWGet_Name("LotNoRequired", "Tbl_ItemHd", "ItemCode", Convert.ToString(GrdIssueItem.CurrentRow.Cells[0].Value));
                if (data == "Yes" && (Convert.ToString(GrdIssueItem.CurrentRow.Cells[9].Value) == "Component"))
                {
                    if (Convert.ToString(GrdIssueItem.CurrentRow.Cells[9].Value) == "Component")
                    {
                        InnerLot();

                    }
                    else
                    {
                        if (a == b)
                        {
                            LotCount--;
                        }

                        GrdIssueItem.CurrentRow.Cells[11].Value = "";
                        GrdIssueItem.CurrentRow.Cells[10].Value = "";
                    }

                }
                else
                {
                    //
                    InnerLot1();
                }
               
            }
            ScrapCalculation();
            RMCode();
        }

        private void ScrapCalculation()
        {
            Total = 0.00;
            if(GrdIssueItem.Rows.Count>0)
            {
                for (int i = 0; i < GrdIssueItem.Rows.Count - 1; i++)
                {
                 
                   Total= Total+ Convert.ToDouble(GrdIssueItem.Rows[i].Cells[8].Value);
                }
            }
            txtscraptotal.Text = Total.ToString();
        }

        private void GrdMatIssue_CellEndEdit(object sender, DataGridViewCellEventArgs e)
        {
            if (GrdMatIssue.CurrentCell.ColumnIndex == 4 || GrdMatIssue.CurrentCell.ColumnIndex == 5 || GrdMatIssue.CurrentCell.ColumnIndex == 6 ||GrdMatIssue.CurrentCell.ColumnIndex == 2)
            {
                double Length = 0.00, Width = 0.00, Thickness = 0.00, Density = 0.00, Qty = 0.00, Weight = 0.00;
                if (Convert.ToString(GrdMatIssue.CurrentRow.Cells[0].Value) != "")
                {
                    Qty = Convert.ToDouble(GrdMatIssue.CurrentRow.Cells[2].Value);
                    Length = Convert.ToDouble(GrdMatIssue.CurrentRow.Cells[4].Value);
                    Width = Convert.ToDouble(GrdMatIssue.CurrentRow.Cells[5].Value);
                    Thickness = Convert.ToDouble(GrdMatIssue.CurrentRow.Cells[6].Value);
                    Density = Convert.ToDouble(GrdMatIssue.CurrentRow.Cells[7].Value);
                    SW.MaterialWeightCalculation(Convert.ToString(GrdMatIssue.CurrentRow.Cells[0].Value), Convert.ToDouble(Density), Convert.ToString(Length), Convert.ToString(Width), Convert.ToString(Thickness), out Weight);
                    GrdMatIssue.CurrentRow.Cells[8].Value = Weight * Qty;
                }
            }
        }

        private void GB4_Enter(object sender, EventArgs e)
        {

        }

        private void TxtScrapWeight_KeyPress(object sender, KeyPressEventArgs e)
        {
            //if (TxtScrapCode.Text != "")
            //{
            //    //SW.FlexAllowNumeric(TxtScrapWeight, e);
            //   // WeightTotal();
            //}
            //else
            //{
            //    e.Handled = true;
            //}
            if (TxtScrapCode.Text != "")
            {
                if (!char.IsControl(e.KeyChar) && !char.IsDigit(e.KeyChar) && e.KeyChar != '.')
                {
                    e.Handled = true;
                }

                // only allow one decimal point
                if (e.KeyChar == '.'
                    && (sender as TextBox).Text.IndexOf('.') > -1)
                {
                    e.Handled = true;
                }
            }
            else
            {
                e.Handled = true;
            }
        }

        private void TxtDeviation_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.FlexAllowNumericFive(TxtDeviation, e);
           // WeightTotal();
        }

        private void TxtScrapWeight_Validated(object sender, EventArgs e)
        {
            if (TxtScrapWeight.Text == "" || TxtScrapWeight.Text == "." || TxtScrapWeight.Text == "0.")
            {
                TxtScrapWeight.Text = "0.00000";
            }   
            Txtscrap.Text = TxtScrapWeight.Text;
            WeightTotal();
        }

        private void TxtDeviation_Validated(object sender, EventArgs e)
        {
            if (TxtDeviation.Text == "" || TxtDeviation.Text == "." || TxtDeviation.Text == "0.")
            {
                TxtDeviation.Text = "0.00000";
            }
            WeightTotal();
        }

        private void TxtScrapCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("ScrapCode");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RmConversionDB");
            FrmV.Show(this);
        }

        private void TxtScrapCode_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("ScrapCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RmConversionDB");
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

        private void TxtScrapCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("ScrapCode");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RmConversionDB");
                FrmV.Show(this);
                e.Handled = true;
            }
            e.Handled = true;
        }

        private void GrdOperation_Sorted(object sender, EventArgs e)
        {
            SW.SWRowHeaderNo(GrdOperation);
        }

        private void GrdIssueItem_CellValueChanged(object sender, DataGridViewCellEventArgs e)
        {

           
               
        }

        private void GrdIssueItem_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            BarCodeRequired();
           // GetBarCount();
            //LotNoRequired();
        }

        public void OuterLot()
        {

            if (DtAllocate1.Rows.Count > 0)
            {
                for (int i = 0; i < DtAllocate1.Rows.Count; i++)
                {
                    if (!string.IsNullOrEmpty(Convert.ToString(DtAllocate1.Rows[i]["BarCode"])))
                    {
                        string s = DtAllocate1.Rows[i]["BarCode"].ToString();
                        string s1 = s.Substring(8);
                        L1 = Convert.ToInt32(s1);
                    }
                }
                LotCount = L1+1;
            }
            else
            {
                //L1=1;
               // GetBarCount();
            }

            //LotCount = L1 + 1;
               
        }

        public void InnerLot()
        {
            int a = GrdIssueItem.CurrentCell.RowIndex;
            int b = GrdIssueItem.Rows.Count - 1;

            if (Convert.ToString(GrdIssueItem.CurrentRow.Cells[9].Value) == "Component")
            {
              
                int m = (GrdIssueItem.CurrentCell.RowIndex - 1);
                string s = (SW.SWDateNow().ToString("yyyy"));


                if (string.IsNullOrEmpty(Convert.ToString(GrdIssueItem.CurrentRow.Cells[11].Value)))
                {
                    
                    string Barcode = "R" + TxtLocationCode.Text + s.Substring(2, 2) +Convert.ToString(string.Format("{0:D5}", LotCount));
                    //GrdIssueItem.CurrentRow.Cells[10].Value = LotCount;
                    GrdIssueItem.CurrentRow.Cells[11].Value = Barcode.ToString();
                    LotCount++;

                }
                else
                {
                   // for (int i = 0; i < m; i++)
                    {
                        //if (m > Convert.ToInt32(GrdIssueItem.Rows[i].Cells[10].Value))
                        //{
                        // int m = (GrdIssueItem.CurrentCell.RowIndex - 1);
                        //GrdIssueItem.CurrentRow.Cells[10].Value = LotCount;
                        //LotCount = Convert.ToInt32(GrdIssueItem.Rows[i].Cells[10].Value);
                        //}
                    }
                    
                }
            }
            else
            {

                if (a == b)
                {

                    LotCount--;

                }

                GrdIssueItem.CurrentRow.Cells[11].Value = "";
                GrdIssueItem.CurrentRow.Cells[10].Value = "";
            }



        }



        public void InnerLot1()
        {
            int a = GrdIssueItem.CurrentCell.RowIndex+1;
            int b = GrdIssueItem.Rows.Count - 1;

            if (Convert.ToString(GrdIssueItem.CurrentRow.Cells[9].Value) == "Component")
            {

                int m = (GrdIssueItem.CurrentCell.RowIndex - 1);
                string s = (SW.SWDateNow().ToString("yyyy"));


                if (string.IsNullOrEmpty(Convert.ToString(GrdIssueItem.CurrentRow.Cells[11].Value)))
                {

                    string Barcode = "R" + TxtLocationCode.Text + s.Substring(2, 2) + Convert.ToString(string.Format("{0:D5}", LotCount));
                    //GrdIssueItem.CurrentRow.Cells[10].Value = LotCount;
                    GrdIssueItem.CurrentRow.Cells[11].Value = Barcode.ToString();
                    LotCount++;

                }
                else
                {
                  

                }
            }
            else
            {

                if (a == b)
                {

                    LotCount--;

                }

                GrdIssueItem.CurrentRow.Cells[11].Value = "";
                GrdIssueItem.CurrentRow.Cells[10].Value = "";
            }



        }
        public void print()
        {

            string com = TxtLocationCode.Text + TxtEntryNo.Text + "/" + TxtAccYear.Text;
            DataTable DS = new DataTable();
            DS = BL.selectShearingProdEntry("GetBarCode", TxtIssueNo.Text, "", com, "", "", TxtSItemCode.Text,"");
            if (DS.Rows.Count > 0)
            {
                for (int i = 0; i < DS.Rows.Count; i++)
                {
                    SW.Readinifile();
                    RptOut = new ReportDocument();
                    string PathNew = Path.GetDirectoryName(Application.StartupPath).Replace("bin", "");
                    String reportPath = String.Format("{0}" + "Reports\\Bar2.rpt", PathNew);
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
                    string data = DS.Rows[i]["BarCode"].ToString();
                    string strFormula = "({ShearingProdEntryDt1.BarCode} = '" + data.ToString() + "')";

                    //  string strFormula = "({Tbl_ItemMaster.ItemCode} = '" + txtItemcode.Text + "')";
                    //string strFormula = ("({Tbl_SupGrnLot.GrnNo} = ") + data.ToString() + ")";
                    //FrmRptView frmrep1 = new FrmRptView("Reports//Bar1.rpt", strFormula, "all", "", "", 0, "");
                    //  frmrep1.Show();
                   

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
        public void GenerateBarCode()
        {
            DataTable dt = new DataTable();
            DataTable dt1 = new DataTable();
           // string com = TxtLocationCode.Text + TxtEntryNo.Text + "/" + TxtAccYear.Text;
            byte[] imgbyte = null;
            int Max = DtAllocate1.Rows.Count;
            if (Max > 0)
            {

             
                for (int i = 0; i < Max; i++)
                {
                    if (!String.IsNullOrEmpty(Convert.ToString(DtAllocate1.Rows[i]["BarCode"])))
                    {
                        using (System.IO.MemoryStream ms = new System.IO.MemoryStream())
                        {

                            string BRCode = DtAllocate1.Rows[i]["BarCode"].ToString();
                            var rslt = SW.GenerateBarCode(500, 200, BRCode);
                            rslt.Save(ms, System.Drawing.Imaging.ImageFormat.Jpeg);
                            imgbyte = ms.ToArray();

                            dt = BL.InsertShearingProdEntryDB(BRCode, TxtEntryDt.Text, TxtIssueNo.Text, _intIncNo.ToString(), TxtAccYear.Text, TxtLocationCode.Text, SWOT_MFG.MdlAuto.StrUserName, "InsertBRCode", dt1, DtAllocate1, DtAllocate2, imgbyte, CmbShift.Text,"","");
                            //dt = BL.BRgeneration("InsertBRCode", BRCode, imgbyte);
                        }
                    }
                }

                 

            }
        }

        private void GrdIssueItem_RowLeave(object sender, DataGridViewCellEventArgs e)
        {
           

           
        }


        public void RMCode()
        {
            string RMvalue="" ;
            if (Convert.ToString(GrdIssueItem.CurrentRow.Cells[9].Value) == "RM")
            {
                if (!string.IsNullOrEmpty(GrdIssueItem.CurrentRow.Cells[11].Value.ToString()))
                {
                    RMvalue = GrdIssueItem.CurrentRow.Cells[11].Value.ToString();
                    DataTable dt = new DataTable();
                    DataTable Found = new DataTable();
                    dt = BL.selectShearingProdEntry("LOT",GrdIssueItem.CurrentRow.Cells[0].Value.ToString(), "", "", "", "","","");

                    if (dt.Rows.Count > 0)
                    {
                        var Results = from Row1 in dt.AsEnumerable()
                                      where Row1.Field<string>("BarCode") == RMvalue
                                      select Row1;
                        if (Results.Any())
                        {
                            Found = Results.CopyToDataTable();
                        }
                        if (Found.Rows.Count > 0)
                        {

                        }
                        else
                        {
                            MessageBox.Show("Barcode MisMatched");
                            GrdIssueItem.CurrentRow.Cells[11].Value = "";
                        }
                    }
                    else
                    {
                        MessageBox.Show("Barcode is not available for this Item");
                        GrdIssueItem.CurrentRow.Cells[11].Value="";
                    }
                }
            }
           
        }

        private void GrdMatIssue_Click(object sender, EventArgs e)
        {
            //if (GrdMatIssue.CurrentCell.ColumnIndex == 9)
            //{

            //}

        }

        private void GrdMatIssue_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            //if (GrdMatIssue.CurrentCell.ColumnIndex == 0)
            //{
            //    Callsearch("Sheet");
            //    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RmConversionDB");
            //    FrmV.Show(this);
            //}
        }

        private void GrdMatIssue_KeyPress(object sender, KeyPressEventArgs e)
        {

        }

        private void label27_Click(object sender, EventArgs e)
        {
            MasterPanel.Visible = false;
            MasterPanel.SendToBack();
        }

        private void lblpendinglist_Click(object sender, EventArgs e)
        {
            MasterPanel.Visible = true;
            MasterPanel.BringToFront();
        }

        private void btnMatReq_Click(object sender, EventArgs e)
        {
            if (TxtJobcard.Text != "")
            {
                String LocCode = "";
                String Locname = "";
                String Item = "";
                String JobcardNo = "";
                LocCode = SW.SWGet_Name("LocationCode", "ViwJobCard", "SubAssJobCardNo", TxtJobcard.Text);
                Locname = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", LocCode);
                Item = TxtReqNo.Text;
                JobcardNo = TxtJobcard.Text;
                FrmShearingRequestDB Work = new FrmShearingRequestDB(LocCode, Locname, Item, JobcardNo);
                Work.Dock = DockStyle.None;
                Work.WindowState = FormWindowState.Normal;
                //Work.Location = new Point(1, 0);
                //Work.StartPosition = FormStartPosition.m;
                Work.ShowDialog();
                Work.BringToFront();
            }
        }

        private void Txtissue_TextChanged(object sender, EventArgs e)
        {
           
        }

        private void TxtIssueNo_TextChanged(object sender, EventArgs e)
        {
            DisplayInitialIssue();
        }

      
    }
}
