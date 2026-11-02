using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.OleDb;
using System.Data.SqlClient;
using ISMART.Properties;
using System.IO;

namespace SWOT_MFG
{
    public partial class OperatorwiseOperation : Form
    {

        SWOTCommonNew SW = new SWOTCommonNew();
        SWOTCommon SW1 = new SWOTCommon();
        string qry = null, txtVal = "";
        int HIndex = 0, VIndex = 0;
        Blayer BL = new Blayer();
        string loC = "";
        SqlConnection con;
        SqlCommand cmd;
        SqlDataReader dr;
        string Filepath = "";
        string sqlqry = null;
        String MacCode = "";
        String MacName = "";
        int MachineCount = 0;
        String TimeSetDashBoard = "";

        public OperatorwiseOperation(string MachineCode="",string MachineName="" )
        {
            InitializeComponent();
            MacCode = MachineCode;
            MacName = MachineName;

        }

        private void BtnStart_Click(object sender, EventArgs e)
        {
           

        }

        private void Form2_Load(object sender, EventArgs e)
        {
            
            //timer1.Interval = (30000); //For checking, I have set the interval to 30 sec. It actually needs to be 15 minutes.
            String TimeSetDashBoard = SW.SWGet_Name("TimeSetDashBoard", "Tbl_ProductionSettingScreen", "TimeSetDashBoard","Yes");
            if (TimeSetDashBoard == "YES")
            {
                timer1.Interval = (300000); //For checking, I have set the interval to 30 sec. It actually needs to be 15 minutes.
            }
            else
            {
                timer1.Interval = (30000); //For checking, I have set the interval to 30 sec. It actually needs to be 15 minutes.
            }
           
            timer1.Enabled = true;
            timer1.Start(); 
            
            ConfigGen(MacCode, MacName);
            SW.SWRowHeaderNocomp(FlxTerms);
            //DataTable dt = new DataTable();
            //dt = BL.SelectStorageReportProd("", "", "dummy", "");
            //if (dt.Rows.Count > 0)
            //{
            //    //String Path = Convert.ToString(dt.Rows[0]["Imagepath"]);
            //}
            String Path = SW.SWGet_Name("Imagepath", "Tbl_EmployeeMaster", "EmployeeCode", MdlAuto.StrLoginEmployeeCode);
            String Employee = SW.SWGet_Name("EmployeeName", "Tbl_employeeMaster", "EmployeeCode", MdlAuto.StrLoginEmployeeCode);
            if (Path != "")
            {
                ovalShape1.BackgroundImage = Image.FromFile(@Path);
            }
            else
            {
                Path = System.IO.Path.GetDirectoryName(Application.StartupPath).Replace("bin", "") + "Resources\\User.jpg";
            }
            if (Employee != "")
            {
                LblName.Visible = true;
                LblName.Text = Employee;
            }
            else
            {
                LblName.Visible = false;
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
                if (TxtJCFilter.Text == "")
                {
                    Dt1 = BL.SelectStorageReportProd(M1,"","Operator", "");
                }
                else
                {
                    Dt1 = BL.SelectStorageReportProd(M1, TxtJCFilter.Text, "JCFilterS", "");
                }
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
                        //if (j == 0)
                        //{
                        //    BayButton.Enabled = true;
                        //}
                        //else
                        //{
                        //    BayButton.Enabled = false;
                        //}


                        // Modifeid BY Hemadevi A
                        String OperationName = "";
                        OperationName = SW.SWGet_Name("OperationName", "Tbl_Operation", "OperationCode", Convert.ToString(Dt1.Rows[j]["OperationCode"]));
                        BayButton.Text = "Jobcard No : " + Convert.ToString(Dt1.Rows[j]["InternalWoNo"]) + Environment.NewLine + "Item Code : " + Convert.ToString(Dt1.Rows[j]["ItemCode"]) + "," + " Item Name : " + Convert.ToString(Dt1.Rows[j]["ItemName"]) + Environment.NewLine + "Opeartion :" + OperationName + " ";// + Environment.NewLine + "DueDate :";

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

                        //BayButton.Text = "Jobcard No : " + Convert.ToString(Dt1.Rows[j]["InternalWoNo"]) + Environment.NewLine + "Item :" + Convert.ToString(Dt1.Rows[j]["ItemName"]) + Environment.NewLine + "Opeartion :" + Convert.ToString(Dt1.Rows[j]["OperationCode"])+" ";// + Environment.NewLine + "DueDate :";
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
        private void clear()
        {
            TxtWorkOrderNo.Clear();
            txtWorkOrderDate.Clear();
            TxtItemCode.Clear();
            TxtItemName.Clear();
            txtopcode.Clear();
            TxtOpname.Clear();
            TxtQuantity.Clear();
            TxtAccQty.Clear();
            TxtProdQty.Clear();
            TxtRejQty.Clear();
            TxtMacCode.Clear();
            TxtMacName.Clear();
            TxtN.Clear();
            txtn1.Clear();
            txtt.Clear();
            txtOD.Clear();
            TxtOCE.Clear();
            TxtID.Clear();
            TxtDm.Clear();
            TxtLB.Clear();
            TxtW.Clear();
            txtQ.Clear();
            TxtNL.Clear();
            TxtR.Clear();
            TxtRT.Clear();
            TxtMatSpec.Clear();
            txtGRNIR.Clear();
            TxtDP.Clear();
            TxtIPLY.Clear();

            txtst.Clear();
            txtft.Clear();
            txtsdt.Clear();
            txtfdt.Clear();
            txtApprove.Clear();
            TxtRework.Clear(); 
        }
    

        public void Callsearch(string _strOpt)
        {
            try
            {
               
                switch (_strOpt)
                {
                    case "Machine":
                        SW.SWComSearch("USPS_ProductionCallsearch", "Machine", "Machine", "", "", "", "", "", "", "", "", "");
                        ////SW.SWComSearch("select MachineCode,MachineName from Tbl_MachineHd", "Machine", "MachineCode", "MachineName", this, "", "Machine Code", "Machine Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;


                    case "Gauge":
                        SW.SWComSearch("USPS_ProductionCallsearch", "Gauge", "Gauge", "", "", "", "", "", "", "", "", "");
                        ////SW.SWComSearch("select MachineCode,MachineName from Tbl_MachineHd", "Machine", "MachineCode", "MachineName", this, "", "Machine Code", "Machine Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Operator":
                        SW.SWComSearch("USPS_ProductionCallsearch", "Operator", "Operator", "", "", "", "", "", "", "", "", "");
                        ////SW.SWComSearch("select MachineCode,MachineName from Tbl_MachineHd", "Machine", "MachineCode", "MachineName", this, "", "Machine Code", "Machine Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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

        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                    case "Machine":                       
                        TxtMacCode.Text = FrmViewNew.listvar;
                        TxtMacName.Text = FrmViewNew.ListSubVar;
                        break;
                    case "Gauge":
                        TxtGaugeCode.Text = FrmViewNew.listvar;
                        TxtGaugeName.Text = FrmViewNew.ListSubVar;
                        string CaliDate = SW.SWGet_Name("CaliDate", "Tbl_CaliEntry", "Code", FrmViewNew.listvar);
                        if (CaliDate != "")
                        {
                            TxtGaugedate.Text = Convert.ToDateTime(CaliDate).ToString("dd/MM/yyyy");
                        }
                        else
                        {
                            TxtGaugedate.Text = CaliDate;
                        }
                        string DueDate = SW.SWGet_Name("CaliDate", "Tbl_CaliEntry", "Code", FrmViewNew.listvar);
                        if (DueDate != "")
                        {
                            TxtDueDate.Text = Convert.ToDateTime(DueDate).ToString("dd/MM/yyyy");
                        }
                        else
                        {
                            TxtDueDate.Text = DueDate;
                        }
                        break;
                    case "Operator":
                        txtApprove.Text = FrmViewNew.ListSubVar;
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
        private void NewButton_Click(object sender, EventArgs e)
        {
            String FlagSub = "";
            Button btn1 = (Button)sender;
            DataTable Insp = new DataTable();
            DataTable Sub = new DataTable();
            //Insp = BL.SelectStorageReportProd(TxtItemCode.Text, TxtWorkOrderNo.Text, "InProcessInsp", "");
            DataTable Dt1 = new DataTable();

            Dt1 = BL.SelectStorageReportProd(btn1.Name, "", "OperatorData", "");
            if (Dt1.Rows.Count > 0)
            {
                Insp = BL.SelectStorageReportProd(Dt1.Rows[0]["itemcode"].ToString(), Dt1.Rows[0]["internalWono"].ToString(), "InProcessInsp", "");
                if (Insp.Rows.Count > 0)
                {

                    MessageBox.Show("Quality not Cleared");
                    return;

                }
                FlagSub = SW.SWGet_Name("flag", "ViwJobCard", "SubAssJobCardNo", Dt1.Rows[0]["internalWono"].ToString());
                if (FlagSub == "Sub")
                {
                    Sub = BL.SelectStorageReportProd(Dt1.Rows[0]["itemcode"].ToString(), Dt1.Rows[0]["internalWono"].ToString(), "SubParts", "");
                    if (Sub.Rows.Count > 0)
                    {
                        MessageBox.Show("Pending for" + "  this Item : " + " " + Sub.Rows[0]["SubItemCode"].ToString() + " " + "Work Order No : " + Sub.Rows[0]["JobCardNo"].ToString());
                        return;

                    }

                }

                FlagSub = SW.SWGet_Name("flag", "ViwJobCard", "SubAssJobCardNo", Dt1.Rows[0]["internalWono"].ToString());
                if (FlagSub == "Main")
                {
                    Sub = BL.SelectStorageReportProd(Dt1.Rows[0]["itemcode"].ToString(), Dt1.Rows[0]["internalWono"].ToString(), "MainPartFG", "");
                    if (Sub.Rows.Count > 0)
                    {
                        MessageBox.Show("Sub Assembly Not Cleared");
                        return;

                    }

                }
                TxtItemCode.Text = Dt1.Rows[0]["itemcode"].ToString();
                TxtItemName.Text = Dt1.Rows[0]["itemname"].ToString();
                TxtWorkOrderNo.Text = Dt1.Rows[0]["internalWono"].ToString();
                txtWorkOrderDate.Text = Convert.ToDateTime(Dt1.Rows[0]["InternalWoDate"]).ToString("dd/MM/yyyy");
                txtopcode.Text = Dt1.Rows[0]["OperationCode"].ToString();
                TxtOpname.Text = SW.SWGet_Name("OperationName", "Tbl_Operation", "OperationCode", txtopcode.Text);

                if (txtopcode.Text == "TW")
                {
                    lblrange.Visible = true;
                    lblActual.Visible = true;
                    lblcurrent.Visible = true;
                    txtcu1.Visible = true;
                    txtcu2.Visible = true;
                    lblvot.Visible = true;
                    txtvot1.Visible = true;
                    txtvot2.Visible = true;
                    lblspeed.Visible = true;
                    txtspeed1.Visible = true;
                    txtspeed2.Visible = true;
                    lblpgas.Visible = true;
                    txtpgas1.Visible = true;
                    txtpgas2.Visible = true;
                    txtsgas1.Visible = true;
                    txtsgas2.Visible = true;
                    lblsgas.Visible = true;
                    lblfinal.Visible = false;
                    txtin.Visible = false;
                    txtout.Visible = false;
                    lblinner.Visible = false;
                    lblouter.Visible = false;
                }
                else
                {
                    lblrange.Visible = false;
                    lblActual.Visible = false;
                    lblcurrent.Visible = false;
                    txtcu1.Visible = false;
                    txtcu2.Visible = false;
                    lblvot.Visible = false;
                    txtvot1.Visible = false;
                    txtvot2.Visible = false;
                    lblspeed.Visible = false;
                    txtspeed1.Visible = false;
                    txtspeed2.Visible = false;
                    lblpgas.Visible = false;
                    txtpgas1.Visible = false;
                    txtpgas2.Visible = false;
                    txtsgas1.Visible = false;
                    txtsgas2.Visible = false;
                    lblsgas.Visible = false;

                }
                if (txtopcode.Text == "FP")
                {
                    lblfinal.Visible = true;
                    txtin.Visible = true;
                    txtout.Visible = true;
                    lblinner.Visible = true;
                    lblouter.Visible = true;
                }
                else
                {
                    lblfinal.Visible = false;
                    txtin.Visible = false;
                    txtout.Visible = false;
                    lblinner.Visible = false;
                    lblouter.Visible = false;
                }
                if (SW.SWGet_Name("ChkQc", "Tbl_Operation", "OperationCode", txtopcode.Text) == "1")
                {
                    PnlInspParameters.Visible = true;
                    label26.Visible = true;
                    TxtGaugeCode.Visible = true;
                    TxtGaugeName.Visible = true;
                    TxtGaugedate.Visible = true;
                    TxtDueDate.Visible = true;
                }
                else
                {
                    PnlInspParameters.Visible = false;
                    label26.Visible = false;
                    TxtGaugeCode.Visible = false;
                    TxtGaugeName.Visible = false;
                    TxtGaugedate.Visible = false;
                    TxtDueDate.Visible = false;
                }
                TxtMacCode.Text = MacCode;
                TxtMacName.Text = MacName;
                DataTable InspParam = new DataTable();
                GrdRecInsp.Rows.Clear();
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
                TxtQuantity.Text = Dt1.Rows[0]["Quantity"].ToString();
                Double QQty = 0;
                InspParam = BL.SelectStorageReportProd(TxtWorkOrderNo.Text, TxtItemCode.Text, "InspectionParameterDetailsDynamic", txtopcode.Text);
                if (InspParam.Rows.Count > 0)
                {
                    flexparameters.Rows.Count = 2;
                    flexparameters.Rows.Fixed = 2;
                    flexparameters.Cols.Count = 0;
                    flexparameters.Cols.Count += 1;
                    flexparameters[0, flexparameters.Cols.Count - 1] = "Sl No";
                    flexparameters[1, flexparameters.Cols.Count - 1] = "Sl No";
                    flexparameters.Cols.Count += 1;
                    flexparameters[0, flexparameters.Cols.Count - 1] = "Parameters";
                    flexparameters[1, flexparameters.Cols.Count - 1] = "Specification";

                    for (int i = 0; i < InspParam.Rows.Count; i++)
                    {
                        flexparameters.Cols.Count += 1;
                        flexparameters[0, flexparameters.Cols.Count - 1] = InspParam.Rows[i]["Characters"].ToString();
                        flexparameters[1, flexparameters.Cols.Count - 1] = InspParam.Rows[i]["Specification"].ToString();
                    }
                    if (Convert.ToDouble(Dt1.Rows[0]["Quantity"].ToString()) > 0)
                    {
                        QQty = Convert.ToDouble(Dt1.Rows[0]["Quantity"].ToString());
                        for (int k = 0; k < QQty; k++)
                        {
                            flexparameters.Rows.Count += 1;
                            flexparameters[flexparameters.Rows.Count - 1, 1] = "P" + Convert.ToString(k + 1);
                        }
                    }
                    SW.SWRowHeaderNocomp(flexparameters);
                }
                txtfirstoperation.Text = "";
                txtfirstoperation.Text = Dt1.Rows[0]["FirstOpeartion"].ToString();
                TxtProdQty.Text = Dt1.Rows[0]["Quantity"].ToString();
                TxtAccQty.Text = Dt1.Rows[0]["Quantity"].ToString();
                DataTable DtMGRNNO = BL.SelectStorageReportProd(TxtWorkOrderNo.Text, "", "ShowGrnno", "");
                if (DtMGRNNO.Rows.Count > 0)
                {
                    txtGRNIR.Text = DtMGRNNO.Rows[0]["MGrnno"].ToString();
                    TxtMatSpec.Text = DtMGRNNO.Rows[0]["GradeName"].ToString();
                }

                String InternalWono = Dt1.Rows[0]["JobCardNo"].ToString();
                DataTable Dt2 = new DataTable();
                Dt2 = BL.SelectStorageReportProd(InternalWono, TxtItemCode.Text, "OperatorDatalink", "");
                if (Dt2.Rows.Count > 0)
                {
                    if (Dt2.Rows[0]["FilePath"].ToString() != "")
                    {
                        string ext = Path.GetExtension(Dt2.Rows[0]["FilePath"].ToString());
                        if (ext.ToUpper() != ".PDF")
                        {
                            Picbox2.Visible = false;
                            pictureBox1.ImageLocation = Dt2.Rows[0]["FilePath"].ToString();
                            pictureBox1.SizeMode = PictureBoxSizeMode.StretchImage;
                        }
                        else
                        {
                            Picbox2.Visible = true;
                            Filepath = Dt2.Rows[0]["FilePath"].ToString();
                        }
                        //string filename = Dt2.Rows[0]["FilePath"].ToString();
                        //FileStream fs = new FileStream(filename, FileMode.Open, FileAccess.Read); //set file stream
                        //Byte[] bindata = new byte[Convert.ToInt32(fs.Length)];
                        //fs.Read(bindata, 0, Convert.ToInt32(fs.Length));
                        //MemoryStream stream = new MemoryStream(bindata);//load picture 
                        //stream.Position = 0;
                        //pictureBox1.Image = Image.FromStream(stream);
                        // System.Diagnostics.Process.Start(Dt2.Rows[0]["FilePath"].ToString());
                        //PdfReader reader = new PdfReader(GetURI("test.pdf"));
                        //reader.getPageN(1);

                    }
                }
                DataTable Dt41 = new DataTable();
                Dt41 = BL.SelectStorageReportProd(InternalWono, TxtItemCode.Text, "OperatorDataSpec", "");
                FlexSpecification.Rows.Count = 1;
                if (Dt41.Rows.Count > 0)
                {

                    for (int k = 0; k < Dt41.Rows.Count; k++)
                    {
                        FlexSpecification.Rows.Count += 1;
                        FlexSpecification[k + 1, 1] = Dt41.Rows[k]["Specification"].ToString();
                        FlexSpecification[k + 1, 2] = Dt41.Rows[k]["Value"].ToString();
                    }
                    SW.SWRowHeaderNocomp(FlexSpecification);
                }
                DataTable Dt51 = new DataTable();
                Dt51 = BL.SelectStorageReportProd(InternalWono, TxtItemCode.Text, "OperatorDataSpec", "");
                FlexSpecification.Rows.Count = 1;
                if (Dt41.Rows.Count > 0)
                {

                    for (int k = 0; k < Dt41.Rows.Count; k++)
                    {
                        FlexSpecification.Rows.Count += 1;
                        FlexSpecification[k + 1, 1] = Dt41.Rows[k]["Specification"].ToString();
                        FlexSpecification[k + 1, 2] = Dt41.Rows[k]["Value"].ToString();
                    }
                    SW.SWRowHeaderNocomp(FlexSpecification);
                }
                DataTable Dt91 = new DataTable();
                Dt91 = BL.SelectStorageReportProd(InternalWono, TxtMacCode.Text, "OperatorTool", "");
                if (Dt91.Rows.Count > 0)
                {
                    TxtTool.Text = Dt91.Rows[0]["toolno"].ToString();
                }


                DataTable DtShearing1 = new DataTable();
                DtShearing1 = BL.SelectStorageReportProd(InternalWono, TxtMacCode.Text, "OperatorDatashearing", "");
                FlxTerms.Rows.Count = 1;
                if (DtShearing1.Rows.Count > 0)
                {
                    for (int i = 0; i < DtShearing1.Rows.Count; i++)
                    {
                        FlxTerms.Rows.Count += 1;
                        FlxTerms[i + 1, 1] = DtShearing1.Rows[i]["ShearingSize"].ToString();

                    }
                }
                if (FlxTerms.Rows.Count == 1)
                {
                    FlxTerms.Rows.Count = 1;
                    FlxTerms.Rows.Count = 2;
                }
                SW.SWRowHeaderNocomp(FlxTerms);
                String RM = SW.SWGet_Name("RmConversion", "Tbl_operation", "OperationCode", txtopcode.Text);
                if (RM == "1")
                {
                    string Req = SW.SWGet_Name("EntryNo", "ShearingProdEntryHd", "jobcardno", TxtWorkOrderNo.Text);
                    if (Req != "")
                    {
                        //Select * from ShearingProdEntryHd where Issueno=''
                        lblmatiss.Visible = false;
                        DataTable Dt3 = new DataTable();
                        Dt3 = BL.SelectStorageReportProd(TxtWorkOrderNo.Text, TxtItemCode.Text, "BtnStatus", "");
                        if (Dt3.Rows.Count > 0)
                        {
                            String Ptype = Dt3.Rows[0]["Ptype"].ToString();
                            if (Ptype == "Start")
                            {
                                BtnStart.Enabled = false;
                                Btnpause.Enabled = true;
                                BtnCompleted.Enabled = true;
                            }
                            else if (Ptype == "Pause")
                            {
                                BtnStart.Enabled = true;
                                Btnpause.Enabled = false;
                                BtnCompleted.Enabled = true;
                            }



                        }
                        else
                        {
                            BtnStart.Enabled = true;
                            Btnpause.Enabled = false;
                            BtnCompleted.Enabled = false;
                        }
                    }
                    else
                    {
                        BtnStart.Enabled = true;
                        Btnpause.Enabled = false;
                        BtnCompleted.Enabled = false;
                    }

                }
                else
                {
                    String NBO = "0";
                    string Flag = SW.SWGet_Name("flag", "ViwJobCard", "SubAssJobCardNo", TxtWorkOrderNo.Text);
                    if (Flag == "Main")
                    {
                        DataTable DTBo = new DataTable();
                        SW.SWGet_Name("ItemCode", "Tbl_MatReqDt", "JobCardNo", TxtWorkOrderNo.Text);
                        DTBo = BL.SelectStorageReportProd(TxtWorkOrderNo.Text, TxtItemCode.Text, "BoCount", "");
                        {
                            NBO = DTBo.Rows[0]["BoCount"].ToString();
                        }
                    }
                    else
                    {
                        NBO = "1";
                    }
                    if (Convert.ToInt32(NBO) > 0)
                    {
                        string Req = SW.SWGet_Name("ItemCode", "Tbl_MatReqDt", "JobCardNo", TxtWorkOrderNo.Text);
                        if (Req != "")
                        {
                            String Issue = SW.SWGet_Name("IssueNo", "Tbl_MatIssDt", "JobCardNo", TxtWorkOrderNo.Text);
                            if (Issue == "")
                            {
                                BtnStart.Enabled = false;
                                BtnCompleted.Enabled = false;
                                Btnpause.Enabled = false;
                                BtnMatReq.Visible = false;
                                lblmatiss.Visible = true;
                                lblmatiss.Text = "Material Issue not Done For this WorkOrder";
                            }
                            else
                            {
                                BtnMatReq.Visible = false;
                                lblmatiss.Visible = false;
                                DataTable Dt3 = new DataTable();
                                Dt3 = BL.SelectStorageReportProd(TxtWorkOrderNo.Text, TxtItemCode.Text, "BtnStatus", "");
                                if (Dt3.Rows.Count > 0)
                                {
                                    String Ptype = Dt3.Rows[0]["Ptype"].ToString();
                                    if (Ptype == "Start")
                                    {
                                        BtnStart.Enabled = false;
                                        Btnpause.Enabled = true;
                                        BtnCompleted.Enabled = true;
                                    }
                                    else if (Ptype == "Pause")
                                    {
                                        BtnStart.Enabled = true;
                                        Btnpause.Enabled = false;
                                        BtnCompleted.Enabled = true;
                                    }



                                }
                                else
                                {
                                    BtnStart.Enabled = true;
                                    Btnpause.Enabled = false;
                                    BtnCompleted.Enabled = false;
                                }



                            }
                        }
                        else
                        {
                            string Req1 = SW.SWGet_Name("EntryNo", "ShearingProdEntryHd", "jobcardno", TxtWorkOrderNo.Text);
                            if (Req1 != "")
                            {
                                lblmatiss.Visible = false;
                                DataTable Dt3 = new DataTable();
                                Dt3 = BL.SelectStorageReportProd(TxtWorkOrderNo.Text, TxtItemCode.Text, "BtnStatus", "");
                                if (Dt3.Rows.Count > 0)
                                {
                                    String Ptype = Dt3.Rows[0]["Ptype"].ToString();
                                    if (Ptype == "Start")
                                    {
                                        BtnStart.Enabled = false;
                                        Btnpause.Enabled = true;
                                        BtnCompleted.Enabled = true;
                                    }
                                    else if (Ptype == "Pause")
                                    {
                                        BtnStart.Enabled = true;
                                        Btnpause.Enabled = false;
                                        BtnCompleted.Enabled = true;
                                    }
                                }
                                else
                                {
                                    BtnStart.Enabled = true;
                                    Btnpause.Enabled = false;
                                    BtnCompleted.Enabled = false;
                                }
                            }
                            else
                            {
                                // btnMatReq.Enabled = true;
                                // NEWLY ADED HEMADEVI A(14-03-2019)
                                DataTable DtS = new DataTable();
                                String Location = SW.SWGet_Name("LocationCode", "ViwJobCard", "SubAssJobCardNo", TxtWorkOrderNo.Text);
                                DtS = BL.SelectAutoMatReq(TxtWorkOrderNo.Text, TxtItemCode.Text, "Check", MdlAuto.StrUserName, Location);
                                if (DtS.Rows.Count > 0)
                                {

                                    DataTable Dt3 = new DataTable();
                                    Dt3 = BL.SelectStorageReportProd(TxtWorkOrderNo.Text, TxtItemCode.Text, "BtnStatus", "");
                                    if (Dt3.Rows.Count > 0)
                                    {
                                        String Ptype = Dt3.Rows[0]["Ptype"].ToString();
                                        if (Ptype == "Start")
                                        {
                                            BtnStart.Enabled = false;
                                            Btnpause.Enabled = true;
                                            BtnCompleted.Enabled = true;
                                        }
                                        else if (Ptype == "Pause")
                                        {
                                            BtnStart.Enabled = true;
                                            Btnpause.Enabled = false;
                                            BtnCompleted.Enabled = true;
                                        }


                                    }
                                    else
                                    {
                                        BtnStart.Enabled = true;
                                        Btnpause.Enabled = false;
                                        BtnCompleted.Enabled = false;
                                    }
                                }
                                // NEWLY ADDED HEMADEVI A
                                else
                                {
                                    // btnMatReq.Enabled = true;----------------------
                                    BtnStart.Enabled = true;
                                    Btnpause.Enabled = false;
                                    BtnCompleted.Enabled = false;
                                }
                                // NEWLY ADED HEMADEVI A(14-03-2019)

                                //OLD CODE(14-03-2019)
                                //BtnStart.Enabled = true;
                                //Btnpause.Enabled = false;
                                //BtnCompleted.Enabled = false;
                            }
                        }
                    }
                    else
                    {
                        if (Flag == "Main")
                        {
                            DataTable DtS = new DataTable();
                            String Location = SW.SWGet_Name("LocationCode", "ViwJobCard", "SubAssJobCardNo", TxtWorkOrderNo.Text);
                            DtS = BL.SelectAutoMatReq(TxtWorkOrderNo.Text, TxtItemCode.Text, "FGItem", MdlAuto.StrUserName, Location);
                            if (DtS.Rows.Count > 0)
                            {

                                DataTable Dt3 = new DataTable();
                                Dt3 = BL.SelectStorageReportProd(TxtWorkOrderNo.Text, TxtItemCode.Text, "BtnStatus", "");
                                if (Dt3.Rows.Count > 0)
                                {
                                    String Ptype = Dt3.Rows[0]["Ptype"].ToString();
                                    if (Ptype == "Start")
                                    {
                                        BtnStart.Enabled = false;
                                        Btnpause.Enabled = true;
                                        BtnCompleted.Enabled = true;
                                    }
                                    else if (Ptype == "Pause")
                                    {
                                        BtnStart.Enabled = true;
                                        Btnpause.Enabled = false;
                                        BtnCompleted.Enabled = true;
                                    }


                                }
                                else
                                {
                                    BtnStart.Enabled = true;
                                    Btnpause.Enabled = false;
                                    BtnCompleted.Enabled = false;
                                }
                            }
                            // NEWLY ADDED HEMADEVI A
                            else
                            {
                                // btnMatReq.Enabled = true;----------------------
                                BtnStart.Enabled = true;
                                Btnpause.Enabled = false;
                                BtnCompleted.Enabled = false;
                            }
                        }
                        // NEWLY ADDED HEMADEVI A
                        else
                        {

                            DataTable Dt3 = new DataTable();
                            Dt3 = BL.SelectStorageReportProd(TxtWorkOrderNo.Text, TxtItemCode.Text, "BtnStatus", "");
                            if (Dt3.Rows.Count > 0)
                            {
                                String Ptype = Dt3.Rows[0]["Ptype"].ToString();
                                if (Ptype == "Start")
                                {
                                    BtnStart.Enabled = false;
                                    Btnpause.Enabled = true;
                                    BtnCompleted.Enabled = true;
                                }
                                else if (Ptype == "Pause")
                                {
                                    BtnStart.Enabled = true;
                                    Btnpause.Enabled = false;
                                    BtnCompleted.Enabled = true;
                                }


                            }
                            else
                            {
                                BtnStart.Enabled = true;
                                Btnpause.Enabled = false;
                                BtnCompleted.Enabled = false;
                            }
                        }

                    }
                }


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
        private void panel1_Paint(object sender, PaintEventArgs e)
        {
           
        }

        private void BtnMatReq_Click(object sender, EventArgs e)
        {

            String SS = SW.SWGet_Name("RmConversion", "Tbl_operation", "OperationCode", txtopcode.Text);

            if (SS == "1")
            {
                String LocCode = "";
                String Locname = "";
                String Item = "";
                String JobcardNo = "";
                LocCode = SW.SWGet_Name("LocationCode", "ViwJobCard", "SubAssJobCardNo", TxtWorkOrderNo.Text);
                Locname = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", LocCode);
                Item = TxtItemCode.Text;
                JobcardNo = TxtWorkOrderNo.Text;
                FrmShearingProdEntryDB Work = new FrmShearingProdEntryDB(LocCode, Locname);
                Work.Dock = DockStyle.None;
                Work.WindowState = FormWindowState.Normal;
                //Work.Location = new Point(1, 0);
                //Work.StartPosition = FormStartPosition.m;
                Work.ShowDialog();
                Work.BringToFront();
                this.Close();



            }
            else
            {
                DataTable Dt1 = new DataTable();
                String Location = SW.SWGet_Name("LocationCode", "ViwJobCard", "SubAssJobCardNo", TxtWorkOrderNo.Text);
                Dt1 = BL.SelectAutoMatReq(TxtWorkOrderNo.Text, MdlAuto.StrAccYear, "OperatorData", MdlAuto.StrUserName, Location);
                if (Dt1.Rows.Count > 0)
                {
                    MessageBox.Show(Dt1.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    BtnMatReq.Visible = false;
                }
            }
        }

        private void txtfirstoperation_TextChanged(object sender, EventArgs e)
        {
            if (txtfirstoperation.Text == "1")
            {
                DataTable DtS = new DataTable();
                String Location = SW.SWGet_Name("LocationCode", "ViwJobCard", "SubAssJobCardNo", TxtWorkOrderNo.Text);
                DtS = BL.SelectAutoMatReq(TxtWorkOrderNo.Text, TxtItemCode.Text, "Check", MdlAuto.StrUserName, Location);
                if (DtS.Rows.Count > 0)
                {
                    BtnMatReq.Enabled = false;
                    //BtnCompleted.Enabled = true;
                    //return;
                }

                if (DtS.Rows.Count == 0)
                {


                    DataTable DTBo = new DataTable();
                    String NBO1 = "";
                    string Flag = SW.SWGet_Name("flag", "ViwJobCard", "SubAssJobCardNo", TxtWorkOrderNo.Text);
                    if (Flag == "Main")
                    {
                        DTBo = BL.SelectStorageReportProd(TxtWorkOrderNo.Text, TxtItemCode.Text, "BoCount", "");
                        {
                            NBO1 = DTBo.Rows[0]["BoCount"].ToString();
                        }
                        if (NBO1 == "0")
                        {
                            BtnMatReq.Visible = false;
                        }
                        else
                        {
                            BtnMatReq.Visible = true;
                        }
                    }
                    else
                    {
                        String RM = SW.SWGet_Name("RmConversion", "Tbl_operation", "OperationCode", txtopcode.Text);
                        if (RM == "1")
                        {
                            string Req = SW.SWGet_Name("EntryNo", "ShearingProdEntryHd", "Issueno", TxtWorkOrderNo.Text);
                            if (Req != "")
                            {
                                BtnMatReq.Visible = false;
                            }
                            else
                            {
                                BtnMatReq.Visible = true;
                            }
                        }
                        else
                        {
                            string Req = SW.SWGet_Name("ItemCode", "Tbl_MatReqDt", "JobCardNo", TxtWorkOrderNo.Text);
                            if (Req == "")
                            {
                                
                                BtnMatReq.Visible = true;
                                //Newly Added HEMADEVI A
                                BtnMatReq.Enabled = true;
                        
                                
                            }
                            else
                            {
                                BtnMatReq.Visible = false;
                            }
                        }

                    }
                }
            }
            else
            {
                BtnMatReq.Visible = false;
            }
        }

        private void BtnStart_Click_1(object sender, EventArgs e)
        {
            if (TxtWorkOrderNo.Text != "")
            {
                if (MdlAuto.CompanyName == "Kusakabe India Private Limited")
                {
                    if (txtsdt.Text == "")
                    {
                        MessageBox.Show("Start Date Should Not be empty");
                        txtsdt.Focus();
                        return;
                    }
                    else if (txtst.Text == "")
                    {
                        MessageBox.Show("Start Time Should Not be empty");
                        txtst.Focus();
                        return;
                    }
                    
                    else if (txtApprove.Text == "")
                    {
                        MessageBox.Show("OperatorName Should Not be empty");
                        txtApprove.Focus();
                        return;
                    }
                }
                else
                {
                    txtsdt.Tag = "";
                    txtfdt.Tag = "";
                    txtst.Tag = "";
                    txtft.Tag = "";
                    txtApprove.Tag = "";
                }
                DataTable Dt1 = new DataTable();
                String Location = SW.SWGet_Name("LocationCode", "ViwJobCard", "SubAssJobCardNo", TxtWorkOrderNo.Text);
                int opno = 0;
                Double StockQty,PartStockS = 0;
                //String FlowRevisionNo = Convert.ToString(SW.SWGet_Name("ProcessRevisionNo", "ViwJobCard", "SubAssJobCardNo", TxtWorkOrderNo.Text));
                opno = Convert.ToInt16(SW.SWGetTblFld("OperationNo", "T002_ToolFlowProcessInner", "ItemCode", TxtItemCode.Text, "InternalWoNo", TxtWorkOrderNo.Text, "OperationCode", txtopcode.Text));
                        int PrevOPNo = 0;
                        if (opno == 1)
                        {
                            DataTable DR = new DataTable();
                            String LocationSS = SW.SWGet_Name("LocationCode", "ViwJobCard", "SubAssJobCardNo", TxtWorkOrderNo.Text);
                            DR = BL.SelectAutoMatReq(TxtWorkOrderNo.Text, TxtItemCode.Text, "SubPartsCheck", MdlAuto.StrUserName, LocationSS);
                            if (DR.Rows.Count > 0)
                            {
                                int row = DR.Rows.Count;
                                if (row > 0)
                                {
                                    for (int i = 0; i < row; i++)
                                    {
                                        PartStockS = Convert.ToDouble(SW.SWGet_SumQty("Quantity", "Tbl_PartStock", "ItemCode", DR.Rows[i]["ItemCode"].ToString()));
                                        if (PartStockS == 0)
                                        {
                                            MessageBox.Show("Stock is not available This SubPart:-  " + Convert.ToString(DR.Rows[0]["ItemCode"]) + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                            //MessageBox.Show("Stock is not available", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                            return;
                                        } 
                                    }
                                }
                            }
                            else
                            {
                                String ReworkItem = "";
                                ReworkItem = SW.SWGet_Name("FGItemCode", "Tbl_ItemIssueStock", "FGItemCode", TxtItemCode.Text);
                                if (ReworkItem != "")
                                {

                                }
                                else
                                {
                                    StockQty = Convert.ToDouble(SW.SWGet_SumQtyTwo("IssueQty", "Tbl_ItemIssueStock", "FGItemCode", TxtItemCode.Text, "JobCardNo", TxtWorkOrderNo.Text));
                                    if (StockQty == 0)
                                    {
                                        MessageBox.Show("Stock is not available", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                        return;
                                    }
                                }
                            }
                        }
                        else
                        {
                            PrevOPNo = opno - 1;
                            string operationcode = Convert.ToString(SW.SWGetTblFld("OperationCode", "T002_ToolFlowProcessInner", "OperationNo",Convert.ToString(PrevOPNo), "InternalWoNo", TxtWorkOrderNo.Text, "ItemCode", TxtItemCode.Text));
                            String RmConversion = SW.SWGet_Name("RmConversion", "Tbl_Operation", "OperationCode", operationcode);
                            if (RmConversion == "1")
                            {
                                DataTable Dt2 = new DataTable();
                                Dt2 = BL.SelectStorageReportProd(TxtWorkOrderNo.Text, TxtItemCode.Text, "StockisssueChecking", "");
                                if (Dt2.Rows.Count > 0)
                                {
                                    if (Convert.ToString(Dt2.Rows[0]["MaterialCode"]) == "1")
                                    {
                                        MessageBox.Show("Stock is not available please check the previews operation", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                        return;
                                    }
                                 
                                }
                               
                            }
                            else
                            {
                                StockQty = Convert.ToDouble(SW.SWGet_SumQtyTwo("Quantity", "Tbl_PartStock", "ItemCode", TxtItemCode.Text, "JobCardNo", TxtWorkOrderNo.Text));
                                if (StockQty == 0)
                                {
                                    MessageBox.Show("Stock is not available please check the previews operation", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                    return;
                                }
                            }
                        }
                        

                Dt1 = BL.SelectAutoStart(TxtWorkOrderNo.Text, MdlAuto.StrAccYear, "Start", MdlAuto.StrUserName, Location, TxtItemCode.Text,
                    txtopcode.Text, TxtQuantity.Text, TxtMacCode.Text, TxtMacName.Text, TxtProdQty.Text, TxtAccQty.Text, TxtRejQty.Text,
                    new DataTable(), new DataTable(), new DataTable(), TxtGaugeCode.Text, TxtGaugedate.Text, TxtDueDate.Text, TxtAssemblyNo.Text,
                    txtst.Text, txtft.Text, txtApprove.Text, new DataTable(), txtsdt.Text, txtfdt.Text, TxtRework.Text);

                if (Dt1.Rows.Count > 0)
                {
                    MessageBox.Show(Dt1.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
               
                GrdReason.Rows.Clear();
                GrpIdle.Visible = false;
                ConfigGen(TxtMacCode.Text, TxtMacName.Text);
                clear();
                flexparameters.Rows.Count = 1;
                FlxTerms.Rows.Count = 1;
                FlexSpecification.Rows.Count = 1;
                FlxTerms.Rows.Count = 1;
            }
            else
            {
                MessageBox.Show("Work order should not empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
        }

        private void button1_Click(object sender, EventArgs e)
        {
            if (TxtWorkOrderNo.Text != "")
            {
                DataTable Dt1 = new DataTable();
                String Location = SW.SWGet_Name("LocationCode", "ViwJobCard", "SubAssJobCardNo", TxtWorkOrderNo.Text);
                Dt1 = BL.SelectAutoStart(TxtWorkOrderNo.Text, MdlAuto.StrAccYear, "Pause", MdlAuto.StrUserName, Location, TxtItemCode.Text,
                    txtopcode.Text, TxtQuantity.Text, TxtMacCode.Text, TxtMacName.Text, TxtProdQty.Text, TxtAccQty.Text, TxtRejQty.Text, new DataTable(),
                    new DataTable(), new DataTable(), TxtGaugeCode.Text, TxtGaugedate.Text, TxtDueDate.Text, TxtAssemblyNo.Text,
                     txtst.Text, txtft.Text, txtApprove.Text, new DataTable(), txtsdt.Text, txtfdt.Text, TxtRework.Text);

                if (Dt1.Rows.Count > 0)
                {
                    MessageBox.Show(Dt1.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                //   clear();
            }
            else
            {
                MessageBox.Show("Work order should not empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
        }
        private void BtnCompleted_Click(object sender, EventArgs e)
        {
            if (TxtWorkOrderNo.Text != "")
            {
                if (TxtMacCode.Text != "")
                {
                    if (MdlAuto.CompanyName == "Kusakabe India Private Limited")
                    {
                      
                        if (txtfdt.Text == "")
                        {
                            MessageBox.Show("Final Date Should Not be empty");
                            txtfdt.Focus();
                            return;
                        }
                        
                        else if (txtft.Text == "")
                        {
                            MessageBox.Show("Final Time Should Not be empty");
                            txtft.Focus();
                            return;
                        }
                        else if (txtsdt.Text == "")
                        {
                            MessageBox.Show("Start Date Should Not be empty");
                            txtsdt.Focus();
                            return;
                        }
                        else if (txtst.Text == "")
                        {
                            MessageBox.Show("Start Time Should Not be empty");
                            txtst.Focus();
                            return;
                        }

                        else if (txtApprove.Text == "")
                        {
                            MessageBox.Show("Operator Name Should Not be empty");
                            txtApprove.Focus();
                            return;
                        }
                        
                    }

                    DataTable Dt1 = new DataTable();
                    DataTable DtAllocate = new DataTable();
                    DataTable Dt2 = new DataTable();
                    DataRow DRow = null;
                    DtAllocate.Rows.Clear();

                    Dt2.Columns.Add("Character", typeof(String));
                    Dt2.Columns.Add("Specfication", typeof(String));
                    Dt2.Columns.Add("Parameter", typeof(String));
                    Dt2.Columns.Add("Value", typeof(String));



                    DataTable DataDt = new DataTable();
                    DataTable DtAllocate1 = new DataTable();

                    DataRow DRow1 = null;
                    DtAllocate1.Rows.Clear();


                    DataTable DataDt2 = new DataTable();
                    DataTable DtAllocate2 = new DataTable();

                    DataRow DRow2 = null;
                    DtAllocate2.Rows.Clear();

                    DataTable DataDtidle = new DataTable();
                    DataTable DtAllocateidle = new DataTable();
                    DataRow DRowidle = null;
                    DtAllocateidle.Rows.Clear();

                    if (flexparameters.Rows.Count > 1)
                    {
                        for (int i = 2; i < flexparameters.Rows.Count; i++)
                        {
                            for (int j = 1; j < flexparameters.Cols.Count; j++)
                            {
                                DRow = Dt2.NewRow();
                                DRow["Character"] = Convert.ToString(flexparameters[0, j]);
                                DRow["Specfication"] = Convert.ToString(flexparameters[1, j]);
                                DRow["Parameter"] = Convert.ToString(flexparameters[i, 1]);
                                DRow["Value"] = Convert.ToString(flexparameters[i, j]);
                                Dt2.Rows.Add(DRow);
                                DtAllocate = Dt2;
                            }
                        }
                    }
                    DataDt.Columns.Add(new DataColumn("Specification", typeof(string)));
                    DataDt.Columns.Add(new DataColumn("Value", typeof(string)));
                    DataDt.Columns.Add(new DataColumn("MatlSpec", typeof(string)));
                    DataDt.Columns.Add(new DataColumn("FormingProcess", typeof(string)));
                    DataDt.Columns.Add(new DataColumn("TcNo", typeof(string)));
                    DataDt.Columns.Add(new DataColumn("Dp", typeof(string)));
                    DataDt.Columns.Add(new DataColumn("RT", typeof(string)));
                    // DataDt.Columns.Add(new DataColumn("ShearingSize", typeof(string)));

                    for (int i = 0; i < FlexSpecification.Rows.Count - 1; i++)
                    {
                        DRow1 = DataDt.NewRow();
                        DRow1["Specification"] = Convert.ToString(FlexSpecification[i + 1, 1]);
                        DRow1["Value"] = Convert.ToString(FlexSpecification[i + 1, 2]);
                        DRow1["MatlSpec"] = Convert.ToString(TxtMatSpec.Text);
                        DRow1["FormingProcess"] = Convert.ToString(comboBox1.Text);
                        DRow1["TcNo"] = Convert.ToString(txtGRNIR.Text);
                        DRow1["Dp"] = Convert.ToString(TxtDP.Text);
                        DRow1["RT"] = Convert.ToString(TxtRT.Text);

                        DataDt.Rows.Add(DRow1);
                        DtAllocate1 = DataDt;
                    }

                    DataDt2.Columns.Add(new DataColumn("ShearingSize", typeof(string)));
                    for (int k = 0; k < FlxTerms.Rows.Count - 1; k++)
                    {
                        DRow2 = DataDt2.NewRow();
                        DRow2["ShearingSize"] = Convert.ToString(FlxTerms[k + 1, 1]);
                        DataDt2.Rows.Add(DRow2);
                        DtAllocate2 = DataDt2;
                    }

                    DataDtidle.Columns.Add(new DataColumn("Reason", typeof(string)));
                    DataDtidle.Columns.Add(new DataColumn("IdleHours", typeof(string)));
                    DataDtidle.Columns.Add(new DataColumn("TotalIdleHrs", typeof(string)));
                    for (int k = 0; k < GrdReason.Rows.Count - 1; k++)
                    {
                        DRowidle = DataDtidle.NewRow();
                        DRowidle["Reason"] = Convert.ToString(GrdReason.Rows[k].Cells[0].Value);
                        DRowidle["IdleHours"] = Convert.ToString(GrdReason.Rows[k].Cells[1].Value);
                        DRowidle["TotalIdleHrs"] = TxtTotIdleHrs.Text;
                        DataDtidle.Rows.Add(DRowidle);
                        DtAllocateidle = DataDtidle;
                    }
                    if (TxtRework.Text == "" || TxtRejQty.Text=="")
                    {
                        TxtRework.Text = "0.00";
                        TxtRejQty.Text = "0.00";
                    }

                    String Location = SW.SWGet_Name("LocationCode", "ViwJobCard", "SubAssJobCardNo", TxtWorkOrderNo.Text);
                    Dt1 = BL.SelectAutoStart(TxtWorkOrderNo.Text, MdlAuto.StrAccYear, "Completed",
                        MdlAuto.StrUserName, Location, TxtItemCode.Text, txtopcode.Text, TxtQuantity.Text, TxtMacCode.Text, TxtMacName.Text,
                        TxtProdQty.Text, TxtAccQty.Text, TxtRejQty.Text, DtAllocate,
                        DtAllocate1, DtAllocate2, TxtGaugeCode.Text, TxtGaugedate.Text, TxtDueDate.Text, TxtAssemblyNo.Text,
                        txtst.Text, txtft.Text, txtApprove.Text, DtAllocateidle, txtsdt.Text, txtfdt.Text, TxtRework.Text);
                    if (Dt1.Rows.Count > 0)
                    {
                        MessageBox.Show(Dt1.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                    DataDtidle.Clear();
                    GrdReason.Rows.Clear();
                    GrpIdle.Visible = false;
                    ConfigGen(TxtMacCode.Text, TxtMacName.Text);
                    clear();
                    flexparameters.Rows.Count = 1;
                    FlxTerms.Rows.Count = 1;
                    FlexSpecification.Rows.Count = 1;
                    FlxTerms.Rows.Count = 1;

                }
                else
                {
                    MessageBox.Show("Machine Should Not Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }
            }
            else
            {
                MessageBox.Show("Work order should not empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
            }

        }

        private void TxtMacCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Machine");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "OpeartionWiseOpeartor");
            FrmV.Show(this);
        }

        private void TxtMacCode_KeyDown(object sender, System.Windows.Forms.KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Machine");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "OpeartionWiseOpeartor");
                FrmV.Show(this);
            }
        }

        private void TxtMacCode_KeyPress(object sender, System.Windows.Forms.KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
            {                
                    Callsearch("Machine");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "OpeartionWiseOpeartor");
                    FrmV.Show(this);                
            }
        }

        private void TxtAccQty_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(TxtAccQty.Text), e);
        }

        private void TxtAccQty_TextChanged(object sender, EventArgs e)
        {
            if (TxtAccQty.Text != "")
            {
                if (TxtProdQty.Text == "")
                {
                    TxtProdQty.Text = "0";
                }
                TxtRejQty.Text = Math.Round((Convert.ToDouble(TxtProdQty.Text) - Convert.ToDouble(TxtAccQty.Text)), 2).ToString();
            }
        }

        private void Picbox2_Click(object sender, EventArgs e)
        {
            if (Filepath != "")
            {
                System.Diagnostics.Process.Start(Filepath);
            }
        }

        private void panel2_Paint(object sender, PaintEventArgs e)
        {

        }

        private void OperatorwiseOperation_FormClosing(object sender, FormClosingEventArgs e)
        {
            DataTable Dt1 = new DataTable();
            Dt1 = BL.insertMachineStart(MacCode, "", MdlAuto.StrAccYear, MdlAuto.StrUserName, "End");
        }

        private void timer1_Tick(object sender, EventArgs e)
        {
            ConfigGen(lblmacnew.Text, LblMacName.Text);
            
        }

        private void ovalShape1_MouseHover(object sender, EventArgs e)
        {
           
        }

        private void ovalShape1_MouseUp(object sender, MouseEventArgs e)
        {
            //Point pos = ovalShape1.Parent.PointToClient(Cursor.Position);
            //TooltipMsg();
        }

        private void ovalShape1_Leave(object sender, EventArgs e)
        {
            //toolTip1.Hide(ovalShape1.Parent);
           // PnlEmployeeDetails.Visible = false;
        }

        private void GrdRecInsp_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                MinMaxValid();

                if (GrdRecInsp.RowCount > 0)
                {
                    ArrayvalueValid();

                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }
        private void ArrayvalueValid()
        {
            double[] P = new double[5];
            for (int c = 5; c <= 9; c++)
            {
                if (SW1.IsNumericNew(GrdRecInsp.CurrentRow.Cells[c].Value) == true)
                {
                    if (GrdRecInsp.CurrentRow.Cells[c].Value != "" && GrdRecInsp.CurrentRow.Cells[c].Value != null)
                        P[c - 5] = Convert.ToDouble(GrdRecInsp.CurrentRow.Cells[c].Value);
                }
                else
                {
                    P[c - 5] = 0;
                }

            }
            for (int k = 0; k < 5; k++)
            {
                if (P[k] == 0 || P[k] == 0)
                {
                    P[k] = 0;
                    if (P.Max() != 0)
                    {
                        P[k] = P.Max();
                    }
                }
            }
            GrdRecInsp.CurrentRow.Cells[17].Value = P.Min();
            GrdRecInsp.CurrentRow.Cells[18].Value = P.Max();
        }

        private bool IsDouble(String value)
        {
            Double number1;
            return Double.TryParse(value, out number1);
        }
        private void MinMaxValid()
        {
            try
            {
                Double TolMin = 0.00, TolMax = 0.00, Min = 0.00, Max = 0.00;
                for (int i = 0; i < GrdRecInsp.RowCount - 1; i++)
                {
                    bool No;
                    for (int j = 5; j < 14; j++)
                    {
                        No = IsDouble(Convert.ToString(GrdRecInsp.Rows[i].Cells[j].Value));
                        TolMin = Convert.ToDouble(GrdRecInsp.Rows[i].Cells[2].Value);
                        TolMax = Convert.ToDouble(GrdRecInsp.Rows[i].Cells[3].Value);
                        Min = TolMin;
                        Max = TolMax;
                        if (No == true)
                        {
                            if (Min > Convert.ToDouble(GrdRecInsp.Rows[i].Cells[j].Value))
                            {
                                GrdRecInsp.Rows[i].Cells[j].Style.BackColor = Color.Red;
                            }
                            else if (Max < Convert.ToDouble(GrdRecInsp.Rows[i].Cells[j].Value))
                            {
                                GrdRecInsp.Rows[i].Cells[j].Style.BackColor = Color.Red;
                            }
                            else
                            {
                                GrdRecInsp.Rows[i].Cells[j].Style.ForeColor = Color.Black;
                                GrdRecInsp.Rows[i].Cells[j].Style.BackColor = Color.White;
                            }
                        }
                        else
                        {
                            GrdRecInsp.Rows[i].Cells[j].Style.ForeColor = Color.Black;
                        }
                    }
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void GrdRecInsp_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                MinMaxValid();

                if (GrdRecInsp.RowCount > 0)
                {
                    ArrayvalueValid();
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void GrdRecInsp_DataError(object sender, DataGridViewDataErrorEventArgs e)
        {
            SW1.CopyAndPasteErrorHandle("", GrdRecInsp, e);
        }

        private void GrdRecInsp_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdRecInsp, 0, 13);
                }
                if (e.KeyCode == Keys.F2)
                {

                    SW.STRowDelete(GrdRecInsp);
                }
                if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdRecInsp.Rows.Insert(GrdRecInsp.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GrdRecInsp);
                SW1.CopyAndPaste(GrdRecInsp, e);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdRecInsp_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdRecInsp);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void ovalShape1_MouseEnter(object sender, EventArgs e)
        {
            //Point pos = ovalShape1.Parent.PointToClient(Cursor.Position);
            //TooltipMsg();
            //EmployeeDetails();
        }
        private void TooltipMsg()
        {
            String Employee = SW.SWGet_Name("EmployeeName", "Tbl_employeeMaster", "EmployeeCode", MdlAuto.StrEmployeeCode);
            String Department = SW.SWGet_Name("DepartmentCode", "Tbl_employeeMaster", "EmployeeCode", MdlAuto.StrEmployeeCode);
            String Departname = SW.SWGet_Name("DepartmentName", "Tbl_departmentMaster", "DepartmentCode", Department);
            string Message = "Employee Name=" + Employee + Environment.NewLine + "Department=" + Departname;
            toolTip1.Show(Message, ovalShape1.Parent);
        }

        private void FlxTerms_KeyDown(object sender, KeyEventArgs e)
        {

            if (e.KeyCode == Keys.F2)
            {
                if (FlxTerms.Rows.Count > 1)
                {
                    SW.C1RowDelete(FlxTerms);
                    SW.SWRowHeaderNocomp(FlxTerms);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(FlxTerms);
                SW.SWRowHeaderNocomp(FlxTerms);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FlxTerms, FlxTerms.Cols.Count, 13);
            }
            SW.SWRowHeaderNocomp(FlxTerms);
        }

        private void ovalShape1_Click(object sender, EventArgs e)
        {
            //if (PnlEmployeeDetails.Visible == false)
            //{
                EmployeeDetails();
            //}
            //else
            //{
            //    PnlEmployeeDetails.Visible = false;
            //}
        }
        private void EmployeeDetails()
        {
            DataTable dt = new DataTable();
            dt = BL.SelectStorageReportProd(MdlAuto.StrLoginEmployeeCode, "", "GetEmployeeDetails", "");
            if (dt.Rows.Count > 0)
            {
                LblEmp.Text = Convert.ToString(dt.Rows[0]["EmployeeName"]);
                LblDesignation.Text = Convert.ToString(dt.Rows[0]["DesignationName"]);
                LblDept.Text = Convert.ToString(dt.Rows[0]["DepartmentName"]);
                LblEmp.Visible = true;
                LblDesignation.Visible = true;
                LblDept.Visible = true;
            }
            else
            {
                LblEmp.Visible = false;
                LblDesignation.Visible = false;
                LblDept.Visible = false;
            }
            DataTable dtAttach = new DataTable();
            dtAttach = BL.SelectStorageReportProd(MdlAuto.StrLoginEmployeeCode, "", "GetEmployeeAttachmentDetails", "");
            if (dtAttach.Rows.Count > 0)
            {
                PnlAttachmentmsg.Visible = false;
                FlxAttachment.Visible = true;
                FlxAttachment.Rows.Count = 1;
                for (int i = 0; i < dtAttach.Rows.Count; i++)
                {
                    FlxAttachment.Rows.Count += 1;
                    FlxAttachment[FlxAttachment.Rows.Count - 1, 1] = Convert.ToString(dtAttach.Rows[i]["DocNo"]);
                    FlxAttachment[FlxAttachment.Rows.Count - 1, 3] = Convert.ToString(dtAttach.Rows[i]["DocUpload"]);
                }
            }
            else
            {
                PnlAttachmentmsg.Visible = true;
                FlxAttachment.Visible = false;
            }
            DataTable dtskill = new DataTable();
            dtskill = BL.SelectStorageReportProd(MdlAuto.StrLoginEmployeeCode, "", "GetEmployeeSkillDetails", "");
            if (dtskill.Rows.Count > 0)
            {
                LblSkillDetails.Visible = true;
                LblSkillDetails.Text = Convert.ToString(dtskill.Rows[0]["Skill"]);
            }
            else
            {
                LblSkillDetails.Visible = false;
            }
            PnlEmployeeDetails.Visible = true;
        }

        private void ovalShape1_MouseLeave(object sender, EventArgs e)
        {
           // PnlEmployeeDetails.Visible = false;
        }

        private void FlxAttachment_Click(object sender, EventArgs e)
        {

            int selectedRow = FlxAttachment.Row;
            if (FlxAttachment.ColSel == 2)
            {
                if (Convert.ToString(FlxAttachment[selectedRow, 3]) != "")
                {
                    System.Diagnostics.Process.Start(Convert.ToString(FlxAttachment[selectedRow, 3]));
                }
            }
        }

        private void picClose_Click(object sender, EventArgs e)
        {
            PnlEmployeeDetails.Visible = false;
        }

        private void button1_Click_1(object sender, EventArgs e)
        {
            PnlEmployeeDetails.Visible = false;
        }

        private void lblpendinglist_Click(object sender, EventArgs e)
        {
            MasterPanel.Visible = true;
            MasterPanel.BringToFront();
        }

        private void label25_Click(object sender, EventArgs e)
        {
            MasterPanel.Visible = false;
            MasterPanel.SendToBack();
        }

        private void TxtGaugeCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Gauge");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "OpeartionWiseOpeartor");
            FrmV.Show(this);
        }



        private void TxtGaugeCode_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Gauge");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "OpeartionWiseOpeartor");
                FrmV.Show(this);
            }
        }

        private void TxtGaugeCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
            {
                Callsearch("Gauge");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "OpeartionWiseOpeartor");
                FrmV.Show(this);
            }
        }

        private void TxtProdQty_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(TxtProdQty.Text), e);
        }

        private void TxtProdQty_TextChanged(object sender, EventArgs e)
        {
            TxtAccQty.Text = TxtProdQty.Text;
        }

        private void TxtProdQty_Leave(object sender, EventArgs e)
        {
            if (Convert.ToDouble(TxtQuantity.Text) < Convert.ToDouble(TxtProdQty.Text))
            {
                MessageBox.Show("Qty Should not greater than pending Qty");
                TxtProdQty.Text = TxtQuantity.Text;
            }
        }

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            txtsdt.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
        }

        private void DTP2_ValueChanged(object sender, EventArgs e)
        {
            txtfdt.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");
        }

        private void GrdReason_Leave(object sender, EventArgs e)
        {
            SubTotal();
        }
        private void SubTotal()
        {
            try
            {
                Double dPrdtot, dAcctot, dRwtot, dRejtot;
                dPrdtot = 0.0; dAcctot = 0.0; dRwtot = 0.0; dRejtot = 0.0;

                for (int i = 0; i < GrdReason.RowCount - 1; i++)
                {
                    dRwtot = Convert.ToDouble(GrdReason.Rows[i].Cells[1].Value);
                    dAcctot = dAcctot + dRwtot;
                    dPrdtot = dAcctot;
                }
                TxtTotIdleHrs.Text = dPrdtot.ToString();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void GrdReason_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdReason, 0, 13);
                }
                SW.SWRowHeaderNo(GrdReason);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void txtApprove_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Operator");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "OpeartionWiseOpeartor");
            FrmV.Show(this);
        }

        private void txtApprove_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Operator");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "OpeartionWiseOpeartor");
                FrmV.Show(this);
            }
        }

        private void txtApprove_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
            {
                Callsearch("Operator");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "OpeartionWiseOpeartor");
                FrmV.Show(this);
            }
        }

        private void BtnIdleHours_Click(object sender, EventArgs e)
        {
            GrpIdle.Visible = true;
        }

        private void groupBox1_Enter(object sender, EventArgs e)
        {

        }

      
        private void label34_Click(object sender, EventArgs e)
        {
            ConfigGen(MacCode, MacName);
        }

        private void pictureBox2_Click(object sender, EventArgs e)
        {
          
            GrdReason.Rows.Clear();
            GrpIdle.Visible = false;
            clear();
            flexparameters.Rows.Count = 1;
            FlxTerms.Rows.Count = 1;
            FlexSpecification.Rows.Count = 1;
            FlxTerms.Rows.Count = 1;

        }

        private void txtst_KeyPress(object sender, KeyPressEventArgs e)
        {
            int keyascii = 0;
            keyascii = Convert.ToInt32(e.KeyChar);
            if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
            {
                if (SW.SWDateChar(keyascii) != 0)
                {
                    e.Handled = true;
                    SW.SWTime(keyascii, txtst);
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

        private void txtft_KeyPress(object sender, KeyPressEventArgs e)
        {
            int keyascii = 0;
            keyascii = Convert.ToInt32(e.KeyChar);
            if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
            {
                if (SW.SWDateChar(keyascii) != 0)
                {
                    e.Handled = true;
                    SW.SWTime(keyascii, txtft);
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
}
