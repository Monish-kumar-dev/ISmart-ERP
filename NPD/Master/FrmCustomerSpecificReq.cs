using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;
using C1.Win.C1FlexGrid;
namespace SWOT_MFG
{
    public partial class FrmCustomerSpecificReq : Form
    {


        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult, TmpInc;
        int IncNo;
        int _intIncNo;
        DataTable dt = new DataTable();
        DataTable DtData1 = new DataTable();
        DataRow DRow1;
        DataTable DtAllocate1 = new DataTable();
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

        public FrmCustomerSpecificReq()
        {
            InitializeComponent();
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
              
                  //if (SW.ValidateForm(this))
                  //  {
                        if (SW.SWFlxGridValidate(GrdCustSp))
                        {
                            if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                ChangeRecord(StrAction);
                               // GrdCustSp.Rows.Count = 1;
                            }
                        }

                   // }
                
            }
            catch (Exception ex)
            {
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
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
               InsertTable(StrFlagtype);
            }
        }

        private void FrmCustomerSpecificReq_Load(object sender, EventArgs e)
        {

            try
            {
               // GrdFill();
             
               // StrAction = "Save";
               // SW.SWFormButtonStatus(this, "Save");
               // FillGrid();
               // CodeGen();
               // TxtLocationCode.Focus();
               // GrdCustSp[0, 0] = "SI.No";
               //// GrdCustSp[1, 0] = "SI.No";
               // GrdCustSp.Cols[0].AllowMerging = true;
               // GrdCustSp.Cols[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;


               // SW.SWRowHeaderNocomp1(GrdCustSp);

               
                SW.SWFormColor(this);
                TxtLocationCode.Focus();
                CodeGen();

             
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FillGrid();
                TxtLocationCode.Focus();

                SW.SWRowHeaderNocomp1(GrdCustSp);
                

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }


        private void CodeGen()
        {
            if (BtnSubmit.Text == "&Submit")
            {
                _intIncNo = SW.SWGetMaxCode("Tbl_CustSpecificHd", "IncNo", "LocationCode", "Accyear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
                txtEntryNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo));
                TmpInc = Convert.ToString(String.Format("{0:D5}", _intIncNo));
                txtEntryNo.Text = TmpInc.ToString();
                TxtEntryDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
            }
        }


        private void InsertTable(string FlagType)
        {

      
            if (StrAction == "Save")
            {
                CodeGen();
            }

            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();

            String com = TxtLocationCode.Text + txtEntryNo.Text + '/' + TxtAccYear.Text;
        
            DataRow DRow = null;


            DtData.Columns.Add(new DataColumn("EntryNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("Criteria", typeof(String)));
            DtData.Columns.Add(new DataColumn("CustRequire", typeof(String)));
            DtData.Columns.Add(new DataColumn("ApplicableDept", typeof(String)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));


            //for (int i = 1; i < GrdCustSp.Rows.Count - 1; i++)
            //{
                 for (int i = 0; i < GrdCustSp.Rows.Count - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["EntryNo"] = Convert.ToString(com);
                DRow["Criteria"] = Convert.ToString(GrdCustSp[i + 1, 1]);
                DRow["CustRequire"] = Convert.ToString(GrdCustSp[i + 1, 2]);
                DRow["ApplicableDept"] = Convert.ToString(GrdCustSp[i + 1, 3]);
                DRow["SINO"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;


            }


            DtInsert = BL.InsertCustSpecReq(TxtLocationCode.Text, TmpInc, com.ToString(), TxtEntryDate.Text, TxtAccYear.Text, TxtCustCode.Text, TxtPartNo.Text, FlagType, DtAllocate, SWOT_MFG.MdlAuto.StrUserName);

            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                DtData.Rows.Clear();
             
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                TxtLocationCode.Focus();
                FillGrid();
                CodeGen();
                GrdFill();
                //GrdCustSp.Rows.Count = 1;
                GrdCustSp.Clear();

            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }




        private void FillGrid()
        {
            //GrdCustSp.Rows.Count = 1;
            DataSet DS = new DataSet();
            DS = BL.SelectCustSpecReq("", "EditFill");
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                   // GrdEditPotential.Rows.Add();
                  
                    GrdEditPotential[i + 1, 1] = DS.Tables[0].Rows[i]["EntryNo"].ToString();
                    GrdEditPotential[i + 1, 2] = DS.Tables[0].Rows[i]["EntryDt"].ToString();
                   // GrdEditPotential[i + 1, 3] = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", DS.Tables[0].Rows[i]["PartNo"].ToString());
                }
            }
            SW.SWRowHeaderNoComp(GrdCustSp);
        }

        private void GrdFill()
        {

           // GrdCustSp.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.Free;

           // GrdCustSp.Rows[0].AllowMerging = true;
           // GrdCustSp.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
           // GrdCustSp.Rows[1].AllowMerging = true;
           // GrdCustSp.Rows[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

           // GrdCustSp.Cols[0].AllowMerging = true;
           // GrdCustSp.Cols[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
           // GrdCustSp.Cols[1].AllowMerging = true;
           // GrdCustSp.Cols[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
           // GrdCustSp.Cols[2].AllowMerging = true;
           // GrdCustSp.Cols[2].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

           // GrdCustSp.Cols[3].AllowMerging = true;
           // GrdCustSp.Cols[3].StyleNew.TextAlign = TextAlignEnum.CenterCenter;




           // GrdCustSp[0, 1] = "Criteria";
           //// GrdCustSp[1, 1] = "Criteria";

           // GrdCustSp[0, 2] = "Customer Requirements";
           //// GrdCustSp[1, 2] = "Customer Requirements";

           // GrdCustSp[0, 3] = "Applicable Departments";
           //// GrdCustSp[0, 3] = "Applicable Departments";
          
           
           // SW.SWRowHeaderNoComp1(GrdCustSp);

        }

        private void GrdEditPotential_MouseClick(object sender, MouseEventArgs e)
        {
            try
            {
                int selectedRow = GrdEditPotential.Row;
                int CurrentRow = GrdEditPotential.Row;
                if (GrdEditPotential.MouseRow > 0)
                {
                    if (selectedRow >= 1)
                    {
                        if (Convert.ToString(GrdEditPotential[selectedRow, 1]) != "")
                        {
                            if (GrdEditPotential.ColSel == 4)
                            {
                                StrAction = "Update";
                                BtnSubmit.Text = "&Update";
                                string sp = (Convert.ToString(GrdEditPotential[selectedRow, 1]));
                                string[] sps;
                                sps = sp.Split("/".ToCharArray());
                              //  txtEntryNo.Text = sps[0];
                                txtEntryNo.Text = Convert.ToString(GrdEditPotential[CurrentRow, 1]).Substring(sps[0].Length - 5, 5);

                                DisplayHeaderTable("SelectHd", Convert.ToString(GrdEditPotential[selectedRow, 1]));
                                DisplayDtTable("SelectDt", Convert.ToString(GrdEditPotential[selectedRow, 1]));

                                tabControl1.SelectedTab = Add;
                                TxtLocationCode.Focus();
                                SW.SWFormButtonStatus(this, "Update");
                              
                            }
                            else if (GrdEditPotential.ColSel == 5)
                            {


                                string Entry = Convert.ToString(GrdEditPotential[selectedRow, 1]);
                                string TblPlanNo = SW.SWGet_Name("EntryNo", "Tbl_CustSpecificHd", "EntryNo", Entry);
                                //if (Entry == TblPlanNo)
                                //{

                                if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                {
                                    String StrDeleteErrorResult;
                                    DataTable DeleteDtData = new DataTable();
                                    DeleteDtData = BL.DeleteSpecReq(Convert.ToString(GrdEditPotential[CurrentRow, 1]), "Delete");
                                    StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);

                                    MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                    //DtData.Rows.Clear();
                                    GrdEditPotential.Rows.Count = 1;
                                    GrdEditPotential.Rows.Count = 2;
                                    SW.SWCntrlsClear(this);
                                    StrAction = "Save";
                                    SW.SWFormButtonStatus(this, "Save");
                                    FillGrid();
                                    
                                }
                            }

                        }
                    }
                }
            }
            //}
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayDtTable(String FlagType, string EntryNo)
        {
          GrdCustSp.Rows.Count = 1;
            DataSet DS = new DataSet();
            DS = BL.SelectCustSpecReq(EntryNo, "SelectDt");
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                  
                    GrdCustSp.Rows.Add();
                   // GrdCustSp[i + 1, 1] = DS.Tables[0].Rows[i]["EntryNo"].ToString();
                    GrdCustSp[i + 1, 1] = DS.Tables[0].Rows[i]["Criteria"].ToString();
                    GrdCustSp[i + 1, 2] = DS.Tables[0].Rows[i]["CustRequire"].ToString();
                    GrdCustSp[i + 1, 3] = DS.Tables[0].Rows[i]["ApplicableDept"].ToString();
                }
            }
            SW.SWRowHeaderNoComp(GrdCustSp);



        }

        public void DisplayHeaderTable(String FlagType, String EntryNo)
        {
            try
            {

                DataSet DS = new DataSet();
                DS = BL.SelectCustSpecReq(EntryNo, "SelectHd");
                if (DS.Tables[0].Rows.Count > 0)
                {
                    TxtAccYear.Text = DS.Tables[0].Rows[0]["Accyear"].ToString();
                    if (Convert.ToString(DS.Tables[0].Rows[0]["EntryDt"]) == "")
                    {
                        TxtEntryDate.Text = "";
                    }
                    else
                    {
                        TxtEntryDate.Text = (Convert.ToDateTime(DS.Tables[0].Rows[0]["EntryDt"]).ToString("dd/MM/yyyy"));
                    }

                    TxtLocationCode.Text = DS.Tables[0].Rows[0]["LocationCode"].ToString();
                    TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", DS.Tables[0].Rows[0]["LocationCode"].ToString());

                    TxtPartNo.Text = DS.Tables[0].Rows[0]["PartCode"].ToString();
                    TxtPartName.Text = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", DS.Tables[0].Rows[0]["PartCode"].ToString());
                    TxtCustCode.Text = DS.Tables[0].Rows[0]["CustomerCode"].ToString();
                    TxtCustName.Text = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", DS.Tables[0].Rows[0]["CustomerCode"].ToString());

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CustomerSpecificReq");
                    FrmV.Show(this);

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }


        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "Location":

                        SW.SWComSearch("select distinct LocationCode,Locationname from Tbl_Location", "Location", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "Part":
                        SW.SWComSearch("select distinct b.ItemCode,a.ItemName,b.CustomerCode,c.CustomerName from Tbl_ItemHd a, Tbl_NpdPartMaster b, Tbl_CustomerHt c where a.ItemCode=b.ItemCode and b.CustomerCode=c.CustomerCode and b.ItemCode not in (Select distinct d.PartCode from  Tbl_CustSpecificHd d where b.ItemCode=d.PartCode)", "Part", "b.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Asc", "b.CustomerCode", "Customer Code", "c.CustomerName", "Customer Name", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Entry":
                        SW.SWComSearch("select distinct EntryNo,EntryDt from Tbl_CustSpecificHd ", "Entry", "EntryNo", "EntryDt", this, "", "Entry No", "Entry Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                 
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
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
                        TxtLocationCode.Text = FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar;
                        break;

                    case "Entry":
                        TxtSEntryNo.Text = FrmView.listvar;
                        break;
                    case "Part":
                        TxtPartNo.Text = FrmView.listvar;
                        TxtPartName.Text = FrmView.ListSubVar;
                        TxtCustCode.Text = FrmView.ListSubVar1;
                        TxtCustName.Text = FrmView.ListSubVar2;
                        break;
               
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    TxtLocationCode.ReadOnly = true;
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CustomerSpecificReq");
                        FrmV.Show(this);
                    }
                }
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
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CustomerSpecificReq");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPartNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Part");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CustomerSpecificReq");
                    FrmV.Show(this);

                }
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
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Part");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CustomerSpecificReq");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
         
        }

        private void TxtPartNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    TxtLocationCode.ReadOnly = true;
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("Part");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CustomerSpecificReq");
                        FrmV.Show(this);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdCustSp_KeyDown(object sender, KeyEventArgs e)
        {

            if (e.KeyCode == Keys.F2)
            {
                if (GrdCustSp.Rows.Count > 1)
                {
                    SW.C1RowDelete(GrdCustSp);
                    SW.SWRowHeaderNocomp1(GrdCustSp);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                e.SuppressKeyPress = true;
                SW.C1RowInsert(GrdCustSp);
                SW.SWRowHeaderNocomp1(GrdCustSp);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(GrdCustSp, GrdCustSp.Cols.Count, 13);
                SW.SWRowHeaderNocomp1(GrdCustSp);
            }
            SW.SWRowHeaderNocomp1(GrdCustSp);
        }

        
    }
}
