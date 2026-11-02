using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Globalization;
using System.Data.SqlClient;
using C1.C1Excel;
using C1.Win.C1FlexGrid;
using System.Drawing.Printing;
using System.Diagnostics;

namespace SWOT_MFG
{
    public partial class FrmMailProcess : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        DataTable DtSelect = new DataTable();
        DataTable dt = new DataTable();
    
        String StrAction, ErrorResult;
        int _intIncNo;
        DataTable PageDt = new DataTable();
        public FrmMailProcess()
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
        private void FlexMailProcess_KeyDown(object sender, KeyEventArgs e)
        {
            
        }

        private void FlexMailProcess_SetupEditor(object sender, RowColEventArgs e)
        {
          
            //by using text box we are calling autocomplete for grid
            
        }

        private void FrmMailProcess_Load(object sender, EventArgs e)
        {

            try
            {
                DataTable Dt = new DataTable();
                FlexMailProcess.Cols["ScreenName"].Editor = this.textBox1;
                DtSelect = BL.MailProcesshd("AutoComplete", Dt,"","","","","","","");
                SW.SWSetAutoCompleteTextBox(textBox1, DtSelect);
                FlexMailProcess.Cols["ScreenName"].Editor = this.textBox1;
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                SW.SetFunctionalrights("Admin", "Mail Process");
                FillGrid();
                SW.SWRowHeaderNocomp(FlexMailProcess);
                if (MdlAuto.StrUserName != "SWOT" && MdlAuto.UserType.ToUpper() != "ADMIN")
                {
                    label1.Visible = false;
                    label2.Visible = false;
                    label3.Visible = false;
                    label4.Visible = false;

                    Txtserver.Visible = false;
                    TxtuserName.Visible = false;
                    TxtPassword.Visible = false;
                    txtPasswordlock.Visible = false;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString(), this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void FlexMailProcess_SetupEditor_1(object sender, RowColEventArgs e)
        {
           FlexMailProcess.Cols["ScreenName"].Editor = this.textBox1;
        }

        private void FlexMailProcess_KeyDown_1(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(FlexMailProcess);
                SW.SWRowHeaderNocomp(FlexMailProcess);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FlexMailProcess, FlexMailProcess.Cols.Count, 13);
                SW.SWRowHeaderNocomp(FlexMailProcess);
            }
            if (e.KeyCode == Keys.F2)
            {
                if (FlexMailProcess.Rows.Count > 1)
                {
                    SW.C1RowDelete(FlexMailProcess);
                    SW.SWRowHeaderNocomp(FlexMailProcess);
                }
            }
        }

        private void FrmMailProcess_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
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
                //BtnCancel_Click("Cancel", e);
                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FlexMailProcess_AfterEdit(object sender, RowColEventArgs e)
        {
            try
            {

                if (FlexMailProcess.ColSel == 1)
                {

                    int Row = FlexMailProcess.RowSel;
                    int Col = FlexMailProcess.ColSel;
                    if (Row > 0)
                    {
                        if (FlexMailProcess[Row, Col].ToString() != "")
                           {
                            string ScreenName = FlexMailProcess[Row, Col].ToString();
                            if (DtSelect.Rows.Count > 0)
                            {
                                var Results1 = from row in DtSelect.AsEnumerable()
                                               where ((row.Field<string>("ModuleDescription") == ScreenName))
                                               select row;


                                DataTable Found = new DataTable();
                                Found.Rows.Clear();
                                if (Results1.Any())
                                {
                                    Found = Results1.CopyToDataTable();
                                }
                                if (Found.Rows.Count <= 0)
                                {
                                   
                                        MessageBox.Show("This is Invalid Screen Name", SW.strCompanyName);
                                        FlexMailProcess[Row, Col] = "";
                                        return;
                                  
                                }
                                else
                                {
                                    if (CheckRepeat(ScreenName, Row) == false)
                                    {
                                        MessageBox.Show("This Screen Name Already Exist", SW.strCompanyName);
                                        FlexMailProcess[Row, Col] = "";
                                        return;
                                    }
                                }
                            }
                       }

                    }

                    
                }
                if (FlexMailProcess.ColSel == 2)
                {
                    int Row = FlexMailProcess.RowSel;
                    int Col = FlexMailProcess.ColSel;
                    if (Row > 0)
                    {
                        System.Text.RegularExpressions.Regex _EMail = new System.Text.RegularExpressions.Regex(@"^([a-zA-Z0-9_\-\.]+)@((\[[0-9]{1,3}" + @"\.[0-9]{1,3}\.[0-9]{1,3}\.)|(([a-zA-Z0-9\-]+\" + @".)+))([a-zA-Z]{2,4}|[0-9]{1,3})(\]?)$");
                        if (Convert.ToString(FlexMailProcess[Row, Col]) != "")
                        {
                            if (!_EMail.IsMatch(Convert.ToString(FlexMailProcess[Row, Col])))
                            {
                                MessageBox.Show("Enter Valid E-mail ID", SW.strCompanyName);
                                FlexMailProcess[Row, Col] = "";
                                return;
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

        private bool CheckRepeat(string Data,int Row)
        {
            bool check;
            check = true;
            for (int i = 1; i < FlexMailProcess.Rows.Count; i++)
            {
                if (Row != i)
                {
                    string Name = Convert.ToString(FlexMailProcess[i, "ScreenName"]);
                    if (Data == Name)
                    {
                        check = false;
                        return check;
                    }
                }

            }
            return check;
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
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
                if ((SWFlxGridValidate(FlexMailProcess)))
                {

                    if (FlexMailProcess.Rows.Count > 1)
                    {
                        if (ChkRev.Checked == false)
                        {
                            MessageBox.Show("Revision should not be empty");
                            return;
                        }
                        else
                        {
                            if (TxtRevRec.Text.Trim().Length == 0)
                            {
                                MessageBox.Show("Revision reason should not be empty");
                                return;
                            }
                        }
                    }
                    if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        ChangeRecord(StrAction);

                    }


                }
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

        private void InsertTable(string FlagType)
        {
           
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("ScreenName", typeof(string)));
            DtData.Columns.Add(new DataColumn("FromMail", typeof(string)));
            DtData.Columns.Add(new DataColumn("ToMail", typeof(string)));
            DtData.Columns.Add(new DataColumn("CC", typeof(string)));
            DtData.Columns.Add(new DataColumn("BCC", typeof(string)));
            DtData.Columns.Add(new DataColumn("Userid", typeof(string)));
            DtData.Columns.Add(new DataColumn("EntryDate", typeof(string)));
            for (int i = 0; i < FlexMailProcess.Rows.Count - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["ScreenName"] = Convert.ToString(FlexMailProcess[i + 1, "ScreenName"]);
                DRow["FromMail"] = Convert.ToString(FlexMailProcess[i + 1, "FromMail"]);
                DRow["ToMail"] = Convert.ToString(FlexMailProcess[i + 1, "ToMail"]);
                DRow["CC"] = Convert.ToString(FlexMailProcess[i + 1, "CC"]);
                DRow["BCC"] = Convert.ToString(FlexMailProcess[i + 1, "BCC"]);
                DRow["Userid"] = Convert.ToString(MdlAuto.StrUserName);
                DRow["EntryDate"] = Convert.ToString(SW.SWDateNow());
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }

            //if (Txtserver.Text == "") Txtserver.Text = "smtp.rediffmailpro.com";
            //if (TxtuserName.Text == "") TxtuserName.Text = "Kohila.s@swottech.in";
            //if (TxtPassword.Text == "") TxtPassword.Text = "1234";
            //if (txtPasswordlock.Text == "") txtPasswordlock.Text = "30";
            if (Txtserver.Text == "")
            {
                MessageBox.Show("ServerName Should Not be Empty");
                return;
            }
            if (TxtuserName.Text == "")
            {
                MessageBox.Show("UserName Should Not be Empty");
                return;
            }
            if (TxtPassword.Text == "")
            {
                MessageBox.Show("Password Should Not be Empty");
                return;
            }
            if (txtPasswordlock.Text == "") txtPasswordlock.Text = "30";
            DtInsert = BL.MailProcesshd(FlagType, DtAllocate, txtCustRev.Text, txtRevDt.Text, TxtRevRec.Text, Txtserver.Text, TxtuserName.Text, TxtPassword.Text,txtPasswordlock.Text);
            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {

                MessageBox.Show(" " + "" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
             
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Admin", "Mail Process");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FillGrid();
                if (MdlAuto.StrUserName != "SWOT" && MdlAuto.StrUserName != "ADMIN")
                {
                    label1.Visible = false;
                    label2.Visible = false;
                    label3.Visible = false;
                    label4.Visible = false;

                    Txtserver.Visible = false;
                    TxtuserName.Visible = false;
                    TxtPassword.Visible = false;
                    txtPasswordlock.Visible = false;
                }
         
           
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            StrAction = "Cancel";
            if (SW.SWCallSave(this, StrAction))
            {
                SW.SetFunctionalrights("Admin", "Mail Process");
                StrAction = "Cancel";
                SW.SWFormButtonStatus(this, StrAction);
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                FillGrid();
            }
        }
        private void FillGrid()
        {
            DataTable Filldt = new DataTable();
           DataTable dtFill = new DataTable();
            FlexMailProcess.Rows.Count = 1;
            FlexMailProcess.Rows.Count = 2;
            Filldt = BL.MailProcesshd("Fill", dtFill,"","","","","","","");
            if (Filldt.Rows.Count > 0)
            {
                for (int i = 0; i < Filldt.Rows.Count; i++)
                {
                    FlexMailProcess.Rows.Add();
                    FlexMailProcess[i + 1, "SlNo"] = Convert.ToInt16(i + 1);
                    FlexMailProcess[i + 1, "ScreenName"] = Filldt.Rows[i]["TransactionName"].ToString();
                    FlexMailProcess[i + 1, "FromMail"] = Filldt.Rows[i]["FromMail"].ToString();
                    FlexMailProcess[i + 1, "ToMail"] = Filldt.Rows[i]["Tomail"].ToString();
                    FlexMailProcess[i + 1, "CC"] = Filldt.Rows[i]["CC"].ToString();
                    FlexMailProcess[i + 1, "BCC"] = Filldt.Rows[i]["BCC"].ToString();
                    Txtserver.Text = Filldt.Rows[i]["SmtpServer"].ToString();
                    TxtuserName.Text = Filldt.Rows[i]["UserName"].ToString();
                    TxtPassword.Text = Filldt.Rows[i]["Password"].ToString();
                    txtPasswordlock.Text = Filldt.Rows[i]["PasswordLockDays"].ToString();
                }



            }

            if (FlexMailProcess.Rows.Count > 1)
            //if (StrAction != "Save")
            {
                SW.SWFormButtonStatus(this, "Update");

                LblRevNo.Visible = false;
                txtCustRev.Visible = false;
                ChkRev.Visible = false;
                LblRevDate.Visible = false;
                txtRevDt.Visible = false;
                LblS3.Visible = false;
                LblRevRec.Visible = false;
                TxtRevRec.Visible = false;
                ChkRev.Visible = true;
                LblS3.Visible = false;
            }
            else
            {
                LblRevNo.Visible = false;
                txtCustRev.Visible = false;
                ChkRev.Visible = false;
                LblRevDate.Visible = false;
                txtRevDt.Visible = false;
                LblS3.Visible = false;
                TxtRevRec.Visible = false;
                LblRevRec.Visible = false;
                ChkRev.Visible = false;
            }
        }

        private void ChkRev_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkRev.Checked == true)
            {
                LblRevNo.Visible = true;
                txtCustRev.Visible = true;
                LblRevDate.Visible = true;
                txtRevDt.Visible = true;
                LblS3.Visible = true;
                TxtRevRec.Visible = true;
                LblRevRec.Visible = true;

                txtRevDt.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                int count = 0;
                SqlConnection con;
                con = SW.SwotConnection();
                con.Open();
                SqlCommand cmd = new SqlCommand("Select Max(RevNo) as 'RevNo' From Tbl_MailProcess ", con);
                SqlDataReader dr;
                dr = cmd.ExecuteReader();

                while (dr.Read())
                {
                    if (dr["RevNo"] == DBNull.Value)
                    {
                        count = 1;
                    }
                    else
                    {
                        count = Convert.ToInt32(dr["RevNo"].ToString());
                        count += 1;
                    }
                }
                txtCustRev.Text = count.ToString();
                dr.Close();
                con.Close();
            }
            else
            {
                LblRevNo.Visible = false;
                txtCustRev.Visible = false;
                LblRevDate.Visible = false;
                txtRevDt.Visible = false;
                LblS3.Visible = false;
                TxtRevRec.Visible = false;
                LblRevRec.Visible = false;
            }
        }


        public bool SWFlxGridValidate(C1FlexGrid Grd)
        {
            bool valids = true;
            try
            {
                int i = 2;
                int j = 0;
                string tags = null;
                string tags1 = null;
                bool flags = false;

                for (i = 1; i <= Grd.Rows.Count - 1; i++)
                {
                    if (Grd.Rows[i][1] == null) Grd.Rows[i][1] = ""; 
                    if (Grd.Rows[i][1].ToString() != "Forget Password" &&  Grd.Rows[i][1].ToString() != "Payment Advice")
                    {
                        for (j = 1; j <= Grd.Cols.Count - 1; j++)
                        {
                            if (!string.IsNullOrEmpty(Convert.ToString(Grd.Tag)))
                            {
                                tags = Grd.Tag.ToString();
                                tags1 = tags.Substring(j - 1, 1);
                                if (tags1 == "S")
                                {
                                    if (Grd.Rows[i].IsNew && i != 1)
                                    {
                                        flags = false;
                                    }
                                    else if (Grd[i, j] != null && Convert.ToString(Grd[i, j]) != "")
                                    {
                                        flags = false;
                                    }
                                    else if (!string.IsNullOrEmpty(Convert.ToString(Grd[i, j])))
                                    {
                                        flags = false;
                                    }
                                    else
                                    {
                                        flags = true;

                                    }
                                }
                                if (tags1 == "N")
                                {
                                    if (Grd.Rows[i].IsNew && i != 1)
                                    {
                                        flags = false;
                                    }
                                    else if (Grd[i, j] != null)
                                    {
                                        if (SW.IsNumeric(Convert.ToString(Grd[i, j])) && Convert.ToDouble(Grd[i, j]) != 0.00)
                                        {
                                            flags = false;
                                            if (Convert.ToDouble(Grd[i, j]) == 0)
                                            {
                                                flags = true;

                                            }
                                        }
                                        else
                                        {
                                            flags = true;

                                        }
                                    }
                                    else if (!string.IsNullOrEmpty(Convert.ToString(Grd[i, j])))
                                    {
                                        if (SW.IsNumeric(Convert.ToString(Grd[i, j])))
                                        {
                                            flags = false;
                                        }
                                        else
                                        {
                                            flags = true;

                                        }
                                    }
                                    else
                                    {
                                        flags = true;
                                    }
                                }
                                if (tags1 == "D")
                                {
                                    if (Grd.Rows[i].IsNew && i != 1)
                                    {
                                        flags = false;
                                    }
                                    else if (Grd[i, j] != null)
                                    {
                                        string s = Grd[i, j].ToString();
                                        if (SW.IsDateNew(Convert.ToDateTime(Grd[i, j]).ToString()) && Convert.ToString(Grd[i, j]) != "")
                                        {
                                            flags = false;
                                        }
                                        else
                                        {
                                            flags = true;
                                        }
                                    }
                                    else if (!string.IsNullOrEmpty(Convert.ToString(Grd[i, j])))
                                    {
                                        if (SW.IsDateNew(Convert.ToString(Grd[i, j])))
                                        {
                                            flags = false;
                                        }
                                        else
                                        {
                                            flags = true;
                                        }
                                    }
                                    else
                                    {
                                        flags = true;
                                    }
                                }
                            }

                            if ((flags == true))
                            {
                                MessageBox.Show(Grd.Cols[j].Caption + " should not be empty", SW.strCompanyName);
                                valids = false;
                                Grd.Focus();
                                // Grd.ColSel = Convert.ToInt32(Grd.Cols[j]);
                                Grd.Select(i, j);


                                goto retval;
                            }
                        }
                    }
                    //retval:SW
                    //return valids;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        retval:
            return valids;
        }

        private void FlexMailProcess_BeforeEdit(object sender, RowColEventArgs e)
        {
            try
            {

                if (FlexMailProcess.ColSel == 3)
                {

                    int Row = FlexMailProcess.RowSel;
                    int Col = FlexMailProcess.ColSel;
                    if (Row > 0)
                    {
                        if (FlexMailProcess[Row, 1] != null)
                        {
                            if (FlexMailProcess[Row, 1].ToString() != "")
                            {
                                string ScreenName = FlexMailProcess[Row, 1].ToString();
                                if (ScreenName == "Forget Password")
                                {
                                    e.Cancel = true;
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
      
       
              
    }
}
