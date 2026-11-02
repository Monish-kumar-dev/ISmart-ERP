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
    public partial class ReportView : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult, TmpInc;
        DataTable dt = new DataTable();
        DataTable DS = new DataTable();
        int _intIncNo;
        private int CurrentPageIndex = 1;
        private int TotalPage = 0;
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
        public ReportView()
        {
            InitializeComponent();
        }

        private void textBox2_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtCustcode_KeyPress(object sender, KeyPressEventArgs e)
        {

            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    //if (cmbSearch.Text != "")
                    //{
                    //    if (BtnSubmit.Text == "&Submit")
                    //    {
                    //        Callsearch("Customer");
                    //        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "REPORTNEW");
                    //        FrmV.Show(this);
                    //        e.Handled = true;
                    //    }
                    //}
                    //else
                    //{
                    //    MessageBox.Show("Enter The Order Type", SW.strCompanyName);
                    //   // cmbSearch.Focus();
                    //}
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                
            }
        }
        private void TxtCustcode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    //if (cmbSearch.Text != "")
                    //{
                    //    if (BtnSubmit.Text == "&Submit")
                    //    {
                    //        Callsearch("Customer");
                    //        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "REPORTNEW");
                    //        FrmV.Show(this);
                    //    }
                    //}
                    //else
                    //{
                    //    MessageBox.Show("Enter The Order Type", SW.strCompanyName);
                    //   // cmbSearch.Focus();
                    //    e.SuppressKeyPress = false;
                    //    e.Handled = true;
                    //}
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustcode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                //if (cmbSearch.Text != "")
                //{
                    
                //        Callsearch("Customer");
                //        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "REPORTNEW");
                //        FrmV.Show(this);
                  
                //}
                //else
                //{
                //    MessageBox.Show("Enter The Order Type", SW.strCompanyName);
                //    cmbSearch.Focus();
                //}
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
                    //case "Customer":
                    //    SW.SWComSearch("MarketingCallsearch", "RPTCUST", "Customer", SWOT_MFG.MdlAuto.StrAccYear, "", "", "", "", "", "", "", "");
                    //    break;
                }
            }

            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
      
        private void GetTable(string Event)
        {
            DataTable dt = new DataTable();
            dt = BL.AutoMatchProcess("Table","","");
            if (dt.Rows.Count > 0)
            {
                CmbTable.Items.Clear();
                CmbTable.Items.Add("SELECT");
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    CmbTable.Items.Add(dt.Rows[i]["TABLE_NAME"].ToString());
                }
                CmbTable.SelectedIndex = 0;   
            }
          
        }
        private void GetField(string Event,String Name)
        {
            DataTable dt = new DataTable();
            dt = BL.AutoMatchProcess("Field",CmbTable.Text,"");
            if (dt.Rows.Count > 0)
            {
                CmbField.Items.Clear();
                CmbField.Items.Add("SELECT");
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    CmbField.Items.Add(dt.Rows[i]["name"].ToString());
                }
                CmbField.SelectedIndex = 0;
            }

        }
        private void GetData(string Event)
        {
            DataTable Dt = new DataTable();
            Dt = BL.AutoMatchProcess("Data", CmbTable.Text, CmbField.Text);
            if (Dt.Rows.Count > 0)
            {
                AutoCompleteStringCollection MyCollection = new AutoCompleteStringCollection();
                for (int i = 0; i < Dt.Rows.Count; i++)
                {
                    MyCollection.Add(Dt.Rows[i][0].ToString());
                }
                RemitTxtQryVal.AutoCompleteCustomSource = MyCollection;
            }
           // SW.SWSetAutoCompletecomboBox(RemitTxtQryVal, Dt);

        }

        private void GetName(string Event)
        {
            DataTable Dt = new DataTable();
            Dt = BL.AutoMatchProcess("Data", CmbTable.Text, CmbField.Text);
            if (Dt.Rows.Count > 0)
            {
                AutoCompleteStringCollection MyCollection = new AutoCompleteStringCollection();
                for (int i = 0; i < Dt.Rows.Count; i++)
                {
                    MyCollection.Add(Dt.Rows[i][0].ToString());
                }
                RemitTxtQryVal.AutoCompleteCustomSource = MyCollection;
            }
        }
        private void GetSField(string Event, String Name)
        {
            DataTable dt = new DataTable();
            dt = BL.AutoMatchProcess("Field", CmbTable.Text, "");
            if (dt.Rows.Count > 0)
            {
                CmbSField.Items.Clear();
                CmbSField.Items.Add("SELECT");
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    CmbSField.Items.Add(dt.Rows[i]["name"].ToString());
                }
                CmbSField.SelectedIndex = 0;
            }

        }

        private void ReportView_Load(object sender, EventArgs e)
        {
            SW.SWRowHeaderNocomp(FlexGrdCustEnquiry);
            groupBox6.Visible = false;
            label19.Visible = false;
            CmbPageSize.Visible = false;

        }

        private void CmbField_SelectedIndexChanged(object sender, EventArgs e)
        {
            GetData("Data");
        }

        private void CmbTable_SelectedIndexChanged(object sender, EventArgs e)
        {
          
        }

        private void CmbTable_Click(object sender, EventArgs e)
        {
            GetTable("Table");
            
        }

        private void CmbField_Click(object sender, EventArgs e)
        {
            GetField("Field", Name);
        }
        private void button7_Click(object sender, EventArgs e)
        {
            if ((CmbSField.Text != "") && (CmbOrder.Text != ""))
            {
                RemitGenQry();
            }
            else if ((CmbSField.Text == "") && (CmbOrder.Text != ""))
            {
                MessageBox.Show("Please Select Sort By Field",SW.strCompanyName);
            }
            else if ((CmbSField.Text != "") && (CmbOrder.Text == ""))
            {
                MessageBox.Show("Please Select Sort Type", SW.strCompanyName);
            }
        }
        
        public void RemitGenQry() 
       {
        //alert('mughil');
        var ao = rbtnAND; //ctl00_mastercon_rbl_1 = OR Radio Button
        var k = CmbField;
        var c = CmbCondition;
        var q = RemitTxtGenQry;
        var tb = RemitTxtQryVal;
        //var ao = document.getElementById('ctl00_mastercon_rbl_0');
        //var k = document.getElementById('ctl00_mastercon_RemitDDLFieldLeft');
        //var c = document.getElementById('ctl00_mastercon_RemitDDLCond');
        //var q = document.getElementById('ctl00_mastercon_RemitTxtGenQry');
        //var th = document.getElementById('ctl00_mastercon_RTxtHidGenQry'); //hidden
        //var tb = document.getElementById('ctl00_mastercon_RemitTxtQryVal'); //
        //var bet = document.getElementById('ctl00_mastercon_RemittxtBetween');



        if (CmbTable.SelectedIndex == 0) 
        {
            //alert('left');
            MessageBox.Show("Select type to Append");
            //return false;
        }
        else if (CmbCondition.SelectedIndex == -1) 
        {
            MessageBox.Show("Select Condition to Append");
            //return false;

        }
        else if (String.IsNullOrEmpty(CmbOrder.Text))
        {
            MessageBox.Show("Select type to Order");
            CmbOrder.Focus();
        }
        //else if (tb.value.trim() == '') {
        //    alert('Enter the value to append ');
        //    tb.focus();
        //    return false;
        //}
        else if (String.IsNullOrEmpty(RemitTxtQryVal.Text))
        {
            MessageBox.Show("Enter the value to append");
            RemitTxtQryVal.Focus();
        }

        if (CmbCondition.Text == "between") 
        {
            //if (bet.value.trim() == "")
            //{
            //    alert('Enter the Second textbox for between  ');
            //    tb.focus();
            //    return false;
            //}
            if(String.IsNullOrEmpty(RemittxtBetween.Text))
            {
                MessageBox.Show("Enter the Second textbox for between");
                RemitTxtQryVal.Focus();
            }
        
            if (rbtnAND.Checked)
           {
               RemitTxtGenQry.Text = RemitTxtGenQry.Text + " And (" + CmbField.Text + " " + CmbCondition.Text + " " + "'" + RemitTxtQryVal.Text + "'" + " And " + "'" + RemittxtBetween.Text + "'" + ") ";
               RTxtHidGenQry.Text = RTxtHidGenQry.Text + " And (" + CmbField.Text + " between " + "'"+RemitTxtQryVal.Text+"'"+ " And " + "'"+RemittxtBetween.Text+"'"+ ") ";
            }
                        else {
                            RemitTxtGenQry.Text = RemitTxtGenQry.Text + " OR (" + CmbField.Text + " " + CmbCondition.Text + " " + RemitTxtQryVal.Text + " And " + RemittxtBetween.Text + ") ";
                            RTxtHidGenQry.Text = RTxtHidGenQry.Text + " OR (" + CmbField.Text + " between " + RemitTxtQryVal.Text + " And " + RemittxtBetween.Text + ") ";
            }


        }
        if (CmbCondition.Text == "Contains") {
            if (rbtnAND.Checked) {
                RemitTxtGenQry.Text = RemitTxtGenQry.Text + " And " + CmbField.Text + " " + CmbCondition.Text + " " + RemitTxtQryVal.Text + " ";
                RTxtHidGenQry.Text = RTxtHidGenQry.Text + " And " + CmbField.Text + " Like "+"'%" + RemitTxtQryVal.Text + "%'";
            }
            else {
                RemitTxtGenQry.Text = RemitTxtGenQry.Text + " OR " + CmbField.Text + " " + CmbCondition.Text + " " + RemitTxtQryVal.Text + " ";
                RTxtHidGenQry.Text = RTxtHidGenQry.Text + " OR " + CmbField.Text + " Like "+"'%" + RemitTxtQryVal.Text + "%'";
            }


        }
        if (CmbCondition.Text == "does not contain") {
            if (rbtnAND.Checked) {
                RemitTxtGenQry.Text = RemitTxtGenQry.Text + " And " + CmbField.Text + " " + CmbCondition.Text + " " + RemitTxtQryVal.Text + " ";
                RTxtHidGenQry.Text = RTxtHidGenQry.Text + " And " + CmbField.Text + " Not Like "+"'%" + RemitTxtQryVal.Text + "%'";
            }
            else {
                RemitTxtGenQry.Text = RemitTxtGenQry.Text + " OR " + CmbField.Text + " " + CmbCondition.Text + " " + RemitTxtQryVal.Text + " ";
                RTxtHidGenQry.Text = RTxtHidGenQry.Text + " OR " + CmbField.Text + " Not Like "+"%" + RemitTxtQryVal.Text + "%'";
            }
        }
        if (CmbCondition.Text == "does not ends with") {
            if (rbtnAND.Checked) {
                RemitTxtGenQry.Text = RemitTxtGenQry.Text + " And " + CmbField.Text + " " + CmbCondition.Text + " " + RemitTxtQryVal.Text + " ";
                RTxtHidGenQry.Text = RTxtHidGenQry.Text + " And " + CmbField.Text + "Not Like "+"'%" + RemitTxtQryVal.Text + "'";
            }
            else {
                RemitTxtGenQry.Text = RemitTxtGenQry.Text + " OR " + CmbField.Text + " " + CmbCondition.Text + " " + RemitTxtQryVal.Text + " ";
                RTxtHidGenQry.Text = RTxtHidGenQry.Text + " OR " + CmbField.Text + " Not Like "+"'%" + RemitTxtQryVal.Text + "'";
            }
        }
        if (CmbCondition.Text == "does not start with") {
            if (rbtnAND.Checked) {
                RemitTxtGenQry.Text = RemitTxtGenQry.Text + " And " + CmbField.Text + " " + CmbCondition.Text + " " + RemitTxtQryVal.Text + " ";
                RTxtHidGenQry.Text = RTxtHidGenQry.Text + " And " + CmbField.Text + " Not Like \"" + RemitTxtQryVal.Text + "%\"";
            }
            else {
                RemitTxtGenQry.Text = RemitTxtGenQry.Text + " OR " + CmbField.Text + " " + CmbCondition.Text + " " + RemitTxtQryVal.Text + " ";
                RTxtHidGenQry.Text = RTxtHidGenQry.Text + " OR " + CmbField.Text + " Not Like \"" + RemitTxtQryVal.Text + "%\"";
            }
        }
        if (CmbCondition.Text == "ends with") {
            if (rbtnAND.Checked) {
                RemitTxtGenQry.Text = RemitTxtGenQry.Text + " And " + CmbField.Text + " " + CmbCondition.Text + " " + RemitTxtQryVal.Text + " ";
                RTxtHidGenQry.Text = RTxtHidGenQry.Text + " And " + CmbField.Text + " Like "+"'%" + RemitTxtQryVal.Text +"'";

            }
            else {
                RemitTxtGenQry.Text = RemitTxtGenQry.Text + " OR " + CmbField.Text + " " + CmbCondition.Text + " " + RemitTxtQryVal.Text + " ";
                RTxtHidGenQry.Text = RTxtHidGenQry.Text + " OR " + CmbField.Text +  " Like "+"'%" + RemitTxtQryVal.Text +"'";
            }
        }
        if (CmbCondition.Text == "is equal to") {
            if (rbtnAND.Checked) {
                if (RemitTxtQryVal.Text.IndexOf(",") == -1) {
                    RemitTxtGenQry.Text = RemitTxtGenQry.Text + " And " + CmbField.Text + " " + CmbCondition.Text + " " + RemitTxtQryVal.Text + " ";
                    RTxtHidGenQry.Text = RTxtHidGenQry.Text + " And " + CmbField.Text + " = " + "'" + RemitTxtQryVal.Text + "'";
                }
                else {
                    RemitTxtGenQry.Text = RemitTxtGenQry.Text + " And " + CmbField.Text + " " + CmbCondition.Text + " " + RemitTxtQryVal.Text + " ";
                    var sp = RemitTxtQryVal.Text.Split(',');
                    RTxtHidGenQry.Text = RTxtHidGenQry.Text + " And " + CmbField.Text + " In (";
                    for (var i = 0; i < sp.Length; i++) {
                        if (i != 0) RTxtHidGenQry.Text = RTxtHidGenQry.Text + ", ";
                        RTxtHidGenQry.Text = RTxtHidGenQry.Text + "" + sp[i] + "";
                    }
                    RTxtHidGenQry.Text = RTxtHidGenQry.Text + ")";
                }
            }
            else {
                if (RemitTxtQryVal.Text.IndexOf(",") == -1) {
                    RemitTxtGenQry.Text = RemitTxtGenQry.Text + " OR " + CmbField.Text + " " + CmbCondition.Text + " " + RemitTxtQryVal.Text + " ";
                    RTxtHidGenQry.Text = RTxtHidGenQry.Text + " OR " + CmbTable.Text + " = "+  RemitTxtQryVal.Text + "";
                }
                else {
                    RemitTxtGenQry.Text = RemitTxtGenQry.Text + " OR " + CmbField.Text + " " + CmbCondition.Text + " " + RemitTxtQryVal.Text + " ";
                    var sp = RemitTxtQryVal.Text.Split(',');
                    RTxtHidGenQry.Text = RTxtHidGenQry.Text + " OR " + CmbField.Text + " In (";
                    for (var i = 0; i < sp.Length; i++) {
                        if (i != 0) RTxtHidGenQry.Text = RTxtHidGenQry.Text + ", ";
                        RTxtHidGenQry.Text = RTxtHidGenQry.Text + "" + sp[i] + "";
                    }
                    RTxtHidGenQry.Text = RTxtHidGenQry.Text + ")";
                }
            }
        }
        if (CmbCondition.Text == "is not equal to")
        {
            if (rbtnAND.Checked) {
                if (RemitTxtQryVal.Text.IndexOf(",") == -1) {
                    RemitTxtGenQry.Text = RemitTxtGenQry.Text + " And " + CmbField.Text + " " + CmbCondition.Text + " " + RemitTxtQryVal.Text + " ";
                    RTxtHidGenQry.Text = RTxtHidGenQry.Text + " And " + CmbField.Text + " <> "+"'" + RemitTxtQryVal.Text + "'";
                }
                else {
                    RemitTxtGenQry.Text = RemitTxtGenQry.Text + " And " + CmbField.Text + " " + CmbCondition.Text + " " + RemitTxtQryVal.Text + " ";
                    var sp = RemitTxtQryVal.Text.Split(',');
                    RTxtHidGenQry.Text = RTxtHidGenQry.Text + " And " + CmbField.Text + " Not In (";
                    for (var i = 0; i < sp.Length; i++) {
                        if (i != 0) RTxtHidGenQry.Text = RTxtHidGenQry.Text + ", ";
                        RTxtHidGenQry.Text = RTxtHidGenQry.Text + "" + sp[i] + "";
                    }
                    RTxtHidGenQry.Text = RTxtHidGenQry.Text + ")";
                }

            }
            else {
                if (RemitTxtQryVal.Text.IndexOf(',') == -1) {
                    RemitTxtGenQry.Text = RemitTxtGenQry.Text + " OR " + CmbField.Text + " " + CmbCondition.Text + " " + RemitTxtQryVal.Text + " ";
                    RTxtHidGenQry.Text = RTxtHidGenQry.Text + " OR " + CmbField.Text + " <> " + RemitTxtQryVal.Text + "";
                }
                else {
                    RemitTxtGenQry.Text = RemitTxtGenQry.Text + " OR " + CmbField.Text + " " + CmbCondition.Text + " " + RemitTxtQryVal.Text + " ";
                    var sp = RemitTxtQryVal.Text.Split(',');
                    RTxtHidGenQry.Text = RTxtHidGenQry.Text + " OR " + CmbField.Text + " Not In (";
                    for (var i = 0; i < sp.Length; i++) {
                        if (i != 0) RTxtHidGenQry.Text = RTxtHidGenQry.Text + ", ";
                        RTxtHidGenQry.Text = RTxtHidGenQry.Text + "\"" + sp[i] + "\"";
                    }
                    RTxtHidGenQry.Text = RTxtHidGenQry.Text + ")";
                }
            }
        }
        if (CmbCondition.Text == "is null") {
            if (rbtnAND.Checked) {
                RemitTxtGenQry.Text = RemitTxtGenQry.Text + " And " + CmbField.Text + " " + CmbCondition.Text + " " + RemitTxtQryVal.Text + " ";
                RTxtHidGenQry.Text = RTxtHidGenQry.Text + " And " + CmbField.Text + " >= " + RemitTxtQryVal.Text + "";
            }
            else {
                RemitTxtGenQry.Text = RemitTxtGenQry.Text + " OR " + CmbField.Text + " " + CmbCondition.Text + " " + RemitTxtQryVal.Text + " ";
                RTxtHidGenQry.Text = RTxtHidGenQry.Text + " OR " + CmbField.Text + " Is Null ";
            }
        }
        if (CmbCondition.Text == "starts with") {
            if (rbtnAND.Checked) {
                RemitTxtGenQry.Text = RemitTxtGenQry.Text + " And " + CmbField.Text + " " + CmbCondition.Text + " " + RemitTxtQryVal.Text + " ";
                RTxtHidGenQry.Text = RTxtHidGenQry.Text + " And " + CmbField.Text + " Like " + "'" + RemitTxtQryVal.Text + "%'";
            }
            else {
                RemitTxtGenQry.Text = RemitTxtGenQry.Text + " OR " + CmbField.Text + " " + CmbCondition.Text + " " + RemitTxtQryVal.Text + " ";
                RTxtHidGenQry.Text = RTxtHidGenQry.Text + " OR " + CmbField.Text + " Like "+"'" + RemitTxtQryVal.Text + "%'";
            }
        }
        if (CmbCondition.Text == "greater than or equal to")
        {
            if (rbtnAND.Checked) {
                RemitTxtGenQry.Text = RemitTxtGenQry.Text + " And " + CmbField.Text + " " + CmbCondition.Text + " " + RemitTxtQryVal.Text + " ";
                RTxtHidGenQry.Text = RTxtHidGenQry.Text + " And " + CmbField.Text + " >= " +"'"+ RemitTxtQryVal.Text + "'";

            }
            else {
                RemitTxtGenQry.Text = RemitTxtGenQry.Text + " OR " + CmbField.Text + " " + CmbCondition.Text + " " + RemitTxtQryVal.Text + " ";
                RTxtHidGenQry.Text = RTxtHidGenQry.Text + " OR " + CmbField.Text + " >= "+"'" + RemitTxtQryVal.Text + "'";
            }
        }
        if (CmbCondition.Text == "less than or equal to") {
            if (rbtnAND.Checked) {
                RemitTxtGenQry.Text = RemitTxtGenQry.Text + " And " + CmbField.Text + " " + CmbCondition.Text + " " + RemitTxtQryVal.Text + " ";
                RTxtHidGenQry.Text = RTxtHidGenQry.Text + " And " + CmbField.Text + " <= " + RemitTxtQryVal.Text + "";

            }
            else {
                RemitTxtGenQry.Text = RemitTxtGenQry.Text + " OR " + CmbField.Text + " " + CmbCondition.Text + " " + RemitTxtQryVal.Text + " ";
                RTxtHidGenQry.Text = RTxtHidGenQry.Text + " OR " + CmbField.Text + " <= " + RemitTxtQryVal.Text + "";
            }
        }


        RTxtHidGenQryMir.Text = RTxtHidGenQry.Text;
        //alert(q.value);
        //alert(th.value);
        //return false;
    }

        private void BindRemitDetails()
        {
            string orderby = "";
             DataSet dt0 = new DataSet();
             dt0 = BL.AutoMatchProcesss("TableSearch", CmbTable.Text,"");
                if (dt0.Tables.Count > 0)
                {

                    if (dt0.Tables[0].Rows.Count > 0)
                    {
                        if (dt0.Tables[0].Rows.Count > 0)
                        {
                            string field = "";

                            for (int i = 0; i < dt0.Tables[0].Rows.Count; i++)
                            {
                                if (field != "")
                                {
                                    field = field + "," + dt0.Tables[0].Rows[i][0].ToString();
                                }
                                else
                                {
                                    field = dt0.Tables[0].Rows[i][0].ToString();
                                    orderby = dt0.Tables[0].Rows[i][0].ToString();
                                }
                            }
                            string condition = "";
                            condition = RTxtHidGenQry.Text.ToString();
                            string Order=null;
                                if(CmbOrder.Text == "Ascending")
                                {
                                    Order="Asc";
                                }
                                else if (CmbOrder.Text == "Descending")
                                {
                                    Order = "Desc";
                                }
                            DataTable dt = new DataTable();
                            //if (button3.Text == "&Match")
                            //{
                            //    dt = BL.AutoMatchRemitDetails("", "", field, CmbTable.Text, orderby, condition, Order);
                            //}
                            //else
                            //{
                            //}
                            dt = BL.AutoMatchRemitDetails(CurrentPageIndex.ToString(), CmbPageSize.Text, field, CmbTable.Text, orderby, condition, Order,"FillGrid1");
                            string errorresult = BL.checkErrorinDatatable(dt);
                            if (errorresult == "No Error")
                            {
                                FlexGrdCustEnquiry.DataSource = dt;
                                FlexGrdCustEnquiry.Refresh();
                            }
                            else if (errorresult == "No Records")
                            {
                                FlexGrdCustEnquiry.DataSource = dt;
                                FlexGrdCustEnquiry.Refresh();
                            }
                           
                           
                        }
                    }
                   
                    //if (dt0.Tables.Count > 1)
                    //{
                    //    if (dt0.Tables[1].Rows.Count > 0)
                    //    {
                    //        CmbField.DataSource = dt0.Tables[1];
                    //        CmbField.DataTextField = "column_name";
                    //        CmbField.DataValueField = "column_name";
                    //        CmbField.DataBind();
                    //        CmbField.Items.Insert(0, "--Select--");

                    //        //DrpFields.DataSource = dt0.Tables[1];
                    //        //DrpFields.DataTextField = "column_name";
                    //        //DrpFields.DataValueField = "column_name";
                    //        //DrpFields.DataBind();
                    //        //DrpFields.Items.Insert(0, "--Select--");

                    //        RemitdrpDataType.DataSource = dt0.Tables[1];
                    //        RemitdrpDataType.DataTextField = "DATA_TYPE";
                    //        RemitdrpDataType.DataValueField = "DATA_TYPE";
                    //        RemitdrpDataType.DataBind();
                    //        RemitdrpDataType.Items.Insert(0, "--Select--");
                    //    }
                    //    else
                    //    {
                    //        RemitDDLFieldLeft.DataSource = "";
                    //        RemitDDLFieldLeft.DataBind();
                    //        RemitdrpDataType.DataSource = "";
                    //        RemitdrpDataType.DataBind();
                    //    }
                   // }
                }
        }
        private void Fiil(String Type)
        {
            string orderby = "";
            DataSet dt0 = new DataSet();
            dt0 = BL.AutoMatchProcesss("TableSearch", CmbTable.Text,"");
            if (dt0.Tables.Count > 0)
            {

                if (dt0.Tables[0].Rows.Count > 0)
                {
                    if (dt0.Tables[0].Rows.Count > 0)
                    {
                        string field = "";

                        for (int i = 0; i < dt0.Tables[0].Rows.Count; i++)
                        {
                            if (field != "")
                            {
                                field = field + "," + dt0.Tables[0].Rows[i][0].ToString();
                            }
                            else
                            {
                                field = dt0.Tables[0].Rows[i][0].ToString();
                                orderby = dt0.Tables[0].Rows[i][0].ToString();

                            }
                        }
                        string condition = "";
                        condition = RTxtHidGenQry.Text.ToString();
                        string Order = null;
                        if (CmbOrder.Text == "Ascending")
                        {
                            Order = "Asc";
                        }
                        else if (CmbOrder.Text == "Descending")
                        {
                            Order = "Desc";
                        }
                        if (Type == "FillGrid1")
                        {
                            dt = BL.AutoMatchRemitDetails(CurrentPageIndex.ToString(), CmbPageSize.Text, field, CmbTable.Text, orderby, condition, Order, "FillGrid1");
                            FlexGrdCustEnquiry.DataSource = dt;
                            FlexGrdCustEnquiry.Refresh();
                            int row = dt.Rows.Count;
                            if (row > 0)
                            {
                                for (int i = 0; i < row; i++)
                                {
                                    if (Type == "FillGrid1")
                                    {
                                        FlexGrdCustEnquiry[i + 1, 0] = dt.Rows[i]["RowNumber"].ToString();
                                    }
                                }
                            }
                        }
                            else
                            {
                                dt = BL.AutoMatchRemitDetails("", "", field, CmbTable.Text, orderby, condition, Order, "FillGrid");
                                FlexGrdCustEnquiry.DataSource = dt;
                                FlexGrdCustEnquiry.Refresh();
                            }
                            if (Type != "FillGrid1")
                            {
                                SW.SWRowHeaderNocomp(FlexGrdCustEnquiry);
                            }
                        }
                    }
                }
            }
     
        private void button5_Click(object sender, EventArgs e)
        {
            BindRemitDetails();
            groupBox6.Visible = true;
            label19.Visible = true;
            CmbPageSize.Visible = true;
            CmbPageSize.SelectedIndex = 0;
            this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
            Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
            Fiil("FillGrid1");
            TxtPageNo_Validated("", e);
            if (FlexGrdCustEnquiry.Rows.Count > 2)
            {
                TxtPageNo.Text = "1";
                TxtPageNo.ReadOnly = false;
            }
            else
            {
                TxtPageNo.Text = "1";
                TxtPageNo.ReadOnly = true;
            }
        }

        private void ReportView_FormClosing(object sender, FormClosingEventArgs e)
        {
            e.Cancel = true;
            SW.SWCallSave(this, "EXIT");
            SW.SWFormButtonStatus(this, "Exit");
        }

        private void CmbCondition_SelectedIndexChanged(object sender, EventArgs e)
        {
            GetData("Data");
            if (CmbCondition.Text == "between")
            {
                RemittxtBetween.Visible = true;
                DTP3.Visible = true;
                DTP4.Visible = true;
            }
            else
            {
                RemittxtBetween.Visible = false;
                DTP3.Visible = false;
                DTP4.Visible = false;
            }

        }

        private void BtnPrevious_Click(object sender, EventArgs e)
        {
            this.CurrentPageIndex = 1;
            TxtPageNo.Text = CurrentPageIndex.ToString();
            Fiil("FillGrid1");
        }

        private void BtnFirst_Click(object sender, EventArgs e)
        {
            if (this.CurrentPageIndex > 1)
            {
                this.CurrentPageIndex--;
                TxtPageNo.Text = CurrentPageIndex.ToString();
                Fiil("FillGrid1");
            }
        }

        private void BtnNext_Click(object sender, EventArgs e)
        {
            if (this.CurrentPageIndex < this.TotalPage)
            {
                this.CurrentPageIndex++;
                TxtPageNo.Text = CurrentPageIndex.ToString();
                Fiil("FillGrid1");
            }
        }

        private void BtnLast_Click(object sender, EventArgs e)
        {
            this.CurrentPageIndex = TotalPage;
            TxtPageNo.Text = CurrentPageIndex.ToString();
            Fiil("FillGrid1");
        }

        private void TxtPageNo_TextChanged(object sender, EventArgs e)
        {
            if (FlexGrdCustEnquiry.Rows.Count > 1)
            {
                if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
                {
                    SW.PageNovalidate(TxtPageNo, TotalPage, BtnPrevious, BtnFirst, BtnNext, BtnLast);
                    if (Convert.ToInt32(TxtPageNo.Text) > TotalPage)
                    {
                        MessageBox.Show(" Maximum pages are " + TotalPage + "");

                        if (this.TotalPage > 0)
                        {
                            this.CurrentPageIndex = 1;
                            TxtPageNo.Text = CurrentPageIndex.ToString();
                        }

                    }
                }
                else
                {
                    TxtPageNo.Clear();
                    TxtPageNo.Focus();
                }
            }
        }

        private void BtnGo_Click(object sender, EventArgs e)
        {
            if (FlexGrdCustEnquiry.Rows.Count > 1)
            {
                if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
                {
                    if (Convert.ToInt32(TxtPageNo.Text) - 1 < this.TotalPage)
                    {
                        CurrentPageIndex = Convert.ToInt32(TxtPageNo.Text);
                        Fiil("FillGrid1");
                    }
                }
                else
                {
                    MessageBox.Show("Page Number Should Not be Empty");
                }
            }
        }

        private void CmbPageSize_SelectedIndexChanged(object sender, EventArgs e)
        {
            CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
            this.CurrentPageIndex = 1;
            Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
            if (this.TotalPage > 0)
            {
                TxtPageNo.Text = "1";
            }
            Fiil("FillGrid1");
            TxtPageNo_Validated("", e);
        }

        private void TxtPageNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.PageNoNumeric(TxtPageNo, e);
        }
        private void CalculateTotalPages(int PageSize)
        {
            string orderby = "";
             DataSet dt0 = new DataSet();
             dt0 = BL.AutoMatchProcesss("TableSearch", CmbTable.Text,"");
             if (dt0.Tables.Count > 0)
             {

                 if (dt0.Tables[0].Rows.Count > 0)
                 {
                     if (dt0.Tables[0].Rows.Count > 0)
                     {
                         string field = "";

                         for (int i = 0; i < dt0.Tables[0].Rows.Count; i++)
                         {
                             if (field != "")
                             {
                                 field = field + "," + dt0.Tables[0].Rows[i][0].ToString();
                             }
                             else
                             {
                                 field = dt0.Tables[0].Rows[i][0].ToString();
                                 orderby = dt0.Tables[0].Rows[i][0].ToString();

                             }
                         }
                         string condition = "";
                         condition = RTxtHidGenQry.Text.ToString();
                         string Order = "";
                         if (CmbOrder.Text == "Ascending")
                         {
                             Order = "Asc";
                         }
                         else if (CmbOrder.Text == "Descending")
                         {
                             Order = "Desc";
                         }

                         DataTable dt = new DataTable();
                         dt = BL.AutoMatchRemitDetails("", "", field, CmbTable.Text, orderby, condition, Order, "FillGrid");
                         int rowCount = dt.Rows.Count;
                         this.TotalPage = rowCount / PageSize;
                         if (rowCount % PageSize > 0) // if remainder is more than  zero 
                         {
                             this.TotalPage += 1;
                         }
                     }
                 }
             }
        }
                  
  
        private void TxtPageNo_Validated(object sender, EventArgs e)
        {
            if (Convert.ToDouble(FlexGrdCustEnquiry.Rows.Count) > 1)
            {
                if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
                {
                    SW.PageNovalidate(TxtPageNo, TotalPage, BtnPrevious, BtnFirst, BtnNext, BtnLast);
                }
            }
        }

        private void button4_Click(object sender, EventArgs e)
        {
            RemitTxtGenQry.Clear();
            RemitTxtGenQry.Text = "";
            RTxtHidGenQry.Text = "";
            RemitTxtQryVal.Text = "";
            RTxtHidGenQryMir.Text = "";
            RemittxtBetween.Text = "";
            CmbOrder.Text = "--Select--";
            CmbField.Text = "--Select--";
            CmbCondition.Text = "--Select--";
            CmbTable.Text = "";
            CmbSField.Text = "--Select--";
            CmbReport.Text = "--Select--";
          
          
        } 
        private void fndatatype()
        {
                DataTable dt = new DataTable();
                dt = BL.getremitfielddatatype(CmbTable.Text, CmbField.Text);
              
                string errorresult = BL.checkErrorinDatatable(dt);
                if (errorresult == "No Error")
                {
                    if (dt.Rows.Count>0)
                    {
                        RemitdrpDataType.Text = dt.Rows[0][0].ToString();
                        string i = RemitdrpDataType.Text;
                    }
                }
                else if (errorresult == "No Records")
                {
                    RemitdrpDataType.SelectedIndex = 0;
                }
       
        }
        private void logicadd()
        {
            CmbCondition.Items.Clear();
            if (RemitdrpDataType.Text == "nvarchar" || RemitdrpDataType.Text == "varchar")
            {
                CmbCondition.Items.Insert(0, "--Select--");
                CmbCondition.Items.Add("is equal to");
                CmbCondition.Items.Add("is not equal to");
                CmbCondition.Items.Add("Contains");
                CmbCondition.Items.Add("starts with");
                CmbCondition.Items.Add("ends with");
            }
            else if ((RemitdrpDataType.Text == "datetime") || (RemitdrpDataType.Text == "numeric") || (RemitdrpDataType.Text == "bigint") || (RemitdrpDataType.Text == "int") || (RemitdrpDataType.Text == "float"))
            {
                CmbCondition.Items.Insert(0, "--Select--");
                CmbCondition.Items.Add("is equal to");
                CmbCondition.Items.Add("is not equal to");
                CmbCondition.Items.Add("between");
                CmbCondition.Items.Add("greater than or equal to");
                CmbCondition.Items.Add("less than or equal to");
            }
            else
            {
                CmbCondition.Items.Insert(0, "--Select--");
                CmbCondition.Items.Add("is equal to");
                CmbCondition.Items.Add("is not equal to");
                CmbCondition.Items.Add("greater than or equal to");
                CmbCondition.Items.Add("less than or equal to");
             
            }
        }

        private void CmbField_Leave(object sender, EventArgs e)
        {
            try
            {
                if (CmbField.SelectedItem != "--Select--")
                {
                    fndatatype();
                    logicadd();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP3_ValueChanged(object sender, EventArgs e)
        {
            RemitTxtQryVal.Text = Convert.ToDateTime(DTP3.Text).ToString("dd/MM/yyyy"); 
        }

        private void DTP3_Validated(object sender, EventArgs e)
        {
            if (RemitTxtQryVal.Text != "")
            {
                if (RemittxtBetween.Text != "")
                {
                    if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(RemittxtBetween.Text), Convert.ToDateTime(RemitTxtQryVal.Text), "To Date") == false)
                    {
                        RemitTxtQryVal.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));

                    }
                }
            }
        }

        private void DTP4_Validated(object sender, EventArgs e)
        {
            if (RemittxtBetween.Text != "")
            {
                if (RemitTxtQryVal.Text != "")
                {
                    if (SW.EntryDtChk("To Date", Convert.ToDateTime(RemitTxtQryVal.Text), Convert.ToDateTime(RemittxtBetween.Text), "From Date") == false)
                    {
                        RemittxtBetween.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                        if (SW.SWValidateDate(Convert.ToDateTime(RemittxtBetween.Text).ToString("MM/dd/yyyy")) == false)
                        {
                            RemittxtBetween.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                        }
                    }
                }
            }
        }

        private void DTP4_ValueChanged(object sender, EventArgs e)
        {
            RemittxtBetween.Text = Convert.ToDateTime(DTP4.Text).ToString("dd/MM/yyyy");
        }



        private void REPORT()
        {
            if (CmbReport.Text == "Plan Pending Report")
            {
                MdlAuto.CommonReport = "ViwPlanInvBal";
                CmbTable.Text = MdlAuto.CommonReport;
            }
            if (CmbReport.Text == "Enquiry Report")
            {
                MdlAuto.CommonReport = "Tbl_EnquiryDt";
                CmbTable.Text = MdlAuto.CommonReport;
            }
            if (CmbReport.Text == "Invoice Summary Report")
            {
                MdlAuto.CommonReport = "ViwInvSummary";
                CmbTable.Text = MdlAuto.CommonReport;
            }

        }

        private void CmbReport_SelectedIndexChanged(object sender, EventArgs e)
        {
            REPORT();
        }

        private void button3_Click(object sender, EventArgs e)
        {
             Fiil("FillGrid");
        }

        private void rbtnAND_CheckedChanged(object sender, EventArgs e)
        {

        }

        private void RemitTxtQryVal_FontChanged(object sender, EventArgs e)
        {

        }

        private void RemitTxtQryVal_Enter(object sender, EventArgs e)
        {
            GetData("Data");
            //SWSetAutoCompleteTextBox

        }

        private void RemitTxtQryVal_KeyPress(object sender, KeyPressEventArgs e)
        {
            GetData("Data");
        }

        private void RemitTxtQryVal_KeyDown(object sender, KeyEventArgs e)
        {
            GetData("Data");
        }

        private void RemitTxtQryVal_TextChanged(object sender, EventArgs e)
        {
            GetData("Data");
        }

        private void Cmb_SelectedIndexChanged(object sender, EventArgs e)
        {
            RemitTxtQryVal.Text = RemitTxtQryVal.Text;
        }

        private void CmbSField_Click(object sender, EventArgs e)
        {
            GetSField("Field", Name);
        }

        private void Cmb_Leave(object sender, EventArgs e)
        {  
        }

        private void button1_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();

            sfd.Filter = "Excel (*.xls)|*.xls";

            if (sfd.ShowDialog() == DialogResult.OK)
            {
                FlexGrdCustEnquiry.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void button6_Click(object sender, EventArgs e)
        {
            RemitTxtGenQry.Clear();
            RemitTxtGenQry.Text = "";
            RTxtHidGenQry.Text = "";
            RemitTxtQryVal.Text = "";
            RTxtHidGenQryMir.Text = "";
            RemittxtBetween.Text = "";
            CmbOrder.Text = "--Select--";
            CmbField.Text = "--Select--";
            CmbCondition.Text = "--Select--";
            CmbTable.Text = "";
            CmbSField.Text = "--Select--";
            CmbReport.Text = "--Select--";
            FlexGrdCustEnquiry.DataSource = null;
            FlexGrdCustEnquiry.Rows.Count = 1;
            FlexGrdCustEnquiry.Rows.Count = 2;
        }

        private void RemitTxtQryVal_Leave(object sender, EventArgs e)
        {
            if (CmbField.Text == "DbEntry" && RemitTxtQryVal.Text != "")
            {
                TxtAccName.Text = SW.SWGet_Name("AccName", CmbTable.Text, "DbEntry", RemitTxtQryVal.Text);
            }
            else if (CmbField.Text == "CrEntry" && RemitTxtQryVal.Text != "")
            {
                TxtAccName.Text = SW.SWGet_Name("AccName", CmbTable.Text, "CrEntry", RemitTxtQryVal.Text);
            }
        }

        private void RemitTxtQryVal_TextChanged_1(object sender, EventArgs e)
        {
            if (CmbField.Text == "DbEntry" && RemitTxtQryVal.Text != "")
            {
                TxtAccName.Text = SW.SWGet_Name("AccName", CmbTable.Text, "DbEntry", RemitTxtQryVal.Text);
            }
            else if (CmbField.Text == "CrEntry" && RemitTxtQryVal.Text != "")
            {
                TxtAccName.Text = SW.SWGet_Name("AccName", CmbTable.Text, "CrEntry", RemitTxtQryVal.Text);
            }

        }

     

       
    }
}
