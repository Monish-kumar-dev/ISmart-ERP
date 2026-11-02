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



namespace SWOT_MFG
{
    public partial class FrmStorageLocationRpt : Form
    {
        string c;
        SWOTCommon SW = new SWOTCommon();
        
        string qry = null,txtVal="";
        int HIndex = 0, VIndex = 0;
        Blayer BL = new Blayer();
        string loC = "";
        SqlConnection con;
        SqlCommand cmd;
        SqlDataReader dr;
        string sqlqry = null;
        int MCount = 2;

        public FrmStorageLocationRpt()
        {
            InitializeComponent();
        }

    


        private void btnBay_Click(object sender, EventArgs e)
        {
          
            if (txtBay.Text != "")
            {
                try
                {
                    int LastBay = 0;

                    con = SW.SwotConnection();
                    con.Open();
                    sqlqry = "Select max(MaxBayIndex) as Cnt from Tbl_BayLocDetails";
                    cmd = new SqlCommand(sqlqry, con);
                    dr = cmd.ExecuteReader();
                    if (dr.Read() && dr["Cnt"] != DBNull.Value)
                    {
                        LastBay = Convert.ToInt16(dr["Cnt"].ToString());
                    }
                    else
                    {
                        LastBay = 0;
                    }
                    dr.Close();
                    con.Close();


                    if (txtBay.Text != "")
                    {
                        int Startval = 0;
                        if (LastBay > 0)
                        {
                            Startval = LastBay;
                        }

                        for (int i = Startval; i < LastBay + Convert.ToInt16(txtBay.Text); i++)
                        {
                            Button button = new Button();

                            if (LastBay == 0)
                            {
                                button.Location = new Point(75, 30 + i * 50);
                            }
                            else
                            {
                                button.Location = new Point(75, HIndex + 25);
                            }
                            if (i <= 25)
                            {
                                c = Convert.ToChar(i + 65).ToString();
                            }
                            else if (i > 25 && i <= 51)
                            {
                                c = 'A' + Convert.ToChar((i - 25) + 64).ToString();
                            }
                            else if (i > 50 && i <= 76)
                            {
                                c = 'B' + Convert.ToChar((i - 50) + 64).ToString();
                            }
                            else if (i > 75 && i <= 101)
                            {
                                c = 'C' + Convert.ToChar((i - 75) + 64).ToString();
                            }
                            else if (i > 100 && i <= 126)
                            {
                                c = 'D' + Convert.ToChar((i - 100) + 64).ToString();
                            }

                            //button.Text = Convert.ToString(c).ToUpper();
                            //button.BackColor = System.Drawing.Color.LightBlue;
                            //MasterPanel.Controls.Add(button);

                            con = SW.SwotConnection();
                            con.Open();
                            qry = "Insert into Tbl_BayLocDetails(Bay,LocFlag,MaxBayIndex)values('" + Convert.ToString(c) + "','Bay'," + Convert.ToInt16(i + 1) + ")";
                            cmd = new SqlCommand(qry, con);
                            dr = cmd.ExecuteReader();
                            dr.Close();

                        }
                        con.Close();
                        MessageBox.Show("Bay Created Successfully", SW.strCompanyName);
                        txtBay.Clear();
                        txtLevel.Clear();
                        txtLocation.Clear();

                    }

                    else
                    {
                        MessageBox.Show("Enter No Of Bay", SW.strCompanyName);
                        return;
                    }

                    if (txtLocation.Text != "")
                    {
                        for (int i = 0; i < Convert.ToInt16(txtLocation.Text); i++)
                        {
                            Button button = new Button();
                            button.Location = new Point(160 + i * 80, 30);
                            button.Text = "U" + Convert.ToInt16(i + 1);
                            button.BackColor = System.Drawing.Color.LightBlue;
                            //this.Controls.Add(button);
                            MasterPanel.Controls.Add(button);
                        }
                    }

                }
                catch (Exception ex)
                {
                    MessageBox.Show(ex.Message.ToString());
                }

            }
            else
            {
                MessageBox.Show("Bay Should Be Must",SW.strCompanyName);
                return;
            }




        }

        

        private void btnLocation_Click(object sender, EventArgs e)
        {
            try
            {
                string varLoc = "";
                if (txtStoLoccode.Text == "")
                {
                    MessageBox.Show("Storage Location Should Be Must");
                    return;
                
                }



                if (txtBay.Text != "")
                {
                    if (txtLocation.Text != "" && txtBay.Text != "")
                    {


                        int LastLoc = 1, LastLocIndx = 1;
                        con = SW.SwotConnection();
                        con.Open();
                        qry = "Select max(MaxLoc) as MaxLoc  from Tbl_BayLocDetails where Bay='" + txtBay.Text + "' and LocFlag='LastLocation'";
                        cmd = new SqlCommand(qry, con);
                        dr = cmd.ExecuteReader();
                        if (dr.Read() && dr["MaxLoc"] != DBNull.Value)
                        {
                            LastLoc = Convert.ToInt16(dr["MaxLoc"].ToString()) + 1;
                            LastLocIndx = Convert.ToInt16(dr["MaxLoc"].ToString()) + Convert.ToInt16(txtLocation.Text);
                        }
                        else
                        {
                            LastLocIndx = Convert.ToInt16(txtLocation.Text);
                            LastLoc = 1;

                        }
                        dr.Close();
                        con.Close();



                        if (LastLoc == 1) // First Time  Location Creation
                        {
                            con = SW.SwotConnection();
                            con.Open();
                            qry = "Update Tbl_BayLocDetails Set MaxLoc=" + Convert.ToInt16(txtLocation.Text) + ",LocFlag='LastLocation' where Bay='" + Convert.ToString(txtBay.Text) + "' ";
                            cmd = new SqlCommand(qry, con);
                            dr = cmd.ExecuteReader();
                            dr.Close();
                            con.Close();


                            for (int i = 1; i <= Convert.ToInt16(txtLocation.Text); i++)
                            {
                                varLoc = Convert.ToInt16(i).ToString();// +"" + Convert.ToString(txtBay.Text);
                                con = SW.SwotConnection();
                                con.Open();
                                qry = "Insert into Tbl_BayLocDetails(Bay,Location,LocFlag,MaxLoc,LocIndex,StorageLocCode)values('" + txtBay.Text + "','" + varLoc + "','LastLocation'," + Convert.ToInt16(txtLocation.Text) + " ," + Convert.ToInt16(i) + ",'" + txtStoLoccode.Text + "')";
                                cmd = new SqlCommand(qry, con);
                                dr = cmd.ExecuteReader();
                            }


                        }
                        else
                        {
                            con = SW.SwotConnection();
                            con.Open();
                            qry = "Update Tbl_BayLocDetails Set MaxLoc=" + Convert.ToInt16(LastLocIndx) + ",LocFlag='LastLocation' where Bay='" + Convert.ToString(txtBay.Text) + "' ";
                            cmd = new SqlCommand(qry, con);
                            dr = cmd.ExecuteReader();
                            dr.Close();
                            con.Close();


                            for (int i = LastLoc; i <= Convert.ToInt16(LastLocIndx); i++)
                            {
                                varLoc = Convert.ToInt16(i).ToString();// +"" + Convert.ToString(txtBay.Text);
                                con = SW.SwotConnection();
                                con.Open();
                                qry = "Insert into Tbl_BayLocDetails(Bay,Location,LocFlag,MaxLoc,LocIndex,StorageLocCode)values('" + txtBay.Text + "','" + varLoc + "','LastLocation'," + Convert.ToInt16(LastLocIndx) + "," + Convert.ToInt16(i) + ",'" + txtStoLoccode.Text + "')";
                                cmd = new SqlCommand(qry, con);
                                dr = cmd.ExecuteReader();
                            }
                        }


                        MessageBox.Show("Location Created Successfully", SW.strCompanyName);
                        txtBay.Clear();
                        txtLevel.Clear();
                        txtLocation.Clear();

                    }
                    else
                    {
                        MessageBox.Show("Bay and Location Should Be Must :", SW.strCompanyName);
                        return;
                    }


                }
                else
                {

                    MessageBox.Show("Bay and Location Should Be Must :", SW.strCompanyName);
                    return;


                }
            }
            
            
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void btnLevel_Click(object sender, EventArgs e)
        {
            int MaxLevelIndex=1,LastLevel=1;
            int LevelLength = 0;
            int IncNo = 0;
            string LevelTxt="";
            try
            {
                string varLevel = "", varLevelText;

                
                if(txtBay.Text.Length == 1)
                {
                    IncNo = Convert.ToInt16(txtLocation.Text);
              
                }
                else if (txtBay.Text.Length == 2)                  
                {
                    IncNo = Convert.ToInt16(txtLocation.Text);//.Substring(0, txtLocation.Text.Length - 2));
              
                 }
                DataTable dt = new DataTable();


                dt = getdata();
                if (dt.Rows.Count > 1)
                {

                    updatedata();
                }
                // First Time Level Creation
                if (txtBay.Text != "" && txtLevel.Text != "" && txtLocation.Text != "" && ChkNewLevel.Checked == false)
                {


                    for (int i = 1; i <= Convert.ToInt16(txtLevel.Text); i++)
                    {
                        


                        if (txtLocation.Text.Length == 3)
                        {

                            LevelTxt = txtLocation.Text.Substring(1, 2);
                        }
                        else
                        {
                            LevelTxt = txtLocation.Text;//.Substring(Convert.ToInt16(txtLocation.Text), 1);

                        }

                        if (i <= 25)
                        {
                            c = Convert.ToChar(i + 64).ToString();
                        }
                        else if (i > 25 && i <= 51)
                        {
                            c = 'A' + Convert.ToChar((i - 25) + 64).ToString();
                        }
                        else if (i > 50 && i <= 76)
                        {
                            c = 'B' + Convert.ToChar((i - 50) + 64).ToString();
                        }
                        else if (i > 75 && i <= 101)
                        {
                            c = 'C' + Convert.ToChar((i - 75) + 64).ToString();
                        }
                        else if (i > 100 && i <= 126)
                        {
                            c = 'D' + Convert.ToChar((i - 100) + 64).ToString();
                        }

                        //if (i == 1)
                        //{
                        //    varLevelText = "L" + "" + Convert.ToString(LevelTxt);
                        //}
                        //else if (i == 2)
                        //{
                        //    varLevelText = "M" + "" + Convert.ToString(LevelTxt);
                        //}
                        //else if (i == 3)
                        //{
                        //    varLevelText = "U" + "" + Convert.ToString(LevelTxt);
                        //}
                        //else
                        //{
                        varLevelText = c;//+ "" + Convert.ToInt16(i);
                        //}

                        varLevel = Convert.ToString(txtBay.Text) + "" + Convert.ToString(txtLocation.Text) + varLevelText;// + Convert.ToInt16(i);

                        con = SW.SwotConnection();
                        con.Open();
                        qry = "Insert into Tbl_LevelDetails(BayID,LocationID,LevelText,LevelIndex,LevelMaxIndex,BlockStatus,SpaceStatus,IncNo,StorageLocCode)values('" + txtBay.Text + "','" + txtLocation.Text + "','" + Convert.ToString(varLevelText) + "','" + Convert.ToString(varLevel) + "'," + Convert.ToInt16(i) + ",0,0," + Convert.ToInt16(IncNo) + ",'" + txtStoLoccode.Text + "')";
                        cmd = new SqlCommand(qry, con);
                        dr = cmd.ExecuteReader();
                    }


                    MessageBox.Show("Level Created Successfully", SW.strCompanyName);
                    txtBay.Clear();
                    txtLevel.Clear();
                    txtLocation.Clear();
                }
                else if (txtBay.Text != "" && txtLevel.Text != "" && txtLocation.Text != "" && ChkNewLevel.Checked == true)
                {

                    con = SW.SwotConnection();
                    con.Open();
                    qry = "Select max(LevelMaxIndex)as Cnt  from Tbl_LevelDetails where BayId='" + Convert.ToString(txtBay.Text) + "' and LocationID='" + Convert.ToString(txtLocation.Text) + "'";
                    cmd = new SqlCommand(qry, con);
                    dr = cmd.ExecuteReader();
                    if (dr.Read() && dr["Cnt"] != DBNull.Value)
                    {
                        LastLevel = Convert.ToInt16(dr["Cnt"].ToString());
                        MaxLevelIndex = Convert.ToInt16(dr["Cnt"].ToString()) + Convert.ToInt16(txtLevel.Text);
                    }
                    dr.Close();
                    con.Close();


                    for (int i = LastLevel + 1; i <= Convert.ToInt16(MaxLevelIndex); i++)
                    {
                        //varLevel = Convert.ToString(txtBay.Text) + "" + Convert.ToString(txtLocation.Text) + "L" + Convert.ToInt16(i);

                        int LoccationNo = Convert.ToInt16(SW.SWGet_Name("LocIndex", "Tbl_BayLocDetails", "Location", Convert.ToString(txtLocation.Text)));

                        if (i <= 25)
                        {
                            c = Convert.ToChar(i + 64).ToString();
                        }
                        else if (i > 25 && i <= 51)
                        {
                            c = 'A' + Convert.ToChar((i - 25) + 64).ToString();
                        }
                        else if (i > 50 && i <= 76)
                        {
                            c = 'B' + Convert.ToChar((i - 50) + 64).ToString();
                        }
                        else if (i > 75 && i <= 101)
                        {
                            c = 'C' + Convert.ToChar((i - 75) + 64).ToString();
                        }
                        else if (i > 100 && i <= 126)
                        {
                            c = 'D' + Convert.ToChar((i - 100) + 64).ToString();
                        }
                        
                        //if (i == 1)
                        //{
                        //    varLevelText = "L" + "" + Convert.ToString(LoccationNo);
                        //}
                        //else if (i == 2)
                        //{
                        //    varLevelText = "M" + "" + Convert.ToString(LoccationNo);
                        //}
                        //else if (i == 3)
                        //{
                        //    varLevelText = "U" + "" + Convert.ToString(LoccationNo);
                        //}
                        //else
                        //{
                        //    varLevelText = "L" + "" + Convert.ToInt16(i);
                        //}
                         varLevelText = c;

                         varLevel = Convert.ToString(txtBay.Text) + "" + Convert.ToString(txtLocation.Text) + varLevelText;// + Convert.ToInt16(i);

                        con = SW.SwotConnection();
                        con.Open();
                        qry = "Insert into Tbl_LevelDetails(BayID,LocationID,LevelText,LevelIndex,LevelMaxIndex,BlockStatus,SpaceStatus,IncNo,StorageLocCode)values('" + txtBay.Text + "','" + txtLocation.Text + "','" + Convert.ToString(varLevelText) + "','" + Convert.ToString(varLevel) + "'," + Convert.ToInt16(i) + ",0,0," + Convert.ToInt16(IncNo) + ",'" + txtStoLoccode.Text + "')";
                        cmd = new SqlCommand(qry, con);
                        dr = cmd.ExecuteReader();
                    }

                    MessageBox.Show("Level Created Successfully", SW.strCompanyName);
                    txtBay.Clear();
                    txtLevel.Clear();
                    txtLocation.Clear();
                }
                else
                {
                    MessageBox.Show("Bay,Location and Level Should Be Must", SW.strCompanyName);
                    return;
                }

            



            }
            catch(Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public DataTable getdata()
        {
            SWOTCommon swotcom = new SWOTCommon();

            DataTable dt1 = new DataTable();
            using (SqlConnection SWConnection = SW.SwotConnection())
            {
                SWConnection.Open();
                string str = "select * from Tbl_LevelDetails where BayId = '" + txtBay .Text  +"'";
                SqlDataAdapter ad = new SqlDataAdapter(str, SWConnection);
                ad.Fill(dt1);
            }
            return dt1;
           

        }

        public void  updatedata()
        {
            try
            {
                con = SW.SwotConnection();
                con.Open();
                string str = "delete from  Tbl_LevelDetails where BayId = '" + txtBay.Text + "' and LocationId = '" + txtLocation.Text + "'";
                cmd = new SqlCommand(str, con);
                cmd.ExecuteNonQuery();
                con.Close();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
           

        }

        private void frmConfiguration_Load(object sender, EventArgs e)
        {
            timer1.Interval = (30000); //For checking, I have set the interval to 30 sec. It actually needs to be 15 minutes.
            timer1.Enabled = true;
            timer1.Start(); 
            CmbFill();
            Cmbtext.SelectedIndex = 0;
            Cmbtext.SelectedIndex = -1;
           // ConfigGen();
        }


        private void CmbFill()
        {
            DataTable Dt1 = new DataTable();
            Dt1 = BL.SelectStorageReport("", "", "OutwardCombo");
            Cmbtext.Items.Clear();
            if (Dt1.Rows.Count > 0)
            {
                Cmbtext.Items.Add("");
                for (int j = 0; j < Dt1.Rows.Count; j++)
                {
                    Cmbtext.Items.Add(Dt1.Rows[j]["BussinessVertical"].ToString());
                }
            }
        }


        private void ConfigGen()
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
                Pic1.Visible = false;
               
                int MaxLocCount = 0, BayXAxies = 200,MaxLevelCount=0;
                int levelYAxies = 0;
                string BayCode = "", LocCode = "";
                DataTable Dt1 = new DataTable();
                DataTable Dt2 = new DataTable();
                DataTable Dt3 = new DataTable();
                DataTable Dt4 = new DataTable();
                 DataTable Dt5 = new DataTable();
                 DataTable Dt6 = new DataTable();
                int k = 0;
                levelYAxies = 20;
                Dt6 = BL.SelectStorageReport(Cmbtext.Text, "", "OutwardFillGridCount");
                if (Dt6.Rows.Count > 0)
                {
                    Lblnewcount.Text = "(" + Convert.ToString(Dt6.Rows[0]["cnt"]) + ")";
                }

                Dt1 = BL.SelectStorageReport(Cmbtext.Text, "", "OutwardFillGrid"); 
                if (Dt1.Rows.Count > 0)
                {
                    for (int j = 0; j < Dt1.Rows.Count; j++)
                    {
                        if (j % 1 == 0)
                        {
                            BayXAxies = 10;
                            k = 0;
                            levelYAxies = levelYAxies + 50;
                        }

                        Button BayButton = new Button();
                        BayButton.Width = 350;
                        BayButton.Height = 40;
                        BayButton.Location = new Point(BayXAxies + 350 * k, levelYAxies);
                        //BayButton.Text = "WoNo : " + "  " + Convert.ToString(Dt1.Rows[j]["WO"]) + "  " + "Item :" + Convert.ToString(Dt1.Rows[j]["PartName"]) + "  " + "Qty :" + Convert.ToString(Dt1.Rows[j]["Qty"]) + "  " + "DueDate : " +  Convert.ToString(Dt1.Rows[j]["DueDate"])+" ";
                        BayButton.Text = Convert.ToString(Dt1.Rows[j]["WO"]) + "  " + Convert.ToString(Dt1.Rows[j]["CustomerName"]) + "  " + Convert.ToString(Dt1.Rows[j]["PartName"]) + "  " + Convert.ToString(Dt1.Rows[j]["Qty"]) + "  " + Convert.ToString(Dt1.Rows[j]["DueDate"]) + " ";

                        BayButton.TextAlign = System.Drawing.ContentAlignment.MiddleLeft;   
                        BayButton.Name =   Convert.ToString(Dt1.Rows[j]["StkLabel"]);
                        //if (Convert.ToDouble(Dt1.Rows[j]["Qty"]) > 0)
                        //{
                            BayButton.BackColor = Color.PaleGreen;
                            BayButton.ForeColor = Color.Black;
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
                
                MCount=MCount+1;
                if (MCount == 8)
                {
                    MCount = 4;
                }

                Dt2 = BL.SelectStorageReport(Cmbtext.Text, MCount.ToString(), "Month1");

                //Dt3 = BL.SelectStorageReport(Cmbtext.Text, "", "Month2");
                //Dt4 = BL.SelectStorageReport(Cmbtext.Text, "", "Month3");
                GrdMonth1.DataSource = null;
              
                if (Dt2.Rows.Count > 0)
                {
                    GrdMonth1.DataSource = Dt2;
                }
               
                GrdMonth1.AutoSizeCols();

                Dt5 = BL.SelectStorageReport(Cmbtext.Text, MCount.ToString(), "Mtitle");
                 if (Dt5.Rows.Count > 0)
                 {

                     lblM1.Text =  Convert.ToString(Dt5.Rows[0]["Mon"]);
                   
                 }

                
                //GrdMonth1.Rows.Count = 1;
                //GrdMonth3.Rows.Count = 1;
                //GrdMonth2.Rows.Count = 1;
                //GrdMonth3.Cols.Count = 0;
                //GrdMonth1.Cols.Count = 0;
                //GrdMonth2.Cols.Count = 0;
                //if (Dt2.Rows.Count > 0)
                //{
                //    for (int i = 0; i < Dt2.Rows.Count; i++)
                //    {
                //        GrdMonth1.Cols.Count += 1;
                //        GrdMonth2.Cols.Count += 1;
                //        GrdMonth3.Cols.Count += 1;
                //        GrdMonth3[0, GrdMonth3.Cols.Count - 1] = Dt2.Rows[i]["BussinessVertical"].ToString();
                //        GrdMonth2[0, GrdMonth2.Cols.Count - 1] = Dt2.Rows[i]["BussinessVertical"].ToString();
                //        GrdMonth1[0, GrdMonth1.Cols.Count - 1] = Dt2.Rows[i]["BussinessVertical"].ToString();

                //    }
                //    GrdMonth1.AutoSizeCols();
                //    GrdMonth2.AutoSizeCols();
                //    GrdMonth3.AutoSizeCols();
                //}


                //int k1 = 0;
                //levelYAxies = 20;
                //Dt2 = BL.SelectStorageReport("", "", "OutwardFillGrid2");
                //if (Dt2.Rows.Count > 0)
                //{
                //    for (int j1 = 0; j1 < Dt2.Rows.Count; j1++)
                //    {


                //        if (j1 % 2 == 0)
                //        {
                //            BayXAxies = 10;
                //            k1 = 0;
                //            levelYAxies = levelYAxies + 100;
                //        }

                //        Button BayButton1 = new Button();
                //        BayButton1.Width = 225;
                //        BayButton1.Height = 115;
                //        BayButton1.Location = new Point(BayXAxies + 225 * k1, levelYAxies);
                //        BayButton1.Text = "WoNo : " + Convert.ToString(Dt2.Rows[j1]["PONo"]) + Environment.NewLine + "Item Code :" + Convert.ToString(Dt2.Rows[j1]["partname"]) + Environment.NewLine + "Qty :" + Convert.ToString(Dt2.Rows[j1]["Qty"]) + Environment.NewLine + " ";
                //        BayButton1.Name = Convert.ToString(Dt2.Rows[j1]["StkLabel"]);
                //        BayButton1.TextAlign = System.Drawing.ContentAlignment.MiddleLeft;
                //        if (Convert.ToDouble(Dt2.Rows[j1]["Qty"]) > 0)
                //        {
                //            BayButton1.BackColor = Color.Green;
                //            BayButton1.ForeColor = Color.White;
                //        }
                //        else
                //        {
                //            BayButton1.BackColor = Color.Orange;
                //            BayButton1.ForeColor = Color.White;
                //        }
                //        k1 = k1 + 1;
                //        //  BayButton.BackgroundImage = ((System.Drawing.Image)(Resources.green));
                //        Masterpanel2.Controls.Add(BayButton1);
                //        //BayButton.Click += new EventHandler(NewButton_Click);

                //    }
                //}
                //int k2 = 0;
                //levelYAxies = 20;
                //Dt3 = BL.SelectStorageReport("", "", "OutwardFillGrid1");
                //if (Dt3.Rows.Count > 0)
                //{
                //    for (int j2 = 0; j2 < Dt3.Rows.Count; j2++)
                //    {


                //        if (j2 % 2 == 0)
                //        {
                //            BayXAxies = 10;
                //            k2 = 0;
                //            levelYAxies = levelYAxies + 100;
                //        }

                //        Button BayButton2 = new Button();
                //        BayButton2.Width = 225;
                //        BayButton2.Height = 115;
                //        BayButton2.Location = new Point(BayXAxies + 225 * k2, levelYAxies);
                //        BayButton2.Text = "WoNo : " + Convert.ToString(Dt3.Rows[j2]["WO"]) + Environment.NewLine + "Item Code :" + Convert.ToString(Dt3.Rows[j2]["PartName"]) + Environment.NewLine + "Qty :" + Convert.ToString(Dt3.Rows[j2]["Qty"]) + Environment.NewLine + "DueDate : ";
                //        BayButton2.Name = Convert.ToString(Dt3.Rows[j2]["StkLabel"]);
                //        BayButton2.TextAlign = System.Drawing.ContentAlignment.MiddleLeft;
                //        if (Convert.ToDouble(Dt3.Rows[j2]["Qty"]) > 0)
                //        {
                //            BayButton2.BackColor = Color.Orange;
                //            BayButton2.ForeColor = Color.White;
                //        }
                //        else
                //        {
                //            BayButton2.BackColor = Color.Orange;
                //            BayButton2.ForeColor = Color.White;
                //        }
                //        k2 = k2 + 1;
                //        //  BayButton.BackgroundImage = ((System.Drawing.Image)(Resources.green));
                //        Masterpanel3.Controls.Add(BayButton2);
                //        //BayButton.Click += new EventHandler(NewButton_Click);

                //    }
                //}


            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }
     //   Convert.ToString(GrdflxSCPO[selectedRow, 1])

        private void ConfigGen1(String Btntext)
        {
            try
            {
                DataTable Dt1 = new DataTable();
                DataTable Dt2 = new DataTable();
                DataTable Dt3 = new DataTable();
                String WoNo = "";
                String WoNo1 = "";
                String Item = "";
                String InWo = "";
                String Mould = "";
                String Item1 = "";
                String JobcardNo = "";
                Dt3 = BL.SelectStorageReportProd(Convert.ToString(Btntext), "", "OutwardFillGridData", "");
                if (Dt3.Rows.Count > 0)
                {
                    WoNo = Convert.ToString(Dt3.Rows[0]["WoNo"]);
                    Item = Convert.ToString(Dt3.Rows[0]["Itemcode"]);
                    Item1 = Convert.ToString(Dt3.Rows[0]["IWoNo"]);
                    WoNo1 = Convert.ToString(Dt3.Rows[0]["Qty"]);
                }

                Dt1 = BL.SelectStorageReportProd(WoNo, Item, "OutwardFillGridflow", JobcardNo);
                if (Dt1.Rows.Count > 0)
                {
                    InWo = Convert.ToString(Dt1.Rows[0]["InternalWoNo"]);
                    Mould = Convert.ToString(Dt1.Rows[0]["MouldNo"]);
                    //Item1 = Convert.ToString(Dt1.Rows[0]["ItemCode"]);

                    FrmToolFlowProcessDash Work = new FrmToolFlowProcessDash(WoNo1, InWo, Mould, Item1);
                    Work.Dock = DockStyle.Fill;
                    Work.WindowState = FormWindowState.Maximized;
                    //Work.Location = new Point(1, 0);
                    //Work.StartPosition = FormStartPosition.m;
                    Work.ShowDialog();
                    Work.BringToFront();
                    this.Close();
                }
                else
                {
                    Dt1 = BL.SelectStorageReportProd(WoNo, Item, "OutwardWoFlow", JobcardNo);
                    if (Dt1.Rows.Count > 0)
                    {
                        Mould = Convert.ToString(Dt1.Rows[0]["MouldNo"]);
                        InWo = "Direct";
                        FrmToolFlowProcessDash Work = new FrmToolFlowProcessDash(WoNo1, InWo, Mould, Item1);
                        Work.Dock = DockStyle.Fill;
                        Work.WindowState = FormWindowState.Maximized;
                        //Work.Location = new Point(1, 0);
                        //Work.StartPosition = FormStartPosition.m;
                        Work.ShowDialog();
                        Work.BringToFront();
                        this.Close();
                    }
                    else
                    {
                        
                        {
                            InWo = "Without Flow Process";
                            FrmToolFlowProcessDash Work = new FrmToolFlowProcessDash(WoNo1, InWo, Item, Item1);
                            Work.Dock = DockStyle.Fill;
                            Work.WindowState = FormWindowState.Maximized;
                            //Work.Location = new Point(1, 0);
                            //Work.StartPosition = FormStartPosition.m;
                            Work.ShowDialog();
                            Work.BringToFront();
                            this.Close();
                        }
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
            ConfigGen1(btn1.Name);

        }
         private void NewButton1_Click(object sender, EventArgs e)
        {
            Button btn1 = (Button)sender;
           
            String c = btn1.BackColor.ToString();
            //if (c == "Color[Blue]")
            //{
            
                Double Total = 0.00;
                DataTable Dt1 = new DataTable();
              
                GrdOutward.Rows.Count = 1;
                Dt1 = BL.SelectStorageReport(btn1.Text, loC, "OutwardFillGridVer2");
                if (Dt1.Rows.Count > 0)
                {
                     PnlItempopup.Visible = true;
                    PnlItempopup.Location = new Point(330, 150);
                    if (Dt1.Rows[0]["StorageLocation"].ToString() == "RMLOC")
                    {
                        GrdRing.Visible = true;
                        GrdOutward.Visible = false;
                        GrdRing.Rows.Count = 1;
                        for (int j = 0; j < Dt1.Rows.Count; j++)
                        {
                            GrdRing.Rows.Add();
                            GrdRing[j + 1, 1] = Dt1.Rows[j]["Rack"].ToString();
                            GrdRing[j + 1, 2] = Dt1.Rows[j]["LotNo"].ToString();
                            GrdRing[j + 1, 3] = Dt1.Rows[j]["GrnQty"].ToString();
                            GrdRing[j + 1, 4] = Dt1.Rows[j]["AvailableQty"].ToString();
                            GrdRing[j + 1, 5] = Dt1.Rows[j]["Rings"].ToString();
                            TxtItemcode.Text = Dt1.Rows[j]["Itemcode"].ToString();
                            TxtItemName.Text = Dt1.Rows[j]["ItemName"].ToString();
                            TxtCustomerPartno.Text = Dt1.Rows[j]["CustomerPartNo"].ToString();
                            TxtUOM.Text = Dt1.Rows[j]["UOM"].ToString();
                            Total = Total + Convert.ToDouble(Dt1.Rows[j]["AvailableQty"].ToString());
                        }
                    }
                    else
                    {
                        GrdRing.Visible = false;
                        GrdOutward.Visible = true;
                        GrdOutward.Rows.Count = 1;
                        for (int j = 0; j < Dt1.Rows.Count; j++)
                        {
                            GrdOutward.Rows.Add();
                            GrdOutward[j + 1, 1] = Dt1.Rows[j]["Rack"].ToString();
                            GrdOutward[j + 1, 2] = Dt1.Rows[j]["LotNo"].ToString();
                            GrdOutward[j + 1, 3] = Dt1.Rows[j]["GrnQty"].ToString();
                            GrdOutward[j + 1, 4] = Dt1.Rows[j]["AvailableQty"].ToString();
                            TxtItemcode.Text = Dt1.Rows[j]["Itemcode"].ToString();
                            TxtItemName.Text = Dt1.Rows[j]["ItemName"].ToString();
                            TxtCustomerPartno.Text = Dt1.Rows[j]["CustomerPartNo"].ToString();
                            TxtUOM.Text = Dt1.Rows[j]["UOM"].ToString();
                            Total = Total + Convert.ToDouble(Dt1.Rows[j]["AvailableQty"].ToString());
                        }
                    }
                    TxtStocktot.Text = Total.ToString();
                    SW.SWRowHeaderNocomp(GrdOutward);
                }
            //}
        }

       
        //private void ConfigGenOld()
        //{
        //    try
        //    {
        //        // Display Bay Details

        //        int btnLevelcnt = 1;
        //        int StBayIndY = 30;
        //        int LevelStIndx = 83,CountLocation=1;
        //        int OldMaxBayInedx = 1, NewLevelStIndx = 0;

        //        int aa = 0, bb = 0;


        //        DataTable Dt1 = new DataTable();
        //        DataTable Dt2 = new DataTable();

        //        con = SW.SwotConnection();
        //        con.Open();
        //        qry = "Select Bay  From Tbl_BayLocDetails where MaxBayIndex>0 order by MaxBayIndex ";
        //        // qry = "Select distinct Bay From Tbl_BayLocDetails where  Bay in (Select Distinct BayId From Tbl_LevelDetails) ";
             
        //        cmd = new SqlCommand(qry, con);
        //        dr = cmd.ExecuteReader();
        //        Dt1.Load(dr);
        //        dr.Close();
        //        con.Close();

        //        if (Dt1.Rows.Count > 0)
        //        {
        //            for (int j = 0; j < Dt1.Rows.Count; j++)
        //            {
        //                Button BayButton = new Button();

        //                if (j == 0)
        //                {
        //                    //BayButton.Location = new Point(25, StBayIndY);
        //                    BayButton.Location = new Point(25, StBayIndY+10);

        //                }
        //                else
        //                {
        //                    if (StBayIndY > 0)
        //                    {
        //                        BayButton.Location = new Point(25, StBayIndY + 25);
        //                    }
        //                    else
        //                    {
        //                        BayButton.Location = new Point(25, NewLevelStIndx + 40);
        //                    }
                        
        //                }

        //                BayButton.Text = Convert.ToString(Dt1.Rows[j]["Bay"]);

        //                BayButton.Width = 45;
        //                BayButton.Height = 28;

        //                BayButton.BackgroundImage = ((System.Drawing.Image)(Properties.Resources.square));
        //                MasterPanel.Controls.Add(BayButton);

        //                NewLevelStIndx = Convert.ToInt32(BayButton.Location.Y.ToString());

        //                /* Show Level Details */

        //                StBayIndY = 0;

        //                string BayCode = "", LocCode = "";
        //                con = SW.SwotConnection();
        //                con.Open();
        //                Dt2.Clear();
        //                qry = "select distinct Bay,Location  from Tbl_BayLocDetails where LocFlag='LastLocation' and Bay='" + Convert.ToString(Dt1.Rows[j]["Bay"]) + "' order by Bay ";
        //                cmd = new SqlCommand(qry, con);
        //                dr = cmd.ExecuteReader();
        //                Dt2.Load(dr);
        //                dr.Close();
        //                con.Close();


        //                for (int i = 0; i < Dt2.Rows.Count; i++)
        //                {
                            
                            
        //                    BayCode = Convert.ToString(Dt2.Rows[i]["Bay"]);
        //                    LocCode = Convert.ToString(Dt2.Rows[i]["Location"]);

        //                    con = SW.SwotConnection();
        //                    con.Open();

        //                    int Levelcount = 1;

        //                    qry = "Select distinct LevelText,LevelIndex from tbl_LevelDetails  where BayId='" + BayCode + "' and LocationID='" + LocCode + "' ";
        //                    cmd = new SqlCommand(qry, con);
        //                    dr = cmd.ExecuteReader();
        //                    if (dr.HasRows)
        //                    {
        //                        while (dr.Read())
        //                        {

        //                            Button BtnLevel = new Button();


        //                            CountLocation = SW.SWGetNumericValue("LocIndex", "Tbl_BayLocDetails", "Bay", Convert.ToString(BayCode), "Location", Convert.ToString(LocCode));




        //                            //Testing Purpose
        //                            if (Convert.ToString(dr["LevelIndex"]) == "BB2L1")
        //                            {
        //                               // MessageBox.Show("Sample");
        //                            }

                                    
                                    
                                    


        //                            if (Convert.ToInt16(j) > 0 && Levelcount == 1)
        //                            {
        //                                BtnLevel.Location = new Point(LevelStIndx*CountLocation, NewLevelStIndx);
        //                            }
        //                            else if (Convert.ToInt16(j) > 0 && Levelcount > 1)
        //                            {
        //                                BtnLevel.Location = new Point(LevelStIndx*CountLocation, Levelcount + NewLevelStIndx);
        //                            }
        //                            else // Only For Bay A
        //                            {
        //                                BtnLevel.Location = new Point(LevelStIndx*CountLocation, 10 + (btnLevelcnt * 25));
        //                            }




        //                            BtnLevel.Text = Convert.ToString(dr["LevelText"]);
        //                            BtnLevel.Name = Convert.ToString(dr["LevelIndex"]);


        //                            //Color Notification


        //                            BtnLevel.BackgroundImage = ((System.Drawing.Image)(Properties.Resources.light_blue));

        //                            MasterPanel.Controls.Add(BtnLevel);

        //                            btnLevelcnt = btnLevelcnt + 1;


        //                            if (Convert.ToInt32(BtnLevel.Location.Y.ToString()) > StBayIndY)
        //                            {
        //                                StBayIndY = Convert.ToInt32(BtnLevel.Location.Y.ToString());
        //                            }
        //                            else
        //                            {
        //                                StBayIndY = StBayIndY;
        //                                HIndex = StBayIndY;
        //                            }

        //                            Levelcount = Levelcount + 25;//Increase Next Level
        //                        }

        //                       //123  LevelStIndx = LevelStIndx + 80; // Increase Next Location
        //                        btnLevelcnt = 1; // Reset Level Count

        //                    }
        //                    dr.Close();
        //                    con.Close();
        //                }

        //                /* End of Level Details */

        //             LevelStIndx = 83; // Reset 1 st Location Position

        //            }

        //        }


        //        // Display Location Details
        //        int btncnt = 0, LocCnt;
        //        con = SW.SwotConnection();
        //        con.Open();
        //        qry = "Select  MAX(MaxLoc) as Cnt from Tbl_BayLocDetails where LocFlag='LastLocation'";
        //        cmd = new SqlCommand(qry, con);
        //        dr = cmd.ExecuteReader();
        //        if (dr.Read() && dr["Cnt"] != DBNull.Value)
        //        {
        //            btncnt = Convert.ToInt16(dr["Cnt"].ToString());
        //            LocCnt = Convert.ToInt16(dr["Cnt"].ToString());
        //        }
        //        dr.Close();
        //        con.Close();

        //        for (int i = 1; i <= Convert.ToInt16(btncnt); i++)
        //        {
        //            Button btnLoc = new Button();
        //            //btnLoc.Location = new Point(20 + i * 80, 5);
        //            btnLoc.Location = new Point(20 + i*83, 5);
                    
        //            btnLoc.Width = 45;
        //            btnLoc.Height = 28;
        //            btnLoc.Text = Convert.ToString(i);
        //            btnLoc.BackgroundImage = ((System.Drawing.Image)(Properties.Resources.blue_square));
        //            MasterPanel.Controls.Add(btnLoc);
        //        }


        //    }
        //    catch (Exception ex)
        //    {
        //        MessageBox.Show(ex.Message.ToString());
        //    }

        //}

        private void RBay_Click(object sender, EventArgs e)
        {
            txtBay.Clear();
            txtLocation.Clear();
            txtLevel.Clear();
            CheckingStatus();
        }


        private void CheckingStatus()
        {
            if (RBay.Checked == true)
            {
                BtnBay.Visible = true;
                btnLevel.Visible = false;
                btnLocation.Visible = false;
                label1.Visible = true;
                label1.Text = "No Of Bay :";
                label2.Visible = false;
                label3.Visible = false;
                txtLevel.Visible = false;
                txtLocation.Visible = false;
                btnLocation.Visible = false;
                btnLevel.Visible = false;
                txtBay.Visible = true;
                ChkNewLoc.Visible = false;
                ChkNewLevel.Visible = false;
                
            }
            else if (RLocation.Checked == true)
            {
                BtnBay.Visible = false;
                btnLevel.Visible = false;
                btnLocation.Visible =true ;
                label1.Visible = true;
                label1.Text = "Bay ID:";
                label2.Visible = true;
                label2.Text = "No Of Location :";
                label3.Visible = false;
                txtLevel.Visible = false;
                txtLocation.Visible = true;
                txtBay.Visible = true;
                btnLevel.Visible = false;
                ChkNewLoc.Visible = true;
                ChkNewLevel.Visible = false;
            }
            else if (RLevel.Checked == true)
            {
                BtnBay.Visible = false;
                btnLevel.Visible =true;
                btnLocation.Visible = false;
                label1.Visible = true;
                label1.Text = "Bay ID:";
                label2.Text = "Location ID :";
                label3.Text = "No Of Level :";
                label2.Visible = true;
                label3.Visible = true;
                txtLevel.Visible =true;
                txtBay.Visible = true;
                txtLocation.Visible =true;
                btnLocation.Visible = false;
                ChkNewLoc.Visible = false;
                ChkNewLevel.Visible = true;
               
            }
        }

        private void RLocation_Click(object sender, EventArgs e)
        {
            txtBay.Clear();
            txtLocation.Clear();
            txtLevel.Clear();
            CheckingStatus();
        }

        private void RLocation_CheckedChanged(object sender, EventArgs e)
        {
            CheckingStatus();
        }

        private void RLevel_Click(object sender, EventArgs e)
        {
            txtBay.Clear();
            txtLocation.Clear();
            txtLevel.Clear();
            CheckingStatus();
        }

        private void RLevel_MouseCaptureChanged(object sender, EventArgs e)
        {
            CheckingStatus();
        }

        private void RLocation_MouseCaptureChanged(object sender, EventArgs e)
        {
            CheckingStatus();
        }

        private void RBay_MouseCaptureChanged(object sender, EventArgs e)
        {
            CheckingStatus();
        }

        private void btnRefresh_Click(object sender, EventArgs e)
        {

            for (int i = 1; i < 20; i++)
            {

                foreach (Control Btn in this.MasterPanel.Controls)
                {
                    //if (Btn is Button)
                    //{
                    MasterPanel.Controls.Remove(Btn);
                    Btn.Dispose();
                    //}
                }

            }

            MessageBox.Show("Master Refreshed",SW.strCompanyName);
            ConfigGen();

        }

        private void txtLocation_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (txtBay.Text !="" & RLocation.Checked == true & ChkNewLevel.Checked == false & ChkNewLoc.Checked == false)
            {
                SW.SWNumeric(txtLocation.Text, e);
            }


            if (txtBay.Text != "" & RLocation.Checked == true & ChkNewLevel.Checked == false & ChkNewLoc.Checked == true)
            {
                SW.SWNumeric(txtLocation.Text, e);
            }

        }



        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                        case "Location":
                            SW.SWComSearch("select distinct Bay,Location from ViwLocLevelPnd  where Location<>'' ", "Location", "Bay", "Location", this, "where", "Bay", "Location", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            break;
                        case "Location1":
                            SW.SWComSearch("select distinct Bay,Location from Tbl_BayLocDetails   ", "Location", "Bay", "Location", this, "where", "Bay", "Location", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            break;

                        case "Bay":
                            SW.SWComSearch("select distinct Bay from Tbl_BayLocDetails  where (Location='' or Location is null)  and  Bay not in(Select Bay  from Tbl_BayLocDetails  where LocFlag='LastLocation')", "Bay", "Bay", "", this, "where", "Bay", "", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            break;
                        
                        case "StoargeLocation":
                            SW.SWComSearch("SELECT StorageLocCode,StorageLocName FROM Tbl_StorageLocation  where 1=1", "StoargeLocation", "StorageLocCode", "StorageLocName", this, "where", "Storage Location Code", "Storage Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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
                    case "Bay":
                        txtBay.Text = FrmView.listvar;
                        break;
                    case "Location":
                        txtBay.Text = FrmView.listvar;
                        txtLocation.Text = FrmView.ListSubVar;
                        break;
                    case "Location1":
                        txtBay.Text = FrmView.listvar;
                        txtLocation.Text = FrmView.ListSubVar;
                        break;

                    case "StoargeLocation":
                        txtStoLoccode.Text = FrmView.listvar;
                        txtStoLocName.Text = FrmView.ListSubVar;
                        break;



                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtBay_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                string TxtVal = "";

                if (RBay.Checked == true & RLevel.Checked == false & RLocation.Checked == false & ChkNewLevel.Checked == false & ChkNewLoc.Checked == false)
                {
                    TxtVal = txtBay.Text;

                    if (txtBay.Text!="")
                    {
                        if (TxtVal.Contains(e.KeyChar.ToString()))
                        {
                            Callsearch("Bay");
                        }
                        else
                        {
                            MessageBox.Show("Numeric Value Only Allowed", SW.strCompanyName);
                            txtBay.Clear();
                        }
                    }
                    
                }
                if (ChkNewLevel.Checked == true)
                {
                    Callsearch("Bay");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Config");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                
                if (RBay.Checked == false  &&  ChkNewLoc.Checked==false && ChkNewLevel.Checked==false)
                {
                    if (RLocation.Checked == true)
                    {
                        Callsearch("Bay");
                    }
                    else if (RLevel.Checked == true)
                    {
                        Callsearch("Location1");
                    }
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Config");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void frmConfiguration_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.EscapeEvent(this, e);
        }

        private void btnExit_Click(object sender, EventArgs e)
        {
            string StrAction = "EXIT";
            if (btnExit.Text == "E&xit")
            {
                StrAction = "Exit";
                SW.SWFormButtonStatus(this, StrAction);
            }
        }

        private void button1_Click(object sender, EventArgs e)
        {

        }

        private void txtBay_Leave(object sender, EventArgs e)
        {


            //if (ChkNewLoc.Checked == true)
            //{
            //    if (SW.ChkRepeatData2("Tbl_BayLocDetails", "Bay", Convert.ToString(txtBay.Text)) == true)
            //    {
            //        MessageBox.Show("This Bay Does Not Exists", SW.strCompanyName);
            //        txtBay.Clear();
            //    }
            //}

        }

        private void txtLocation_Leave(object sender, EventArgs e)
        {


            if (ChkNewLevel.Checked == true)
            {
                if (SW.ChkRepeatDataThree("Tbl_BayLocDetails", "Bay", Convert.ToString(txtBay.Text),"Location",Convert.ToString(txtLocation.Text),"","") == true)
                {
                    MessageBox.Show("This Bay Does and Location Not Exists", SW.strCompanyName);
                    txtBay.Clear();
                    txtLocation.Clear();
                }


            }

        }

        private void RLevel_CheckedChanged(object sender, EventArgs e)
        {

        }

        private void RLevel_MouseClick(object sender, MouseEventArgs e)
        {
            CheckingStatus();
        }

        private void txtLevel_KeyPress(object sender, KeyPressEventArgs e)
        {
            
            //if (txtBay.Text != "" &  txtLocation.Text!="" & RLevel.Checked == true & ChkNewLevel.Checked == false & ChkNewLoc.Checked == false)
            //{
            //    SW.SWNumeric2(txtLevel.Text, e);
            //}

            //if (txtBay.Text != "" & txtLocation.Text != "" & RLevel.Checked == true & ChkNewLevel.Checked == true & ChkNewLoc.Checked == false)
            //{
            //   SW.SWNumeric2(txtLevel.Text, e); 
            //}


        }

       

        private void txtBay_KeyDown(object sender, KeyEventArgs e)
        {
            //int keyCode = (int)Keys.F1;
            //if ((int)e.KeyCode == keyCode)
            //{
            //    if (RBay.Checked == false && ChkNewLoc.Checked == false && ChkNewLevel.Checked == false)
            //    {
            //        if (RLocation.Checked == true)
            //        {
            //            Callsearch("Bay");
            //        }
            //        else if (RLevel.Checked == true)
            //        {
            //            Callsearch("Location");
            //        }
            //        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Config");
            //        FrmV.Show(this);
            //        e.Handled = true;
            //    }
            //}
            //else
            //{
            //    e.SuppressKeyPress = false;
            //    e.Handled = true;
            //}
        }

        private void cmStorageLocation_SelectedIndexChanged(object sender, EventArgs e)
        {
            txtBay.Clear();
            txtLocation.Clear();
            txtLevel.Clear();
        }

        private void cmStorageLocation_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void BtnOk_Click(object sender, EventArgs e)
        {
            con = SW.SwotConnection();
            con.Open();
            qry = "update tbl_LevelDetails set AlaisLevelIndex='" + TxtNewName.Text + "'  where LevelIndex='" + TxtoldName.Text + "'  ";
            SW.SWExecuteQuery(qry);
          
            PanelPopup.Visible = false;
        }

        private void button3_Click(object sender, EventArgs e)
        {
            TxtNewName.Clear();
            PanelPopup.Visible = false;
        }

        private void txtStoLocName_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("StoargeLocation");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Config");
            FrmV.Show(this);
            
        }

        private void txtStoLocName_KeyDown(object sender, KeyEventArgs e)
        {
            Callsearch("StoargeLocation");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Config");
            FrmV.Show(this);
            e.Handled = true;
        }

        private void txtStoLocName_KeyPress(object sender, KeyPressEventArgs e)
        {
            Callsearch("StoargeLocation");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Config");
            FrmV.Show(this);
            e.Handled = true;
        }

        private void TxtNewName_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.KeyChar = Char.ToUpper(e.KeyChar);
        }

        private void linkLabel1_LinkClicked(object sender, LinkLabelLinkClickedEventArgs e)
        {
           
        }

        private void linkLabel1_LinkClicked_1(object sender, LinkLabelLinkClickedEventArgs e)
        {
            
        }

        private void pictureBox1_Click(object sender, EventArgs e)
        {
            PnlItempopup.Visible = false;
        }

        private void pictureBox2_Click(object sender, EventArgs e)
        {
            ConfigGen();
        }

        private void GrdOutward_Click(object sender, EventArgs e)
        {

        }

        private void MasterPanel_Paint(object sender, PaintEventArgs e)
        {

        }

        private void Cmbtext_SelectedIndexChanged(object sender, EventArgs e)
        {
            ConfigGen();
        }

        private void panel3_Paint(object sender, PaintEventArgs e)
        {

        }

        private void timer1_Tick(object sender, EventArgs e)
        {
            ConfigGen();
        }



    }
}

