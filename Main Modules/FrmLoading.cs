using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;

namespace SWOT_MFG
{
    public partial class FrmLoading : Form
    {
        Blayer BL = new Blayer();
        public FrmLoading()
        {
            InitializeComponent();
        }

        //private void TmrLoading_Tick(object sender, EventArgs e)
        //{
        //    try
        //    {
        //        //string aPath = null;
        //        //string aName = null;

        //        //aName = System.Reflection.Assembly.GetExecutingAssembly().GetModules()[0].FullyQualifiedName;

        //        //aPath = System.IO.Path.GetDirectoryName(aName);
        //        //aName = aPath.Replace("\\bin\\Debug", "\\Resources\\MenuIcons\\");
        //        //aPath = aName;
        //        lblCount.Refresh();
        //        if (lblCount.Text  == "1")
        //        {
        //            lblCount.Text = "2";
                    
        //        }
        //        else if (lblCount.Text == "2")
        //        {
        //            lblCount.Text = "3";
        //        }
        //        else if (lblCount.Text == "3")
        //        {
        //            lblCount.Text = "4";
        //        }
        //        else if (lblCount.Text == "4")
        //        {
        //            lblCount.Text = "5";
        //            TmrLoading.Enabled = false; 
        //        }
        //        else
        //        {
        //            lblCount.Text = "1";
        //        }
                
        //        //if (pictureBox1.Image.Tag.ToString() == "Time1")
        //        //{
        //        //    pictureBox1.Image = new Bitmap(aPath + "Time2.png");
        //        //    pictureBox1.Image.Tag = "Time2";
        //        //    pictureBox1.Refresh(); 
        //        //}
        //        //else if (pictureBox1.Image.Tag.ToString() == "Time2")
        //        //{
        //        //    pictureBox1.Image = new Bitmap(aPath + "Time3.png");
        //        //    pictureBox1.Image.Tag = "Time3";
        //        //    pictureBox1.Refresh(); 
        //        //}
        //        //else if (pictureBox1.Image.Tag.ToString() == "Time3")
        //        //{
        //        //    pictureBox1.Image = new Bitmap(aPath + "Time4.png");
        //        //    pictureBox1.Image.Tag = "Time4";
        //        //    pictureBox1.Refresh(); 
        //        //}
        //        //else if (pictureBox1.Image.Tag.ToString() == "Time4")
        //        //{
        //        //    pictureBox1.Image = new Bitmap(aPath + "Time5.png");
        //        //    pictureBox1.Image.Tag = "Time5";
        //        //    pictureBox1.Refresh(); 
        //        //}
        //        //else
        //        //{
        //        //    TmrLoading.Enabled = false;
        //        //    pictureBox1.Image = new Bitmap(aPath + "Time1.png");
        //        //    pictureBox1.Image.Tag = "Time1";
        //        //    pictureBox1.Refresh(); 
        //        //}
                
        //    }
        //    catch (Exception ex)
        //    {
        //        MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);   
        //    }

        //}

        //private void FrmLoading_Load(object sender, EventArgs e)
        //{
        //    //string aPath = null;
        //    //string aName = null;

        //    //aName = System.Reflection.Assembly.GetExecutingAssembly().GetModules()[0].FullyQualifiedName;

        //    //aPath = System.IO.Path.GetDirectoryName(aName);
        //    //aName = aPath.Replace("\\bin\\Debug", "\\Resources\\MenuIcons\\");
        //    //aPath = aName;
        //    //pictureBox1.Image = new Bitmap(aPath + "Time1.png");
        //    //pictureBox1.Image.Tag = "Time1";
        //    //TmrLoading.Enabled = true;
        //    Application.DoEvents();  
        //    TmrLoading.Start();  
        //}

          
        //private void FrmLoading_FormClosing(object sender, FormClosingEventArgs e)
        //{
        //    try
        //    {
        //        Environment.Exit(0);
        //    }
        //    catch (Exception ex)
        //    {
        //        System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
        //        System.Diagnostics.StackFrame sf = st.GetFrame(0);
        //        BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
        //        MessageBox.Show(ex.Message.ToString());
        //    }
        //}

       
    }


}
