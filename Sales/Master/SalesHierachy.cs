using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;

namespace SWOT_MFG
{
    public partial class SalesHierachy : Form
    {

        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult;
        DataTable dt = new DataTable();
        SqlConnection con;
        SqlCommand cmd;
        public SalesHierachy()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private void SalesHierachy_Load(object sender, EventArgs e)
        {
            SW.SWRowHeaderNocomp(SaleHir);
            FillGrid();
            SaleHir.Focus();
            SaleHir.Cols[1].Editor = this.textBox1;
            SaleHir.Cols[2].Editor = this.textBox2;
        }

        private void SalesHierachy_FormClosing(object sender, FormClosingEventArgs e)
        {
            e.Cancel = true;
            SW.SWCallSave(this, "EXIT");
            SW.SWFormButtonStatus(this, "Exit");
        }

        private void InsertTable(String Type)
        {
          
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();

            DataRow DRow = null;

            DtData.Columns.Add(new DataColumn("RoleName", typeof(String)));
            DtData.Columns.Add(new DataColumn("RoleLevel", typeof(String)));
            DtData.Columns.Add(new DataColumn("SINo", typeof(String)));
            DtData.Columns.Add(new DataColumn("UserId", typeof(String)));
            DtData.Columns.Add(new DataColumn("EntryDate", typeof(String)));

            for (int i = 1; i < SaleHir.Rows.Count; i++)
            {
              
                    DRow = DtData.NewRow();
                    //  DRow["ServiceCenderSlno"] = Convert.ToString(TmpInc);
                    DRow["RoleName"] = Convert.ToString(SaleHir[i, 1]);
                    DRow["RoleLevel"] = Convert.ToString(SaleHir[i, 2]); 
                    DRow["SINo"] = Convert.ToInt32(i);
                    DRow["UserId"] = SWOT_MFG.MdlAuto.StrUserName;
                    DRow["EntryDate"] = SW.SWDateNow().ToString();
                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;
                
            }
            dt.Rows.Clear();
            dt = BL.SaleHir(MdlAuto.StrUserName, SW.SWDateNow(), Type, DtAllocate);
            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("  "  + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FillGrid();
             

            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
        }

        private void FillGrid()
        {
            SaleHir.Rows.Count = 1;
            DataTable dt = new DataTable();
            dt = BL.SaleHir("", SW.SWDateNow(), "FillGrid", dt);
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    SaleHir.Rows.Add();
                    //   flxGrdServicesDealer[i + 1, 0] = dt.Rows[i]["RowNumber"].ToString();
                    SaleHir[i + 1, 1] = dt.Rows[i]["RoleName"].ToString();
                    SaleHir[i + 1, 2] = dt.Rows[i]["RoleLevel"].ToString();

                }
                SW.SWRowHeaderNocomp(SaleHir);
            }
            else
            {
                SaleHir.Rows.Count = 2;
                SW.SWRowHeaderNocomp(SaleHir);
            }
        }

        private void SaleHir_KeyPress(object sender, KeyPressEventArgs e)
        {

        }

        private void SaleHir_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(SaleHir, SaleHir.Cols.Count, 13);
            }

            if (e.KeyCode == Keys.F2)
            {
                SW.C1RowDelete(SaleHir);
            }
            if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(SaleHir);
            }


            SW.SWRowHeaderNocomp(SaleHir);
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                StrAction = "Save";
            }

            {
                if (SW.SWFlxGridValidate(SaleHir))
                {
                  
                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            ChangeRecord(StrAction);
                        }
                    
                }
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            StrAction = "Cancel";
            FillGrid();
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

     private void textBox2_KeyPress(object sender, KeyPressEventArgs e)
     {
         SW.PageNoNumeric(textBox2, e);
     }

     private void textBox1_KeyPress(object sender, KeyPressEventArgs e)
     {
         SW.SpaceValidate(textBox1, e);
         SW.charValidate(textBox1, e);
     }

     private void SaleHir_SetupEditor(object sender, C1.Win.C1FlexGrid.RowColEventArgs e)
     {
         SaleHir.Cols[1].Editor = this.textBox1;
         SaleHir.Cols[2].Editor = this.textBox2;
     }

    }
}
