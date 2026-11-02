using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Data.SqlClient;
using System.Windows.Forms;
using System.Diagnostics;
using CrystalDecisions.Shared;
using CrystalDecisions.CrystalReports.Engine;
using System.IO;
using System.Net;
using System.Net.Mail;
using Microsoft.VisualBasic;
using C1.Win.C1FlexGrid;

namespace SWOT_MFG
{
    public partial class FrmDespatchPlanReleaseNote : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        String WoNo = "";
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        public FrmDespatchPlanReleaseNote()
        {
            InitializeComponent();
        }

        private void FrmDespatchPlanReleaseNote_Load(object sender, EventArgs e)
        {
            DataTable Dt = new DataTable();
            SW.SetFunctionalrights("Marketing", "Despatch Plan Release Note");
            Dt = BL.DeleteDespatchPlanUpload("", "AllDocumentUpload", MdlAuto.StrAccYear, "", "", "", "", "");
            if (Dt.Rows.Count > 0)
            {

                for (int i = 0; i < Dt.Rows.Count; i++)
                {
                    FlxInvoice.Rows = FlxInvoice.Rows + 1;
                    FlxInvoice[i + 1, 1] = Dt.Rows[i]["PlanNo"].ToString();
                }
                //FlxInvoice.DataSource = null;
                //FlxInvoice.DataSource = Dt;
                SW.SWRowHeaderNocomp(FlxInvoice);
                FlxInvoice.AllowEditing = true;
                //FlxInvoice.AutoSizeCols();
                //FlxInvoice.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 1, FlxInvoice.Cols - 1, FlxInvoice.Rows - 1, FlxInvoice.Cols - 1, Color.DarkGray);
                ////FlxInvoice.ColumnCollection[FlxInvoice.Cols].Style = Border3DStyle.Raised;
                //FlxInvoice.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpCustomFormat, 1, FlxInvoice.Cols - 1, FlxInvoice.Rows - 1, FlxInvoice.Cols - 1, Border3DStyle.Raised);
            }
            else
            {
                //FlxInvoice.DataSource = null;
                FlxInvoice.Rows = 1;
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            //FlxInvoice.DataSource = null;
            FlxInvoice.Rows = 1;
            SW.SetFunctionalrights("Marketing", "Despatch Plan Release Note");
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();

            DataRow DRow = null;
            //DtData.Columns.Add(new DataColumn("EntryNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("PlanNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));
            for (int i = 0; i < FlxInvoice.Rows - 1; i++)
            {
                if (Convert.ToBoolean(FlxInvoice[i + 1, 2])==true)
                {
                    DRow = DtData.NewRow();
                    DRow["PlanNo"] = Convert.ToString(FlxInvoice[i + 1, 1]);
                    DRow["SINO"] = Convert.ToInt32(i + 1);
                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;
                }
            }

            DtInsert = BL.DespatchUploadCompleted(DtAllocate, "Insert", "");
            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                FlxInvoice.DataSource = null;
                FlxInvoice.Rows = 1;
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                SW.SetFunctionalrights("Marketing", "Despatch Plan Release Note");
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }

       
    }
}
