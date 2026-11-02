using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Drawing.Text;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;
using C1.Win.C1FlexGrid;
using C1.Win.C1FlexGrid.Util;

namespace SWOT_MFG
{
    public partial class PLAccountReport : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();

        String StrAction, StrErrorResult;
        int IncNo;
        public PLAccountReport()
        {
            InitializeComponent();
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
        private void BtnProcess_Click(object sender, EventArgs e)
        {

            Header();
            DataTable DtPandL = new DataTable();
            DataTable InsertDt = new DataTable();
            DtPandL = BL.insertProfitLoss("Display", InsertDt, CmbMonth.Text, Txtyear.Text, "", 1, 1);
            if (DtPandL.Rows.Count > 0)
            {
                GrdPLA[3, 1] = DtPandL.Rows[0]["BasicPrice"].ToString();
                GrdPLA[4, 1] = DtPandL.Rows[0]["Packing"].ToString();
                GrdPLA[5, 1] = DtPandL.Rows[0]["Onward"].ToString();
                GrdPLA[6, 1] = 0.00;
                GrdPLA[7, 1] = DtPandL.Rows[0]["OtherIncome"].ToString();
                GrdPLA[8, 1] = DtPandL.Rows[0]["CustomerReturn"].ToString();
                GrdPLA[9, 1] = DtPandL.Rows[0]["ScrapRecovery"].ToString();
                GrdPLA[10, 1] = DtPandL.Rows[0]["ProcessScrap"].ToString();
                GrdPLA[12, 1] = DtPandL.Rows[0]["TransportCost"].ToString();
                GrdPLA[13, 1] = DtPandL.Rows[0]["ComponentPacking"].ToString();
                GrdPLA[14, 1] = DtPandL.Rows[0]["LoadandUnload"].ToString();
                GrdPLA[18, 1] = DtPandL.Rows[0]["RMCost"].ToString();
                GrdPLA[19, 1] = DtPandL.Rows[0]["RMCost"].ToString();
                GrdPLA[20, 1] = DtPandL.Rows[0]["BOCCost"].ToString();
                GrdPLA[21, 1] = DtPandL.Rows[0]["VCCost"].ToString();
                GrdPLA[22, 1] = DtPandL.Rows[0]["DCCost"].ToString();
                GrdPLA[23, 1] = DtPandL.Rows[0]["Transcolln"].ToString();
                GrdPLA[27, 1] = DtPandL.Rows[0]["TNEB"].ToString();
                GrdPLA[28, 1] = DtPandL.Rows[0]["DieselGenerator"].ToString();
                GrdPLA[29, 1] = DtPandL.Rows[0]["DieselLift"].ToString();
                GrdPLA[30, 1] = DtPandL.Rows[0]["DieselOven"].ToString();
                GrdPLA[31, 1] = DtPandL.Rows[0]["DieselBoiler"].ToString();
                GrdPLA[32, 1] = DtPandL.Rows[0]["DieselTafeTank"].ToString();
                GrdPLA[33, 1] = DtPandL.Rows[0]["DieselALTank"].ToString();
                GrdPLA[34, 1] = DtPandL.Rows[0]["CarriageInward"].ToString();
                GrdPLA[35, 1] = DtPandL.Rows[0]["MaintainancePressTool"].ToString();
                GrdPLA[36, 1] = DtPandL.Rows[0]["MainMachineTool"].ToString();
                GrdPLA[37, 1] = DtPandL.Rows[0]["MaintainUtil"].ToString();
                GrdPLA[38, 1] = DtPandL.Rows[0]["MaintElectrical"].ToString();
                GrdPLA[39, 1] = DtPandL.Rows[0]["MaintainanceHandlingEqu"].ToString();
                GrdPLA[40, 1] = DtPandL.Rows[0]["PlantMaintainance"].ToString();
                GrdPLA[41, 1] = DtPandL.Rows[0]["PlantMaintainMdu"].ToString();
                GrdPLA[42, 1] = DtPandL.Rows[0]["ConsumePress"].ToString();
                GrdPLA[43, 1] = DtPandL.Rows[0]["ConsumeCut"].ToString();
                GrdPLA[44, 1] = DtPandL.Rows[0]["ConsumeAir"].ToString();
                GrdPLA[45, 1] = DtPandL.Rows[0]["ComsumePower"].ToString();
                GrdPLA[46, 1] = DtPandL.Rows[0]["WeldingConsume"].ToString();
                GrdPLA[47, 1] = DtPandL.Rows[0]["WeldingSpare"].ToString();
                GrdPLA[48, 1] = DtPandL.Rows[0]["SafetyConsume"].ToString();
                GrdPLA[49, 1] = DtPandL.Rows[0]["ComponentClean"].ToString();
                GrdPLA[50, 1] = DtPandL.Rows[0]["InternalRework"].ToString();
                GrdPLA[51, 1] = DtPandL.Rows[0]["CustomerRework"].ToString();
                GrdPLA[52, 1] = DtPandL.Rows[0]["CustomerEndRework"].ToString();
                GrdPLA[56, 1] = DtPandL.Rows[0]["InternalSubCost"].ToString();
                GrdPLA[57, 1] = DtPandL.Rows[0]["ExternalSubCost"].ToString();
                GrdPLA[58, 1] = DtPandL.Rows[0]["workOt"].ToString();
                GrdPLA[59, 1] = DtPandL.Rows[0]["LabourWelfare"].ToString();
                GrdPLA[60, 1] = DtPandL.Rows[0]["CostofLabour"].ToString();
                GrdPLA[61, 1] = DtPandL.Rows[0]["StaffSalary"].ToString();
                GrdPLA[62, 1] = DtPandL.Rows[0]["CostCl"].ToString();
                GrdPLA[70, 1] = DtPandL.Rows[0]["CustomerEntertainment"].ToString();
                GrdPLA[71, 1] = DtPandL.Rows[0]["SalePromotion"].ToString();
                GrdPLA[72, 1] = DtPandL.Rows[0]["HouseKeeping"].ToString();
                GrdPLA[76, 1] = DtPandL.Rows[0]["PoojaExpense"].ToString();
                GrdPLA[77, 1] = DtPandL.Rows[0]["Professional"].ToString();
                GrdPLA[78, 1] = DtPandL.Rows[0]["ManagementStaff"].ToString();
                GrdPLA[79, 1] = DtPandL.Rows[0]["AuditFee"].ToString();
                GrdPLA[80, 1] = DtPandL.Rows[0]["BonusProvision"].ToString();
                GrdPLA[81, 1] = DtPandL.Rows[0]["Subscription"].ToString();
                GrdPLA[82, 1] = DtPandL.Rows[0]["adverstimentExp"].ToString();
                GrdPLA[83, 1] = DtPandL.Rows[0]["DirSitFee"].ToString();
                GrdPLA[84, 1] = DtPandL.Rows[0]["DirectorTravelFee"].ToString();
                GrdPLA[85, 1] = DtPandL.Rows[0]["ComputerExpense"].ToString();
                GrdPLA[86, 1] = DtPandL.Rows[0]["ESIandPF"].ToString();
                GrdPLA[87, 1] = DtPandL.Rows[0]["GratuityAmt"].ToString();
                GrdPLA[88, 1] = DtPandL.Rows[0]["Insurance"].ToString();
                GrdPLA[89, 1] = DtPandL.Rows[0]["Xerox"].ToString();
                GrdPLA[90, 1] = DtPandL.Rows[0]["RentTaxes"].ToString();
                GrdPLA[91, 1] = DtPandL.Rows[0]["Books"].ToString();
                GrdPLA[92, 1] = DtPandL.Rows[0]["PrintingExpense"].ToString();
                GrdPLA[93, 1] = DtPandL.Rows[0]["VehicleRepair"].ToString();
                GrdPLA[94, 1] = DtPandL.Rows[0]["StaffWelfare"].ToString();
                GrdPLA[95, 1] = DtPandL.Rows[0]["CostofLabour"].ToString();
                GrdPLA[96, 1] = DtPandL.Rows[0]["SecurityCharges"].ToString();
                GrdPLA[97, 1] = DtPandL.Rows[0]["MaintainGarden"].ToString();
                GrdPLA[98, 1] = DtPandL.Rows[0]["MaintainBuilding"].ToString();
                GrdPLA[99, 1] = DtPandL.Rows[0]["StaffTravelExpense"].ToString();
                GrdPLA[100, 1] = DtPandL.Rows[0]["TelephoneExpense"].ToString();
                GrdPLA[106, 1] = DtPandL.Rows[0]["InterestOCC"].ToString();
                GrdPLA[107, 1] = DtPandL.Rows[0]["InterestTafe"].ToString();
                GrdPLA[108, 1] = DtPandL.Rows[0]["InterestTerm"].ToString();
                GrdPLA[109, 1] = DtPandL.Rows[0]["BillDiscount"].ToString();
                GrdPLA[113, 1] = 0.00;
            }
            Calculate();

        }
        private void Calculate()
        {
            Double GrossIncome = 0.00;
            Double SubtotalA = 0.00;
            Double SubtotalB = 0.00, TotalIncome = 0.00, PBT = 0.00;
            Double SubtotalC = 0.00, CostOfSold = 0.00, SubtotalE = 0.00, SubtotalF = 0.00, SaleAdmin = 0.00, OperatingPoint = 0.00, Subtot = 0.00;
            GrossIncome = (Convert.ToDouble(GrdPLA[3, 1]) + Convert.ToDouble(GrdPLA[4, 1]) + Convert.ToDouble(GrdPLA[5, 1]) + Convert.ToDouble(GrdPLA[6, 1]) + Convert.ToDouble(GrdPLA[7, 1]) - Convert.ToDouble(GrdPLA[8, 1]) + Convert.ToDouble(GrdPLA[9, 1]) + Convert.ToDouble(GrdPLA[10, 1]));
            GrdPLA[11, 1] = GrossIncome.ToString();
            GrdPLA[15, 1] = (GrossIncome - (Convert.ToDouble(GrdPLA[12, 1]) + Convert.ToDouble(GrdPLA[13, 1]) + Convert.ToDouble(GrdPLA[14, 1])));
            SubtotalA = (Convert.ToDouble(GrdPLA[19, 1]) + Convert.ToDouble(GrdPLA[20, 1]) + Convert.ToDouble(GrdPLA[21, 1]) + Convert.ToDouble(GrdPLA[22, 1]) + Convert.ToDouble(GrdPLA[23, 1]));
            GrdPLA[24, 1] = SubtotalA.ToString();
            SubtotalB = (Convert.ToDouble(GrdPLA[27, 1]) + Convert.ToDouble(GrdPLA[28, 1]) + Convert.ToDouble(GrdPLA[29, 1]) + Convert.ToDouble(GrdPLA[30, 1]) + Convert.ToDouble(GrdPLA[31, 1]) +
                       Convert.ToDouble(GrdPLA[32, 1]) + Convert.ToDouble(GrdPLA[33, 1]) + Convert.ToDouble(GrdPLA[34, 1]) + Convert.ToDouble(GrdPLA[35, 1]) + Convert.ToDouble(GrdPLA[36, 1]) +
                       Convert.ToDouble(GrdPLA[37, 1]) + Convert.ToDouble(GrdPLA[38, 1]) + Convert.ToDouble(GrdPLA[39, 1]) + Convert.ToDouble(GrdPLA[40, 1]) + Convert.ToDouble(GrdPLA[41, 1]) +
                       Convert.ToDouble(GrdPLA[42, 1]) + Convert.ToDouble(GrdPLA[43, 1]) + Convert.ToDouble(GrdPLA[44, 1]) + Convert.ToDouble(GrdPLA[45, 1]) + Convert.ToDouble(GrdPLA[46, 1]) +
                       Convert.ToDouble(GrdPLA[47, 1]) + Convert.ToDouble(GrdPLA[48, 1]) + Convert.ToDouble(GrdPLA[49, 1]) + Convert.ToDouble(GrdPLA[50, 1]) + Convert.ToDouble(GrdPLA[51, 1])
                      + Convert.ToDouble(GrdPLA[52, 1]));
            GrdPLA[53, 1] = SubtotalB.ToString();
            SubtotalC = (Convert.ToDouble(GrdPLA[56, 1]) + Convert.ToDouble(GrdPLA[57, 1]) + Convert.ToDouble(GrdPLA[58, 1]) + Convert.ToDouble(GrdPLA[59, 1]) + Convert.ToDouble(GrdPLA[60, 1]) + Convert.ToDouble(GrdPLA[61, 1]) + Convert.ToDouble(GrdPLA[62, 1]));
            GrdPLA[64, 1] = SubtotalC.ToString();
            CostOfSold = SubtotalA + SubtotalB + SubtotalC;
            GrdPLA[65, 1] = CostOfSold.ToString();
            SubtotalE = (Convert.ToDouble(GrdPLA[70, 1]) + Convert.ToDouble(GrdPLA[71, 1]) + Convert.ToDouble(GrdPLA[72, 1]));
            GrdPLA[73, 1] = SubtotalE.ToString();

            SubtotalF = (Convert.ToDouble(GrdPLA[76, 1]) + Convert.ToDouble(GrdPLA[77, 1]) + Convert.ToDouble(GrdPLA[78, 1]) + Convert.ToDouble(GrdPLA[79, 1]) + Convert.ToDouble(GrdPLA[80, 1]) +
                         Convert.ToDouble(GrdPLA[81, 1]) + Convert.ToDouble(GrdPLA[82, 1]) + Convert.ToDouble(GrdPLA[83, 1]) + Convert.ToDouble(GrdPLA[84, 1]) + Convert.ToDouble(GrdPLA[85, 1]) +
                         Convert.ToDouble(GrdPLA[86, 1]) + Convert.ToDouble(GrdPLA[87, 1]) + Convert.ToDouble(GrdPLA[88, 1]) + Convert.ToDouble(GrdPLA[89, 1]) + Convert.ToDouble(GrdPLA[90, 1]) +
                         Convert.ToDouble(GrdPLA[91, 1]) + Convert.ToDouble(GrdPLA[92, 1]) + Convert.ToDouble(GrdPLA[93, 1]) + Convert.ToDouble(GrdPLA[94, 1]) + Convert.ToDouble(GrdPLA[95, 1]) +
                         Convert.ToDouble(GrdPLA[96, 1]) + Convert.ToDouble(GrdPLA[97, 1]) + Convert.ToDouble(GrdPLA[98, 1]) + Convert.ToDouble(GrdPLA[99, 1]) + Convert.ToDouble(GrdPLA[100, 1]));

            GrdPLA[101, 1] = SubtotalF.ToString();
            SaleAdmin = SubtotalE + SubtotalF;
            GrdPLA[102, 1] = SaleAdmin.ToString();
            OperatingPoint = CostOfSold + Convert.ToDouble(GrdPLA[15, 1]) - SaleAdmin;
            GrdPLA[103, 1] = OperatingPoint.ToString();
            GrdPLA[104, 1] = OperatingPoint.ToString();
            Subtot = (Convert.ToDouble(GrdPLA[106, 1]) + Convert.ToDouble(GrdPLA[107, 1]) + Convert.ToDouble(GrdPLA[108, 1]) + Convert.ToDouble(GrdPLA[109, 1]));
            GrdPLA[110, 1] = Subtot.ToString();
            TotalIncome = OperatingPoint - Subtot;
            GrdPLA[112, 1] = TotalIncome.ToString();
            PBT = (TotalIncome - Convert.ToDouble(GrdPLA[113, 1]));
            GrdPLA[115, 1] = PBT.ToString();
        }

        private void Header()
        {
            GrdPLA.Rows.Count = 117;
            GrdPLA.Rows.Fixed = 2;
            GrdPLA.Cols.Count = 3;

            GrdPLA.AllowMerging = AllowMergingEnum.FixedOnly;
            // for (int i = 0; i < GrdPLA.Cols.Count; i++)
            GrdPLA.Rows[0].AllowMerging = true;
            for (int i = 0; i < GrdPLA.Cols.Count; i++)
                GrdPLA[0, i] = "MONTHLY P&L ACCOUNT-F/CT/PL/6.01 ";
            GrdPLA[1, 0] = "PARTICULARS";
            GrdPLA[1, 1] = "AMOUNT (Rs).";
            GrdPLA[1, 2] = "% ON NET INCOME";
            GrdPLA[2, 0] = "INCOME";
            GrdPLA[3, 0] = "BASIC INCOME";
            GrdPLA[4, 0] = "PACKING COST";
            GrdPLA[5, 0] = "TRANSPORT COST";
            GrdPLA[6, 0] = "Add : Supplimentory to be Received";
            GrdPLA[7, 0] = "OTHER INCOME";
            GrdPLA[8, 0] = "Less:  CUSTOMER RETURNS";
            GrdPLA[9, 0] = "COST OF SCRAP RECOVERED";
            GrdPLA[10, 0] = "Process Scrap";
            GrdPLA[11, 0] = "Gross Income";
            GrdPLA[12, 0] = "Less: Transport cost";
            GrdPLA[13, 0] = "Less:Component packing";
            GrdPLA[14, 0] = "Less:Loading and UnLoading charges";
            GrdPLA[15, 0] = "NET OPERATING INCOME";
            GrdPLA[16, 0] = "EXPENSES";
            GrdPLA[17, 0] = "MATERIALS CONSUMED";
            GrdPLA[18, 0] = "RAW MATERIAL COST";
            GrdPLA[19, 0] = "NET RAW MATERIAL COST";
            GrdPLA[20, 0] = "BOUGHT OUT COST";
            GrdPLA[21, 0] = "VARIABLE COST";
            GrdPLA[22, 0] = "DIRECT CONSUMABLE COST";
            GrdPLA[23, 0] = "TRANSPORT COST FOR COLLECTION OF MATERIALS";
            GrdPLA[24, 0] = "SUB TOTAL (A)";
            GrdPLA[26, 0] = "MANUFACTURING EXPENSES";
            GrdPLA[27, 0] = "TNEB POWER CONSUMED";
            GrdPLA[28, 0] = "DIESEL FOR GENERATOR";
            GrdPLA[29, 0] = "DIESEL FOR FORK LIFT";
            GrdPLA[30, 0] = "DIESEL FOR OVEN ";
            GrdPLA[31, 0] = "DIESEL FOR BOILER HEATING (PHOSPATING)";
            GrdPLA[32, 0] = "DIESEL WASH FOR TAFE TANK";
            GrdPLA[33, 0] = "DIESEL WASH FOR AL TANK";
            GrdPLA[34, 0] = "CARRAIGE INWARDS";
            GrdPLA[35, 0] = "MAINTENANCE - PRESS TOOLS";
            GrdPLA[36, 0] = "MAINTENANCE - MACHINE TOOLS";
            GrdPLA[37, 0] = "MAINTENANCE - UTILITIES";
            GrdPLA[38, 0] = "MAINTENANCE - ELECTRICAL INSTALLATIONS ";
            GrdPLA[39, 0] = "MAINTANENCE - HANDLING EQUIPMENTS";
            GrdPLA[40, 0] = "PLANT MAINTANENCE";
            GrdPLA[41, 0] = "PLANT MAINTANENCE - MDU";
            GrdPLA[42, 0] = "CONSUMABLES  OF PRESS FORMING";
            GrdPLA[43, 0] = "CONSUMABLES - CUTTING & HAND TOOLS";
            GrdPLA[44, 0] = "CONSUMABLES - AIR TOOLS";
            GrdPLA[45, 0] = "CONSUMABLES - POWER HAND TOOLS";
            GrdPLA[46, 0] = "WELDING CONSUMABLES ";
            GrdPLA[47, 0] = "WELDING M/C SPARES";
            GrdPLA[48, 0] = "SAFETY CONSUMABLES";
            GrdPLA[49, 0] = "COMPONENT CLEANING EXPENSES";
            GrdPLA[50, 0] = "INTERNAL REWORK";
            GrdPLA[51, 0] = "CUSTOMER RETURN REWORK";
            GrdPLA[52, 0] = "CUSTOMER END REWORK";
            GrdPLA[53, 0] = "SUB TOTAL (B)";
            GrdPLA[55, 0] = "PERSONNEL EXPENSES";
            GrdPLA[56, 0] = "INTERNAL SUBCONTRACT COST";
            GrdPLA[57, 0] = "EXTERNAL SUBCONTRACT COST";
            GrdPLA[58, 0] = "WORKMEN OT (Press Shop and Others)";
            GrdPLA[59, 0] = "LABOUR WELFARE EXPENSES";
            GrdPLA[60, 0] = "COST OF LABOUR FOR PRODUCTION";
            GrdPLA[61, 0] = "STAFF SALARY (FACTORY)";
            GrdPLA[62, 0] = "COST OF CL (LABOURS AND INSPECTION)";
            GrdPLA[64, 0] = "SUB TOTAL (C)";
            GrdPLA[65, 0] = "COST OF GOODS SOLD (A+B+C)";
            GrdPLA[67, 0] = "SUB TOTAL (D)";
            GrdPLA[69, 0] = "GENERAL EXPENSES";
            GrdPLA[70, 0] = "CUSTOMER ENTERTAINMENT EXPENSES";
            GrdPLA[71, 0] = "SALES PROMOTION EXPENSES";
            GrdPLA[72, 0] = "HOUSE KEEPING MATERIALS COST";
            GrdPLA[73, 0] = "SUB TOTAL (E)";
            GrdPLA[75, 0] = "ADMINSTRATIVE EXPENSES";
            GrdPLA[76, 0] = "POOJA EXPENSES";
            GrdPLA[77, 0] = "PROFESSIONAL";
            GrdPLA[78, 0] = "MANAGEMENT STAFF SALARY ";
            GrdPLA[79, 0] = "AUDIT FEE";
            GrdPLA[80, 0] = "BONUS PROVISION";
            GrdPLA[81, 0] = "SUBSCRIPTION";
            GrdPLA[82, 0] = "ADVERTISEMENT EXPENSES";
            GrdPLA[83, 0] = "DIRECTORS SITTING FEES";
            GrdPLA[84, 0] = "DIRECTORS TRAVELLING EXPENSES";
            GrdPLA[85, 0] = "COMPUTER EXPENSES";
            GrdPLA[86, 0] = "ESI AND PF EMPLOYER CONTRIBUTION";
            GrdPLA[87, 0] = "Gratuity Amount to Staff";
            GrdPLA[88, 0] = "INSURANCE";
            GrdPLA[89, 0] = "XEROX";
            GrdPLA[90, 0] = "RENT, LICENSE & TAXES";
            GrdPLA[91, 0] = "BOOKS & PERIODICALS";
            GrdPLA[92, 0] = "PRINTING & PAPER EXPENSES";
            GrdPLA[93, 0] = "VECHILES REPAIRS CHARGES";
            GrdPLA[94, 0] = "STAFF WELFARE EXPENSE";
            GrdPLA[95, 0] = "COST OF LABOUR FOR HOUSEKEEPING";
            GrdPLA[96, 0] = "SECURITY CHARGES";
            GrdPLA[97, 0] = "MAINTENANCE - GARDEN";
            GrdPLA[98, 0] = "MAINTENANCE - BUILDING";
            GrdPLA[99, 0] = "STAFF TRAVEL EXPENSES";
            GrdPLA[100, 0] = "TELEPHONE EXPENSES";
            GrdPLA[101, 0] = "SUB TOTAL (F)";
            GrdPLA[102, 0] = "SELLING, GENERAL & ADMIN EXPENSES";
            GrdPLA[103, 0] = "OPERATING PROFIT";
            //GrdPLA[108, 0] = "OTHER INCOME";
            GrdPLA[105, 0] = "EBIDA";
            GrdPLA[106, 0] = "INTEREST ON OCC A/C & OTHERS";
            GrdPLA[107, 0] = "INTEREST ON TAFE LOAN";
            GrdPLA[108, 0] = "INTEREST ON TERM LOAN";
            GrdPLA[109, 0] = "BILL DISCOUNTING INTEREST";

            GrdPLA[110, 0] = "SUB TOTAL (F)";
            GrdPLA[112, 0] = "% OF PBD ON TOTAL INCOME";
            GrdPLA[113, 0] = "DEPRICIATION";
            GrdPLA[115, 0] = "PBT";
            GrdPLA.Cols[0].Width = 600;
            GrdPLA.Cols[1].Width = 200;
            GrdPLA.Rows[0].AllowMerging = true;
            GrdPLA.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            C1.Win.C1FlexGrid.CellStyle cc = this.GrdPLA.Styles.Add("ColumnColor");
            cc.BackColor = Color.Lavender;
            this.GrdPLA.Rows[1].Style = this.GrdPLA.Styles["ColumnColor"];

            C1.Win.C1FlexGrid.CellStyle cc1 = this.GrdPLA.Styles.Add("ColumnColor1");
            cc1.BackColor = Color.LightCyan;
            this.GrdPLA.Rows[2].Style = this.GrdPLA.Styles["ColumnColor1"];

            C1.Win.C1FlexGrid.CellStyle cc2 = this.GrdPLA.Styles.Add("ColumnColor2");
            cc2.BackColor = Color.LawnGreen;
            this.GrdPLA.Rows[16].Style = this.GrdPLA.Styles["ColumnColor2"];
            this.GrdPLA.Rows[67].Style = this.GrdPLA.Styles["ColumnColor2"];
            this.GrdPLA.Rows[69].Style = this.GrdPLA.Styles["ColumnColor2"];
            this.GrdPLA.Rows[73].Style = this.GrdPLA.Styles["ColumnColor2"];
            this.GrdPLA.Rows[75].Style = this.GrdPLA.Styles["ColumnColor2"];


            C1.Win.C1FlexGrid.CellStyle cc3 = this.GrdPLA.Styles.Add("ColumnColor3");
            cc3.BackColor = Color.LightSkyBlue;
            this.GrdPLA.Rows[17].Style = this.GrdPLA.Styles["ColumnColor3"];
            this.GrdPLA.Rows[24].Style = this.GrdPLA.Styles["ColumnColor3"];
            this.GrdPLA.Rows[26].Style = this.GrdPLA.Styles["ColumnColor3"];
            this.GrdPLA.Rows[53].Style = this.GrdPLA.Styles["ColumnColor3"];
            this.GrdPLA.Rows[55].Style = this.GrdPLA.Styles["ColumnColor3"];
            this.GrdPLA.Rows[64].Style = this.GrdPLA.Styles["ColumnColor3"];
            this.GrdPLA.Rows[65].Style = this.GrdPLA.Styles["ColumnColor3"];

            C1.Win.C1FlexGrid.CellStyle cc4 = this.GrdPLA.Styles.Add("ColumnColor4");
            cc4.BackColor = Color.LightBlue;
            this.GrdPLA.Rows[103].Style = this.GrdPLA.Styles["ColumnColor4"];
            this.GrdPLA.Rows[105].Style = this.GrdPLA.Styles["ColumnColor4"];

            C1.Win.C1FlexGrid.CellStyle cc5 = this.GrdPLA.Styles.Add("ColumnColor5");
            cc5.BackColor = Color.LightGoldenrodYellow;
            this.GrdPLA.Rows[110].Style = this.GrdPLA.Styles["ColumnColor5"];
            this.GrdPLA.Rows[115].Style = this.GrdPLA.Styles["ColumnColor5"];

            C1.Win.C1FlexGrid.CellStyle cc8 = this.GrdPLA.Styles.Add("ColumnColor8");

            cc8.Font = new Font("Arial", 20, FontStyle.Bold);
            cc8.ForeColor = Color.Red;
            this.GrdPLA.Rows[11].Style = this.GrdPLA.Styles["ColumnColor8"];
            this.GrdPLA.Rows[15].Style = this.GrdPLA.Styles["ColumnColor8"];

            GrdPLA.Rows[11].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            GrdPLA.Rows[15].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            // GrdPLA.Rows[15].StyleNew.Font = new Font("Arial", 20, FontStyle.Bold);
        }
        private void GrdPLA_Click(object sender, EventArgs e)
        {

        }

        private void BtnExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";
            if (sfd.ShowDialog() == DialogResult.OK)
            {
                GrdPLA.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }

        }

        private void PLAccountReport_Load(object sender, EventArgs e)
        {
            Txtyear.Text = DateTime.Now.Year.ToString();
            fillGrid();
        }

        private void GrdPLA_KeyPress(object sender, KeyPressEventArgs e)
        {
            //Calculate();
        }

        private void GrdPLA_KeyDown(object sender, KeyEventArgs e)
        {
            //Calculate();
        }

        private void GrdPLA_LeaveCell(object sender, EventArgs e)
        {
            //Calculate();
        }

        private void GrdPLA_Click_1(object sender, EventArgs e)
        {

        }

        private void BtnSave_Click(object sender, EventArgs e)
        {
            DataTable dt = new DataTable();
            DataTable DtInsert = new DataTable();
            DataTable DtAllocate = new DataTable();
            DataRow DRow = null;
            dt.Columns.Add(new DataColumn("Particulars", typeof(String)));
            dt.Columns.Add(new DataColumn("Amount", typeof(String)));
            dt.Columns.Add(new DataColumn("SLNO", typeof(int)));

            for (int i = 1; i < GrdPLA.Rows.Count; i++)
            {               
                {
                    DRow = dt.NewRow();
                    DRow["Particulars"] = Convert.ToString(GrdPLA.Rows[i][0]);
                    DRow["Amount"] = Convert.ToString(GrdPLA.Rows[i][1]);
                    DRow["SLNO"] = i + 1;
                    dt.Rows.Add(DRow);
                    DtAllocate = dt;
                }
            }
            if (MessageBox.Show("Do you want to Reprocess?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
            {
                DtInsert = BL.InsertProfitLossSave("I", DtAllocate, CmbMonth.Text, Txtyear.Text, "SWOT");
                MessageBox.Show("Saved Successfully");
                fillGrid();
                GrdPLA.Rows.Count = 1;
                CmbMonth.SelectedIndex = -1;
                Txtyear.Text = "";
            }
        }

        private void btnShow_Click(object sender, EventArgs e)
        {
            try
            {
                if (cmbSchMonth.Text != "" && TxtSchYear.Text != "")
                {
                    DataTable selectDtData = new DataTable();
                    selectDtData = BL.InsertProfitLossSave("S", selectDtData, cmbSchMonth.Text, TxtSchYear.Text, "SWOT");
                    GrdEditProfitLoss.Rows.Clear();
                    if (selectDtData.Rows.Count > 0)
                    {
                        for (int i = 0; i < selectDtData.Rows.Count; i++)
                        {
                            GrdEditProfitLoss.Rows.Add();
                            GrdEditProfitLoss.Rows[i].Cells[0].Value = selectDtData.Rows[i]["sch_month"].ToString();
                            GrdEditProfitLoss.Rows[i].Cells[1].Value = selectDtData.Rows[i]["sch_year"].ToString();
                        }
                        SW.SWRowHeaderNo(GrdEditProfitLoss);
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

        private void Btnshowall_Click(object sender, EventArgs e)
        {
            try
            {
                if (cmbSchMonth.Text != "" && TxtSchYear.Text != "")
                {
                    DataTable selectDtData = new DataTable();
                    selectDtData = BL.InsertProfitLossSave("All", selectDtData, cmbSchMonth.Text, TxtSchYear.Text, "SWOT");
                    GrdEditProfitLoss.Rows.Clear();
                    if (selectDtData.Rows.Count > 0)
                    {
                        for (int i = 0; i < selectDtData.Rows.Count; i++)
                        {
                            GrdEditProfitLoss.Rows.Add();
                            GrdEditProfitLoss.Rows[i].Cells[0].Value = selectDtData.Rows[i]["sch_month"].ToString();
                            GrdEditProfitLoss.Rows[i].Cells[1].Value = selectDtData.Rows[i]["sch_year"].ToString();
                        }
                        SW.SWRowHeaderNo(GrdEditProfitLoss);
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

        private void GrdEditProfitLoss_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdEditProfitLoss.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdEditProfitLoss.CurrentCell.ColumnIndex == 2)
                    {
                        CmbMonth.Text = Convert.ToString(GrdEditProfitLoss.CurrentRow.Cells[0].Value);
                        Txtyear.Text = Convert.ToString(GrdEditProfitLoss.CurrentRow.Cells[1].Value);
                        fillFlexGrid();
                        tabControl1.SelectedTab = Add;
                    }
                    else if (GrdEditProfitLoss.CurrentCell.ColumnIndex == 3)
                    {


                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.InsertProfitLossSave("Delete", DeleteDtData, CmbMonth.Text, Txtyear.Text, "SWOT");
                            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                            if (StrDeleteErrorResult == "547")
                            {
                                MessageBox.Show("Referance Key Error", SW.strCompanyName);
                            }
                            else if (StrDeleteErrorResult == "No Error")
                            {
                                fillGrid();
                                MessageBox.Show("Deleted Successfully", SW.strCompanyName);
                            }
                            else
                            {
                                MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                            }
                            SW.SWCntrlsClear(this);

                            fillGrid();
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

        private void fillFlexGrid()
        {
            GrdPLA.Clear();
            DataTable dt = new DataTable();
            dt = BL.InsertProfitLossSave("FillFlex", dt, CmbMonth.Text, Txtyear.Text, "");
            if (dt.Rows.Count > 0)
            {
                GrdPLA.Rows[0][0] = "Particulars";
                GrdPLA.Rows[0][1] = "Amount";
                for (int i = 1; i < dt.Rows.Count; i++)
                {
                    GrdPLA.Rows.Add();
                    GrdPLA.Rows[i][0] = dt.Rows[i]["Particulars"].ToString();
                    GrdPLA.Rows[i][1] = dt.Rows[i]["Amount"].ToString();
                }
            }
        }

        private void fillGrid()
        {
            GrdEditProfitLoss.Rows.Clear();
            DataTable dt = new DataTable();
            dt = BL.InsertProfitLossSave("Fill", dt, "", "", "");
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdEditProfitLoss.Rows.Add();
                    GrdEditProfitLoss.Rows[i].Cells[0].Value = dt.Rows[i]["Sch_Month"].ToString();
                    GrdEditProfitLoss.Rows[i].Cells[1].Value = dt.Rows[i]["Sch_Year"].ToString();
                }
            }
        }

        private void GrdEditProfitLoss_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdEditProfitLoss);
        }

        private void GrdEditProfitLoss_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdEditProfitLoss);
        }

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            GrdPLA.Rows.Count = 1;
            CmbMonth.SelectedIndex = -1;
            Txtyear.Text = "";
        }
    }
}

