using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data;

namespace SWOT_MFG
{
    class MdlAuto
    {
        public static string StrAccYear;
        public static string StrAccYearNew;
        public static string strselectQuery;
        public static string strSelectSQL;
        public static string Tmpfield;
        public static string Sfield1;
        public static string Sfield2;
        public static string Sfield3;
        public static string Sfield4;
        public static string Sfield5;
        public static int AccountEditable = 0;
        public static int Accounts = 0;
        public static int AccSerialNo = 0;
        public static String Msgdata = "Should Not Allow To Change";
        
        public static string Sfield6;
        public static string Sfield7;
        public static string Sfield8;
        public static string TmpSortFld;
        public static string TmpSortFld1;
        public static string TmpFldSize;
        public static string TmpOrder;
        public static string TmpLvwH1;
        public static string TmpLvwH2;
        public static string TmpLvwH3;
        public static string TmpLvwH4;
        public static string TmpLvwH5;
        public static string TmpLvwH6;
        public static string TmpLvwH7;
        public static string TmpLvwH8;
        public static Form FrmName;
        public static string tmpSub;
        public static string StrUserName;
        public static DateTime PreviousLoginDate;
        public static string StrEmployeeCode;
        public static string StrDepartmentCode;
        public static string StrWeekNo;
        public static string StrFromDate;
        public static string StrToDate;
        public static string StrStatus;
        public static string StrAccFinalDate;
        public static string ini_Path;
        public static int ReplaceSearch;


        public static string ini_ReportPreFix;

        public static string StrApprovalStage;
        public static string StrLeaveRequestNo;
        public static string StrLoanRequestNo;
        public static string StrResignationNo;
        public static string StrOTFormNo;
        public static string StrRequestNo; 
        public static string StrReportVar;
        public static string StrRptName;
        public static string StrTbName;
        public static string StrRptName1;
        public static string StrKeyFld;
        public static string StrKeyFldDescription;
        public static string StrKeyName;
        public static string StrKeyNameDescription;
        public static int intKeyType;
        public static string StrDateFld;
        public static int intOptDt;
        public static int intOptBas;
        public static int intDiffRpt;
        public static string strBaseFld;
        public static string strBaseDescription;
        public static string strBaseName;
        public static string strBaseNamedescription;
        public static int intBaseType;
        public static string Strtitle;
        public static int intOptBet;
        public static int CurrentJCNo;
       
        public static string StrParameter;
        public static string StrParameterFlag;
        public static int StrSelectedTab;
        public static string StrLoginEmployeeCode;
        public static string StrLoginEmployeeName;
        public static string StrLoginDesignationCode;
        public static string StrLoginDesignationName;
        public static string StrLoginDepartmentCode;
        public static string StrLoginDepartmentName;
        public static string tmpCarryStr;
        
        public static string StrRptStatus;
        public static string StrRptAppStage;
        public static bool boolvar = true;
        public static string StrRptProjectName;
        public static string StrMonth;
        public static string StrYear;
        public static string StrCategory;
        public static string StrFlagMISTImeSheet = "false";
        public static string StrFlagMISTImeSheetNeed = "0";
       
        public static string StrRptMonth;
        public static string StrRptYear;
        public static bool MasterLogin=false;
        public static string StrUpate = "0";
        public static string StrDelete = "0";
        public static string StrPoNo;
        public static string UserType;
        public static string StrComputerName;
        public static string SystemIP;
        public static string StrPINNo;
        public static string StrEditWeekNo;
        public static string StrEditEmployeeCode;
        public static string StrEditEmployeeName;
        
        public static long StrApprovalCount;
        public static long StrStatusCount;
        public static DataSet ApprovalList;
        public static DataSet StatusList;
        public static string StrRptAccYear;
        public static string StrView = "0";
        public static string StrAdd = "0";
        
        public static string ini_Release;
        public static string ini_Version;
        public static string ini_Report;

        //public static string Sfield8;
        public static string Sfield9;

        public static string SpName;
        public static string Type;
        public static string ModuleName;
        public static string BomPart;
        public static int BomApprove;
        public static int RevNo = 0;
        public static string CommonReport;
        public static int EmployeeReport = 0;
        public static int Attendancerefresh = 0;

        public static string LState;
        public static string VState;
        public static int PendingApprovalCount = 0;
        public static DataTable ApprovalPendingDT;
        public static string CompanyName;
        public static string CompanyName1;
        public static string UNAPPROVEDVENDOR;
        public static string IMAGEPATH;

        public static int InvoiceFlag = 0;
        public static int ItemApproval = 0;
        public static int Budget = 0;

        public static int AccApplicable = 0;
        public static int Rpt = 0;
        public static int BankRptUma = 0;
        public static int Gateinward = 0;
        public static int Vendor = 0;
        public static int Approval = 0;

        public static int ScInComing = 0;
        public static string ToolHistory;

        public static int ToolHistoryNewFormat;

        public static int ApprovalCount = 0;
        public static string NewCustomer = "";
        public static string NewCustomerName = "";
        public static int UserProfileActivated = 0;
        public static string ini_BuildDatetime;
        public static int EnqDasdBDFeasibility;
        public static int Lateminute = 0;

        public static string StrFromMonth = "";
        public static string StrToMonth = "";
        public static string StrFromYear = "";
        public static string StrToYear = "";
        public static string StrEmpCode = "";
        
    }
}
