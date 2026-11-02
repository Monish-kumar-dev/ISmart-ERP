using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Data;
using System.Windows.Forms;
using System.Data.SqlClient;
using System.Drawing;
using Microsoft.VisualBasic;
using System.IO;
using System.Security;
using System.Security.Cryptography;
using System.Windows.Forms.PropertyGridInternal;
using System.Text.RegularExpressions;
using VB = Microsoft.VisualBasic;
using CrystalDecisions.Shared;
using CrystalDecisions.CrystalReports.Engine;
using C1.Win.C1FlexGrid;
using ZXing;
using System.Configuration;
using System.Globalization;
namespace SWOT_MFG
{
    public class SWOTCommon
    {
        public string code1;
        public string varType;
        public string UserName;
        public string CEdit;
        public string CAdd;
        public string CDelete;
        public string Pass;
        public string ini_SERVERNAME = null;
        public string ini_DATABASENAME = null;
        public string ini_USERID = null;
        public string ini_PASSWORD = null;
        public string ini_address1 = null;
        public string ini_address2 = null;
        public string FINALINSPRPT = null;
        public string SUP_DEBITNOTE = null;
        public bool BoolFlag=true;
        private Boolean Flag;
        public string strCompanyName = "ISMART";
        public string SWMsgTitle = "ISMART";
        private int count;
        public SqlConnection SWSqlConnection;
        BusinessRule BR = new BusinessRule();
       
        ReportDocument cryRpt;
        public SqlConnection SwotConnection()
        {
            //MdlAuto.UnApprovedVendor = System.Configuration.ConfigurationSettings.AppSettings["UnApprovedVendor"];
            Readinifile();
            SqlConnection con = new SqlConnection("Data Source=" + ini_SERVERNAME + ";Initial Catalog=" + ini_DATABASENAME + ";User ID=" + ini_USERID + ";password=" + ini_PASSWORD);
            return con;
        }
          public void SetDBLogonForReport(ConnectionInfo connectionInfo, ReportDocument reportDocument)
        {
            Tables tables = reportDocument.Database.Tables;
            foreach (CrystalDecisions.CrystalReports.Engine.Table table in tables)
            {
                TableLogOnInfo tableLogonInfo = table.LogOnInfo;
                tableLogonInfo.ConnectionInfo = connectionInfo;
                table.ApplyLogOnInfo(tableLogonInfo);
            }
        }

          public SqlConnection SwotConnection1()
          {
              //MdlAuto.UnApprovedVendor = System.Configuration.ConfigurationSettings.AppSettings["UnApprovedVendor"];
              Readinifile();
              SqlConnection con = new SqlConnection("Initial Catalog=" + ini_DATABASENAME + "");
              string DataBase = Convert.ToString(con);
              return con;
          }
          public Bitmap GenerateBarCode(int width, int height, string text)
          {
              var bw = new ZXing.BarcodeWriter();
              var encOptions = new ZXing.Common.EncodingOptions() { Width = width, Height = height, Margin = 0 };
              bw.Options = encOptions;
              bw.Format = ZXing.BarcodeFormat.CODE_128;
              var result = new Bitmap(bw.Write(text));
              return result;
          }
          public void SWSetAutoCompleteGridColumn(C1FlexGrid flexGrid, DataTable dt, int targetColumnIndex)
          {
              AutoCompleteStringCollection namesCollection = new AutoCompleteStringCollection();

              if (dt.Rows.Count > 0)
              {
                  for (int i = 0; i < dt.Rows.Count; i++)
                  {
                      namesCollection.Add(dt.Rows[i][0].ToString());
                  }
              }



              // //flexGrid.AutoCompleteMode = AutoCompleteMode.Suggest;
              // //flexGrid.AutoCompleteSource = AutoCompleteSource.CustomSource;
              // //flexGrid.AutoCompleteCustomSource = namesCollection;

              //// flexGrid.BeforeEdit += (sender, e) =>
              ////{
              ////    if (e.Col == targetColumnIndex)
              ////    {
              ////        string currentText = flexGrid[e.Row, e.Col].ToString();

              ////        var suggestions = namesCollection.Cast<string>()
              ////            .Where(x => x.StartsWith(currentText, StringComparison.OrdinalIgnoreCase))
              ////            .ToList();

              ////        if (suggestions.Count > 0)
              ////        {

              ////            flexGrid[e.Row, e.Col] = suggestions[0];
              ////        }
              ////    }


              ////};
              flexGrid.BeforeEdit += (sender, e) =>
              {
                  if (e.Col == targetColumnIndex)
                  {
                      // Safely check if the current cell value is null
                      object currentCellValue = flexGrid[e.Row, e.Col];
                      string currentText = currentCellValue != null ? currentCellValue.ToString() : string.Empty;

                      var suggestions = namesCollection.Cast<string>()
                          .Where(x => x.StartsWith(currentText, StringComparison.OrdinalIgnoreCase))
                          .ToList();

                      if (suggestions.Count > 0)
                      {
                          flexGrid[e.Row, e.Col] = suggestions[0];
                      }
                  }
              };
          }

      
          public bool CompGridCheckReaptedTwo(C1FlexGrid Grd, string strdata, string strdata1, int intcolumn0, int intcolumn1)
          {
              bool retchk = true;
              int i = 0;
              int j = 0;
              j = Grd.Rows.Count;

              if (j > 1)
              {
                  for (i = 0; i <= j - 1; i++)
                  {
                      if (strdata == Convert.ToString(Grd[i, 1]))
                      {
                          if (strdata1 == Convert.ToString(Grd[i, 2]))
                          {
                              retchk = false;
                              break;
                          }
                      }
                  }
              }
              return retchk;
          }
          public int SWGetMaxValueOpening(string strTableName, string strFieldName, string strCondName, string strCondField, string strCondName1, string strCondField1)
          {
              int count = 0;
              string sql;
              SqlDataReader dr;
              SqlCommand cmd;
              SqlConnection con;
              con = SwotConnection();
              con.Open();

              if (strCondField == "")
              {
                  sql = "SELECT MAX(CAST(" + strFieldName + " AS INT)) as IncNo FROM " + strTableName;
              }
              else if (strCondField != "" & strCondField1 == "")
              {
                  sql = "SELECT MAX(CAST(" + strFieldName + " AS INT)) as IncNo FROM " + strTableName + " where " + strCondField + " ='" + strCondName + "'";
              }
              else
              {
                  sql = "SELECT MAX(CAST(" + strFieldName + " AS INT)) as IncNo FROM " + strTableName + " where " + strCondField + " ='" + strCondName1 + "' and " + strCondName + " ='" + strCondField1 + "'";
              }

              cmd = new SqlCommand(sql, con);
              dr = cmd.ExecuteReader();

              while (dr.Read())
              {
                  if (dr["IncNo"] == DBNull.Value)
                  {
                      count = 0;
                  }
                  else
                  {
                      count = Convert.ToInt32(dr["IncNo"].ToString());
                  }
              }
              dr.Close();
              con.Close();
              return count;
          }
          public string SWGet_NameFour(string S_Name, string Tbl_Name, string ConFild, string Cond, string ConFild1, string Cond1, string ConFild2, string Cond2, string ConFild3, string Cond3)
          {
              SqlConnection con;
              SqlCommand cmd;
              SqlDataReader dr;
              string qry = null;
              code1 = "";
              con = SwotConnection();
              con.Open();
              if ((ConFild != "") && (Cond != ""))
              {
                  qry = "Select Distinct " + S_Name + " from " + Tbl_Name + " where " + ConFild + "='" + Cond + "'";
              }
              if ((ConFild != "") && (Cond != "") && (ConFild1 != "") && (Cond1 != ""))
              {
                  qry = "Select Distinct " + S_Name + " from " + Tbl_Name + " where " + ConFild + "='" + Cond + "' and " + ConFild1 + "='" + Cond1 + "'";
              }
              if ((ConFild != "") && (Cond != "") && (ConFild1 != "") && (Cond1 != "") && (ConFild2 != "") && (Cond2 != ""))
              {
                  qry = "Select Distinct " + S_Name + " from " + Tbl_Name + " where " + ConFild + "='" + Cond + "' and " + ConFild1 + "='" + Cond1 + "' and " + ConFild2 + "='" + Cond2 + "'";
              }
              if ((ConFild != "") && (Cond != "") && (ConFild1 != "") && (Cond1 != "") && (ConFild2 != "") && (Cond2 != "") && (ConFild3 != "") && (Cond3 != ""))
              {
                  qry = "Select Distinct " + S_Name + " from " + Tbl_Name + " where " + ConFild + "='" + Cond + "' and " + ConFild1 + "='" + Cond1 + "' and " + ConFild2 + "='" + Cond2 + "' and " + ConFild3 + "='" + Cond3 + "'";
              }
              cmd = new SqlCommand(qry, con);
              dr = cmd.ExecuteReader();
              if (dr.Read())
              {
                  code1 = dr[0].ToString();
              }
              dr.Close();
              con.Close();
              return code1;
          }
          public bool SWGridCheckReaptedFourNew(DataGridView Grd, string strdata, Decimal strdata1, Decimal strdata2, Decimal strdata3, int intcolumn0, int intcolumn1, int intcolumn2, int intcolumn3)
          {
              bool retchk = true;
              int i = 0;
              int j = 0;
              j = Grd.RowCount;

              if (j > 1)
              {
                  for (i = 0; i <= j - 1; i++)
                  {
                      if (strdata == Convert.ToString(Grd.Rows[i].Cells[intcolumn0].Value))
                      {
                          if (strdata1 == Convert.ToDecimal(Convert.ToString(Grd.Rows[i].Cells[intcolumn1].Value)))
                          {
                              if (strdata2 == Convert.ToDecimal(Convert.ToString(Grd.Rows[i].Cells[intcolumn2].Value)))
                              {
                                  if (strdata3 == Convert.ToDecimal(Convert.ToString(Grd.Rows[i].Cells[intcolumn3].Value)))
                                  {
                                      retchk = false;
                                      break;
                                  }
                              }
                          }
                      }
                  }
              }
              return retchk;
          }

          public string checkErrorinDatatable(DataTable CheckError_DT)
          {
              if (CheckError_DT.Rows.Count > 0)
              {
                  if (CheckError_DT.Columns[0].ColumnName.ToString() == "ErrorLine")
                  {
                      return CheckError_DT.Rows[0]["ErrorMessage"].ToString();
                  }
                  else if (CheckError_DT.Columns[0].ColumnName.ToString() == "ErrorNumber")
                  {
                      return CheckError_DT.Rows[0]["ErrorMessage"].ToString();
                  }
                  else
                  {
                      return "No Error";
                  }
              }
              else
              {
                  if (CheckError_DT.Columns[0].ColumnName.ToString().Substring(0, 5) == "Stock")
                  {
                      return CheckError_DT.Columns[0].ColumnName.ToString();
                  }
                  else
                  {
                      return "No Error";
                  }
              }
          }
          public void NumberFormatfour(TextBox Text)
          {
              double d;

              if (Text.Text == "")
              {
                  Text.Text = "0.0000";
              }

              else if (double.TryParse(Text.Text, out d))
              {
                  Text.Text = string.Format("{0:.0000}", d);
              }

              if (Text.Text == ".0000")
              {
                  Text.Text = "0.0000";
              }
          }
          public string CurrencyFormat(double iValue, bool SignNeeded, int NoOfDecimal, string CurrencyType)
          {
              ///iValue - Sent From Front End
              ///SignNeeded - If Need Cuntry Sign Mention true No Need to Show Currency Sign Mention false
              ///NoOfDecimal - Mention How Many Decimal Want After the Dot Symbol
              ///CurrencyType - It's Classified Three Types 1.INR For Indian Currency Type Like 1,00,000 
              ///2.USD For United States Currency Type Like 1,000,000
              ///3.Nothing Pass into type It's Show With Indian Currency Sign & USD Number Format LIKE ?1,000,000
              String DigitFormat = "";
              switch (NoOfDecimal)
              {
                  case 2:
                      DigitFormat = "C";
                      break;
                  case 3:
                      DigitFormat = "C3";
                      break;
                  case 4:
                      DigitFormat = "C4";
                      break;
                  case 5:
                      DigitFormat = "C5";
                      break;
                  case 6:
                      DigitFormat = "C6";
                      break;
              }
              CultureInfo cuInfo;
              if (CurrencyType == "INR")
              {
                  cuInfo = new CultureInfo("hi-IN");

                  if (SignNeeded == true)
                      return (iValue.ToString(DigitFormat, cuInfo));
                  return iValue.ToString(DigitFormat, cuInfo).Remove(0, 2).Trim();
              }
              else if (CurrencyType == "USD")
              {
                  cuInfo = new CultureInfo("en-US");

                  if (SignNeeded == true)
                      return (iValue.ToString(DigitFormat, cuInfo));
                  return iValue.ToString(DigitFormat, cuInfo).Remove(0, 2).Trim();
              }
              else
              {
                  cuInfo = new CultureInfo("en-US");

                  if (SignNeeded == true)
                      return (iValue.ToString(DigitFormat, cuInfo));
                  return iValue.ToString(DigitFormat, cuInfo).Replace("$", "").Replace("(", "-").Replace(")", "").Trim();
                  //return iValue.ToString(DigitFormat);
              }//().Remove(0, 2).Trim();
          }
          public bool ChkAccountsValueUpdate(DataGridView GridName, double PreviousValue, string accountcode, string BYTO)
          {
              bool Rslt = true;
              double CurrentValue = 0;
              for (int l = 0; l < GridName.Rows.Count; l++)
              {
                  if ((Convert.ToString(GridName.Rows[l].Cells[0].Value) == BYTO) && Convert.ToString(GridName.Rows[l].Cells[1].Value) == accountcode)
                  {
                      if (BYTO == "BY")
                      {
                          CurrentValue = CurrentValue + Convert.ToDouble(GridName.Rows[l].Cells[3].Value);
                      }
                      else if (BYTO == "Cash")
                      {
                          CurrentValue = CurrentValue + Convert.ToDouble(GridName.Rows[l].Cells[2].Value);
                      }
                      else if (BYTO == "TO")
                      {
                          CurrentValue = CurrentValue + Convert.ToDouble(GridName.Rows[l].Cells[4].Value);
                      }
                  }
              }
              if (PreviousValue != CurrentValue)
              {
                  Rslt = false;
              }
              return Rslt;
          }
          public double AutoAdjustBillRef(double currentrowValue, double OrgValue, double AdjustedValue)
          {
              //OrgValue = 0.00; AdjustedValue = 0.00; OrgValue = Convert.ToDouble(txtAmount.Text); AdjustedValue = Convert.ToDouble(TxtTotalAmount1.Text);
              double Rsult = 0.00;
              if (OrgValue > 0)
              {
                  /*if (OrgValue <= currentrowValue)
                  {
                      GrdSupplierPayment.Rows[GrdSupplierPayment.CurrentRow.Index].Cells[6].Value = OrgValue;
                  }
                  else */
                  if ((OrgValue - AdjustedValue) <= currentrowValue && (OrgValue - AdjustedValue) > 0)
                  {
                      Rsult = (OrgValue - AdjustedValue);
                  }
                  else if ((OrgValue - AdjustedValue) >= currentrowValue)
                  {
                      Rsult = currentrowValue;
                  }
                  else
                  {
                      Rsult = AdjustedValue;
                  }
              }
              return Rsult;
          }

          public string SWAmtToWordDollar(string number)
          {
              string temp;
              string dollars, cent;
              dollars = cent = string.Empty;
              int decimalPlace, count;
              string hundreds, words;
              hundreds = words = string.Empty;
              string[] places = new string[9];
              places[0] = "Thousand";
              places[2] = "Lakh";
              places[4] = "Crore";
              places[6] = "Arab";
              places[8] = "Kharab";
              string[] no = number.Split('.');
              decimalPlace = number.IndexOf('.');
              if (decimalPlace > 0)
              {
                  temp = no[1].PadLeft(2, '0');
                  if (Convert.ToInt16(temp) > 0)
                  {
                      cent = " and " + ConvertTens(temp).Trim() + " Cent";
                  }
              }
              no[0] = no[0].PadLeft(3, '0');
              hundreds = ConvertHundreds(no[0].Substring(no[0].Length - 3));
              no[0] = no[0].Substring(0, no[0].Length - 3);
              count = 0;
              while (no[0] != string.Empty)
              {
                  if (no[0].Length == 1)
                  {
                      words = ConvertDigit(no[0]) + " " + places[count] + " " + words;
                      no[0] = no[0].Substring(0, no[0].Length - 1);
                  }
                  else
                  {
                      temp = no[0].Substring(no[0].Length - 2);
                      words = ConvertTens(temp) + " " + places[count] + " " + words;
                      no[0] = no[0].Substring(0, no[0].Length - 2);
                  }
                  count += 2;
              }
              return "Dollars " + words.Trim() + " " + hundreds.Trim() + cent + " Only";
          }
          public bool AccYeatDateCheck(DateTime Dt)
          {
              bool DTStatus = true;
              string sMinYear, sMaxYear;
              sMinYear = MdlAuto.StrAccYear.Substring(0, 4);
              sMaxYear = MdlAuto.StrAccYear.Substring(5, 4);

              string date = "01/04" + "/" + sMinYear;
              DateTime dStDate = Convert.ToDateTime(date);

              string date2 = "31/03" + "/" + sMaxYear;
              DateTime dStDate2 = Convert.ToDateTime(date2);

              if (Dt > dStDate2 || Dt < dStDate)
              {
                  MessageBox.Show("Date Exceed From the Accounting Year");
                  DTStatus = false;
              }
              return DTStatus;
          }
          public bool SWFlexGridCheckReapted(C1FlexGrid Grd, string strdata, int intcolumn)
          {
              bool retchk = true;
              int i = 0;
              int j = 0;
              j = Grd.Rows.Count;
              if (j > 1)
              {
                  for (i = 0; i <= j - 1; i++)
                  {
                      if (strdata == Convert.ToString(Grd[i, intcolumn]))
                      {
                          retchk = false;
                          break;
                      }
                  }
              }
              return retchk;
          }
        public void PrintRpt(String ReportName, String TableName, String Condition, String Data)
        {
            Readinifile();
            String reportPath = String.Format("{0}\\Reports\\" + ReportName + "", Path.GetDirectoryName(Application.ExecutablePath));
            cryRpt = new ReportDocument();
            cryRpt.Load(reportPath);
            cryRpt.DataDefinition.FormulaFields[0].Text = "'" + strCompanyName + "' ";

            String strFormula = ("({" + TableName + "." + Condition + "} = '") + Data + "')";

            ConnectionInfo connectionInfo = new ConnectionInfo();
            connectionInfo.ServerName = ini_SERVERNAME.Trim();
            connectionInfo.DatabaseName = ini_DATABASENAME.Trim();
            connectionInfo.UserID = ini_USERID.Trim();
            connectionInfo.Password = ini_PASSWORD.Trim();
            SetDBLogonForReport(connectionInfo, cryRpt);
            cryRpt.Refresh();
            cryRpt.RecordSelectionFormula = strFormula;
            cryRpt.PrintToPrinter(1, true, 0, 0);
            cryRpt.Close();
        }
        public void AllowNumeric(TextBox Text, KeyPressEventArgs e)
        {
            if (!char.IsControl(e.KeyChar) && !char.IsDigit(e.KeyChar) && e.KeyChar != '.')
            {
                e.Handled = true;
            }

            // only allow one decimal point
            if (e.KeyChar == '.'
                && (Text).Text.IndexOf('.') > -1)
            {
                e.Handled = true;
            }
        }
        public void SpaceValidate(TextBox Text, KeyPressEventArgs e)
        {
            if (Text.SelectionStart == 0)
            {
                if (e.Handled = (e.KeyChar == (char)Keys.Space))
                {
                    MessageBox.Show("Space are not allowed");
                }
            }
            else
            {
                if ((e.KeyChar == ' ') && (Text.Text.Length > 0))
                {
                    if (Text.Text[Text.Text.Length - 1] == ' ')
                        e.Handled = true;
                }
            }
        }
        public void NumberFormatthree(TextBox Text)
        {
            double d;

            if (Text.Text == "")
            {
                Text.Text = "0.000";
            }

            else if (double.TryParse(Text.Text, out d))
            {
                Text.Text = string.Format("{0:.000}", d);
            }

            if (Text.Text == ".000")
            {
                Text.Text = "0.000";
            }
        }



        //public void AllowNumeric(TextBox Text, KeyPressEventArgs e)
        //{
        //    if (!char.IsControl(e.KeyChar) && !char.IsDigit(e.KeyChar) && e.KeyChar != '.')
        //    {
        //        e.Handled = true;
        //    }

        //    // only allow one decimal point
        //    if (e.KeyChar == '.'
        //        && (Text).Text.IndexOf('.') > -1)
        //    {
        //        e.Handled = true;
        //    }
        //}

        public void FlexAllowNumeric(TextBox Text, KeyPressEventArgs e)
        {
            if (!char.IsControl(e.KeyChar) && !char.IsDigit(e.KeyChar) && e.KeyChar != '.')
            {
                e.Handled = true;
            }

            if (e.KeyChar == '.' && (Text).Text.IndexOf('.') > -1)
            {
                e.Handled = true;
            }

            int cursorPosLeft = Text.SelectionStart;
            int cursorPosRight = Text.SelectionStart + Text.SelectionLength;

            string result = Text.Text.Substring(0, cursorPosLeft) + e.KeyChar + Text.Text.Substring(cursorPosRight);
            string[] parts = result.Split('.');

            if (parts.Length > 1)
            {
                if (parts[1].Length > 2 || parts.Length > 2)
                {
                    if (e.KeyChar != '\b')
                    {
                        e.Handled = true;
                    }
                }
            }


        }
        public void FlexAllowNumericFive(TextBox Text, KeyPressEventArgs e)
        {
            if (!char.IsControl(e.KeyChar) && !char.IsDigit(e.KeyChar) && e.KeyChar != '.')
            {
                e.Handled = true;
            }

            if (e.KeyChar == '.' && (Text).Text.IndexOf('.') > -1)
            {
                e.Handled = true;
            }

            int cursorPosLeft = Text.SelectionStart;
            int cursorPosRight = Text.SelectionStart + Text.SelectionLength;

            string result = Text.Text.Substring(0, cursorPosLeft) + e.KeyChar + Text.Text.Substring(cursorPosRight);
            string[] parts = result.Split('.');

            if (parts.Length > 1)
            {
                if (parts[1].Length > 6 || parts.Length > 6)
                {
                    if (e.KeyChar != '\b')
                    {
                        e.Handled = true;
                    }
                }
            }


        }
        public string FromToMonthProcess(ComboBox FromMonth, ComboBox ToMonth)
        {
            var months = @"and CONVERT(varchar(3), datename(month, InvoiceDate)) in (";
            if (FromMonth.SelectedIndex <= ToMonth.SelectedIndex)
            {
                for (int i = FromMonth.SelectedIndex; i <= ToMonth.SelectedIndex; i++)
                {
                    months += "'" + FromMonth.Items[i].ToString().Substring(0, 3) + "',";
                }
            }
            else if (FromMonth.SelectedIndex >= ToMonth.SelectedIndex)
            {
                var i = FromMonth.SelectedIndex;
                while (i <= 11)
                {
                    months += "'" + FromMonth.Items[i].ToString().Substring(0, 3) + "',";
                    i++;
                }
                i = 1;
                while (ToMonth.SelectedIndex >= i)
                {
                    months += "'" + FromMonth.Items[i].ToString().Substring(0, 3) + "',";
                    i++;
                }
            }

            months = months.Substring(0, months.Length - 1) + ")";
            return months;
        }

        public int SWGetLastRecord(string strTableName, string strFieldName, string strCondName, string strCondField, string strCondName1, string strCondField1)
        {
            string sql;
            SqlDataReader dr;
            SqlCommand cmd;
            SqlConnection con;
            con = SwotConnection();
            con.Open();

            if (strCondField == "")
            {
                sql = "SELECT MAX(" + strFieldName + ") as IncNo FROM " + strTableName;
            }
            else if (strCondField != "" & strCondField1 == "")
            {
                sql = "SELECT MAX(" + strFieldName + ") as IncNo FROM " + strTableName + " where " + strCondField + " ='" + strCondName1 + "'";
            }
            else
            {
                sql = "SELECT MAX(" + strFieldName + ") as IncNo FROM " + strTableName + " where " + strCondField + " ='" + strCondName1 + "' and " + strCondName + " ='" + strCondField1 + "'";
            }
            cmd = new SqlCommand(sql, con);
            dr = cmd.ExecuteReader();
            while (dr.Read())
            {
                if (dr["IncNo"] == DBNull.Value)
                {
                    count = 1;
                }
                else
                {
                    count = Convert.ToInt32(dr["IncNo"].ToString());
                    count += 1;
                }
            }
            dr.Close();
            con.Close();
            return count;
        }


        public void FlexAllowNumericthree(TextBox Text, KeyPressEventArgs e)
        {
            if (!char.IsControl(e.KeyChar) && !char.IsDigit(e.KeyChar) && e.KeyChar != '.')
            {
                e.Handled = true;
            }

            if (e.KeyChar == '.'
               && (Text).Text.IndexOf('.') > -1)
            {
                e.Handled = true;
            }


            int cursorPosLeft = Text.SelectionStart;

            int cursorPosRight = Text.SelectionStart + Text.SelectionLength;

            string result = Text.Text.Substring(0, cursorPosLeft) + e.KeyChar + Text.Text.Substring(cursorPosRight);

            string[] parts = result.Split('.');

            if (parts.Length > 1)
            {

                if (parts[1].Length > 3 || parts.Length > 2)
                {
                    if (e.KeyChar != '\b')
                    {
                        e.Handled = true;
                    }

                }

            }




        }
        public void charValidate(TextBox Text, KeyPressEventArgs e)
        {
            if (!char.IsControl(e.KeyChar) && !char.IsLetter(e.KeyChar) && (e.KeyChar != ' '))
            {
                e.Handled = true;
            }

        }
        public void CheckDateKeypress(TextBox textbox, KeyPressEventArgs e)
        {
            int keyascii = 0;
            keyascii = Convert.ToInt32(e.KeyChar);
            if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
            {
                if (SWDateChar(keyascii) != 0)
                {
                    SWDate(keyascii, textbox);
                    e.Handled = true;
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
        public void NumberFormat(TextBox Text)
        {
            double d;

            if (Text.Text == "")
            {
                Text.Text = "0.00";
            }

            else if (double.TryParse(Text.Text, out d))
            {
                Text.Text = string.Format("{0:.00}", d);
            }

            if (Text.Text == ".00")
            {
                Text.Text = "0.00";
            }
        }
        public bool ValidateLeafYear(TextBox Text)
        {
            DateTime value;
            if (!DateTime.TryParse(Text.Text, out value))
            {
                Text.Clear();
                Text.Focus();
                return true;
            }
            else
            {
                return false;
            }
        }
        public string SWGenAccYear()
        {
            int NextYr = 0;
            int PrevYr = 0;
            String AccYr = null;
            System.DateTime Nowdt = default(System.DateTime);
            SqlConnection cnn = new SqlConnection();
            cnn = SwotConnection();
            cnn.Open();
            System.DateTime dt = default(System.DateTime);
            SqlCommand cmd = new SqlCommand("select getdate()", cnn);
            dt = Convert.ToDateTime(cmd.ExecuteScalar());
            Nowdt = dt;
            if (Convert.ToInt32(Nowdt.Month) > 3)
            {
                NextYr = Convert.ToInt32(Nowdt.Year) + 1;
                AccYr = Nowdt.Year.ToString() + "-" + NextYr.ToString();
            }
            else
            {
                PrevYr = Convert.ToInt32(Nowdt.Year) - 1;
                AccYr = PrevYr.ToString() + "-" + Nowdt.Year.ToString();
            }
            cnn.Close();
            return AccYr;
        }
        public bool SWValidateDate(string strDate)
        {
            
            DataTable dt1 = new DataTable();
            Blayer BL = new Blayer();

            dt1 = BL.CheckDate(strDate, MdlAuto.StrAccYear);
            if (Convert.ToInt16(dt1.Rows[0][0].ToString()) == 1)
                return true;
            else
                return false;
        }
        public string CheckErrorinDatatable(DataTable CheckError_DT)
        {
            if (CheckError_DT.Rows.Count > 0)
            {
                if (CheckError_DT.Columns[0].ColumnName.ToString() == "ErrorNumber")
                {
                    return CheckError_DT.Rows[0]["ErrorMessage"].ToString();
                }
                else
                {
                    return "No Error";
                }
            }
            else
            {
                return "No Records";
            }
        }
        public void SWSetAutoCompleteTextBox(TextBox txtBox,DataTable dt)
        {
            AutoCompleteStringCollection namesCollection = new AutoCompleteStringCollection();
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    namesCollection.Add(dt.Rows[i][0].ToString());
                }
            }
           
        
            txtBox.AutoCompleteMode = AutoCompleteMode.Suggest;
            txtBox.AutoCompleteSource = AutoCompleteSource.CustomSource;
            txtBox.AutoCompleteCustomSource = namesCollection;

            

        }


        public void SWSetAutoCompletecomboBox(ComboBox ComboBox, DataTable dt)
        {
            AutoCompleteStringCollection namesCollection = new AutoCompleteStringCollection();
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    namesCollection.Add(dt.Rows[i][0].ToString());
                }
            }
          
            ComboBox.AutoCompleteMode = AutoCompleteMode.Suggest;
            ComboBox.AutoCompleteSource = AutoCompleteSource.CustomSource;
            ComboBox.AutoCompleteCustomSource = namesCollection;

        }



        public void SWFormButtonStatus(Form frmform, string strStatus)
        {
            if (MdlAuto.StrUserName != "SWOT" && MdlAuto.StrUserName != "ADMIN")
            {
                foreach (Control co in frmform.Controls)
                {
                    if (co is TabControl)
                    {
                        foreach (Control TP in co.Controls)
                        {
                            if (TP is TabPage)
                            {
                                foreach (Control TPCtrl in TP.Controls)
                                {
                                    if (TPCtrl is GroupBox || TPCtrl is Panel)
                                    {
                                        foreach (Control GBCtrl in TPCtrl.Controls)
                                        {
                                            if (GBCtrl.GetType().ToString() == "System.Windows.Forms.Button")
                                            {
                                                if (strStatus == "Save")
                                                {
                                                    if (GBCtrl.Text == "&Update")
                                                    {
                                                        GBCtrl.Text = "&Submit";
                                                    }
                                                }
                                                if (strStatus == "Update")
                                                {
                                                    if (GBCtrl.Text == "&Submit")
                                                    {
                                                        GBCtrl.Text = "&Update";
                                                    }
                                                }
                                                if (strStatus == "Cancel")
                                                {
                                                    if (GBCtrl.Text == "&Update")
                                                    {
                                                        GBCtrl.Text = "&Submit";
                                                    }
                                                }
                                                if (strStatus == "Exit")
                                                {
                                                    if (GBCtrl.Text == "&Update")
                                                    {
                                                        GBCtrl.Text = "&Submit";
                                                        if (BoolFlag != false)
                                                        {
                                                            frmform.Hide();
                                                        }
                                                    }
                                                }
                                                if (MdlAuto.StrAdd == "0")
                                                {
                                                    if (GBCtrl.Text == "&Submit")
                                                    {
                                                        GBCtrl.Enabled = false;
                                                    }
                                                }
                                                else
                                                {
                                                    if (GBCtrl.Text == "&Submit")
                                                    {
                                                        GBCtrl.Enabled = true;
                                                    }
                                                }
                                                if (MdlAuto.StrUpate == "0")
                                                {
                                                    if (GBCtrl.Text == "&Update")
                                                    {
                                                        GBCtrl.Enabled = false;
                                                    }
                                                }
                                                else
                                                {
                                                    if (GBCtrl.Text == "&Update")
                                                    {
                                                        GBCtrl.Enabled = true;
                                                    }
                                                }
                                            }
                                        }
                                    }
                                    else
                                    {
                                        if (TPCtrl.GetType().ToString() == "System.Windows.Forms.Button")
                                        {
                                            if (strStatus == "Save")
                                            {
                                                if (TPCtrl.Text == "&Update")
                                                {
                                                    TPCtrl.Text = "&Submit";
                                                }
                                            }
                                            if (strStatus == "Update")
                                            {
                                                if (TPCtrl.Text == "&Submit")
                                                {
                                                    TPCtrl.Text = "&Update";
                                                }
                                            }
                                            if (strStatus == "Cancel")
                                            {
                                                if (TPCtrl.Text == "&Update")
                                                {
                                                    TPCtrl.Text = "&Submit";
                                                }
                                            }
                                            if (strStatus == "Exit")
                                            {
                                                if (TPCtrl.Text == "&Update")
                                                {
                                                    TPCtrl.Text = "&Submit";
                                                    if (BoolFlag != false)
                                                    {
                                                        frmform.Hide();
                                                    }
                                                }
                                            }
                                            if (MdlAuto.StrAdd == "0")
                                            {
                                                if (TPCtrl.Text == "&Submit")
                                                {
                                                    TPCtrl.Enabled = false;
                                                }
                                            }
                                            else
                                            {
                                                if (TPCtrl.Text == "&Submit")
                                                {
                                                    TPCtrl.Enabled = true;
                                                }
                                            }
                                            if (MdlAuto.StrUpate == "0")
                                            {
                                                if (TPCtrl.Text == "&Update")
                                                {
                                                    TPCtrl.Enabled = false;
                                                }
                                            }
                                            else
                                            {
                                                if (TPCtrl.Text == "&Update")
                                                {
                                                    TPCtrl.Enabled = true;
                                                }
                                            }
                                        }
                                    }
                                }
                            }
                        }
                    }
                    else if (co is GroupBox || co is Panel)
                    {
                        foreach (Control TPCtrl in co.Controls)
                        {
                            if (TPCtrl.GetType().ToString() == "System.Windows.Forms.Button")
                            {
                                if (strStatus == "Save")
                                {
                                    if (TPCtrl.Text == "&Update")
                                    {
                                        TPCtrl.Text = "&Submit";
                                    }
                                }
                                if (strStatus == "Update")
                                {
                                    if (TPCtrl.Text == "&Submit")
                                    {
                                        TPCtrl.Text = "&Update";
                                    }
                                }
                                if (strStatus == "Cancel")
                                {
                                    if (TPCtrl.Text == "&Update")
                                    {
                                        TPCtrl.Text = "&Submit";
                                    }
                                }
                                if (strStatus == "Exit")
                                {
                                    if (TPCtrl.Text == "&Update")
                                    {
                                        TPCtrl.Text = "&Submit";
                                        if (BoolFlag != false)
                                        {
                                            frmform.Hide();
                                        }
                                    }
                                }
                                if (MdlAuto.StrAdd == "0")
                                {
                                    if (TPCtrl.Text == "&Submit")
                                    {
                                        TPCtrl.Enabled = false;
                                    }
                                }
                                else
                                {
                                    if (TPCtrl.Text == "&Submit")
                                    {
                                        TPCtrl.Enabled = true;
                                    }
                                }
                                if (MdlAuto.StrUpate == "0")
                                {
                                    if (TPCtrl.Text == "&Update")
                                    {
                                        TPCtrl.Enabled = false;
                                    }
                                }
                                else
                                {
                                    if (TPCtrl.Text == "&Update")
                                    {
                                        TPCtrl.Enabled = true;
                                    }
                                }
                            }
                        }
                    }
                    else
                    {
                        if (co.GetType().ToString() == "System.Windows.Forms.Button")
                        {
                            if (strStatus == "Save")
                            {
                                if (co.Text == "&Update")
                                {
                                    co.Text = "&Submit";
                                }
                            }
                            if (strStatus == "Update")
                            {
                                if (co.Text == "&Submit")
                                {
                                    co.Text = "&Update";
                                }
                            }
                            if (strStatus == "Cancel")
                            {
                                if (co.Text == "&Update")
                                {
                                    co.Text = "&Submit";
                                }
                            }
                            if (strStatus == "Exit")
                            {
                                if (co.Text == "&Update")
                                {
                                    co.Text = "&Submit";
                                    if (BoolFlag != false)
                                    {
                                        frmform.Hide();
                                    }
                                }
                            }
                            if (MdlAuto.StrAdd == "0")
                            {
                                if (co.Text == "&Submit")
                                {
                                    co.Enabled = false;
                                }
                            }
                            else
                            {
                                //if (co.Text == "&Submit")
                                //{
                                co.Enabled = true;
                                // }
                            }
                            if (MdlAuto.StrUpate == "0")
                            {
                                if (co.Text == "&Update")
                                {
                                    co.Enabled = false;
                                }
                            }
                            else
                            {
                                //if (co.Text == "&Update")
                                //{
                                co.Enabled = true;
                                //}
                            }
                        }
                    }
                    if (strStatus == "Exit")
                    {
                        if (BoolFlag != false)
                        {
                            frmform.Hide();
                        }
                        if (co.GetType().ToString() == "System.Windows.Forms.Button")
                        {
                            co.Text = "&Submit";
                            if (BoolFlag != false)
                            {
                                frmform.Hide();
                            }
                        }
                    }
                }
            }
            else if (MdlAuto.StrUserName == "SWOT" || MdlAuto.StrUserName == "ADMIN")
            {
                foreach (Control co in frmform.Controls)
                {
                    if (co is TabControl)
                    {
                        foreach (Control TP in co.Controls)
                        {
                            if (TP is TabPage)
                            {
                                foreach (Control TPCtrl in TP.Controls)
                                {
                                    if (TPCtrl is GroupBox || TPCtrl is Panel)
                                    {
                                        foreach (Control GBCtrl in TPCtrl.Controls)
                                        {
                                            if (GBCtrl.GetType().ToString() == "System.Windows.Forms.Button")
                                            {
                                                if (strStatus == "Save")
                                                {
                                                    if (GBCtrl.Text == "&Update")
                                                    {
                                                        GBCtrl.Text = "&Submit";
                                                    }
                                                }
                                                if (strStatus == "Update")
                                                {
                                                    if (GBCtrl.Text == "&Submit")
                                                    {
                                                        GBCtrl.Text = "&Update";
                                                    }
                                                }
                                                if (strStatus == "Cancel")
                                                {
                                                    if (GBCtrl.Text == "&Update")
                                                    {
                                                        GBCtrl.Text = "&Submit";
                                                    }
                                                }
                                                if (strStatus == "Exit")
                                                {
                                                    if (GBCtrl.Text == "&Update")
                                                    {
                                                        GBCtrl.Text = "&Submit";
                                                        if (BoolFlag != false)
                                                        {
                                                            frmform.Hide();
                                                        }
                                                    }
                                                }
                                                if (MdlAuto.StrAdd == "0")
                                                {
                                                    if (GBCtrl.Text == "&Submit")
                                                    {
                                                        GBCtrl.Enabled = true;
                                                    }
                                                }
                                                else
                                                {
                                                    if (GBCtrl.Text == "&Submit")
                                                    {
                                                        GBCtrl.Enabled = true;
                                                    }
                                                }
                                                if (MdlAuto.StrUpate == "0")
                                                {
                                                    if (GBCtrl.Text == "&Update")
                                                    {
                                                        GBCtrl.Enabled = true;
                                                    }
                                                }
                                                else
                                                {
                                                    if (GBCtrl.Text == "&Update")
                                                    {
                                                        GBCtrl.Enabled = true;
                                                    }
                                                }
                                            }
                                        }
                                    }
                                    else
                                    {
                                        if (TPCtrl.GetType().ToString() == "System.Windows.Forms.Button")
                                        {
                                            if (strStatus == "Save")
                                            {
                                                if (TPCtrl.Text == "&Update")
                                                {
                                                    TPCtrl.Text = "&Submit";
                                                }
                                            }
                                            if (strStatus == "Update")
                                            {
                                                if (TPCtrl.Text == "&Submit")
                                                {
                                                    TPCtrl.Text = "&Update";
                                                }
                                            }
                                            if (strStatus == "Cancel")
                                            {
                                                if (TPCtrl.Text == "&Update")
                                                {
                                                    TPCtrl.Text = "&Submit";
                                                }
                                            }
                                            if (strStatus == "Exit")
                                            {
                                                if (TPCtrl.Text == "&Update")
                                                {
                                                    TPCtrl.Text = "&Submit";
                                                    if (BoolFlag != false)
                                                    {
                                                        frmform.Hide();
                                                    }
                                                }
                                            }
                                            if (MdlAuto.StrAdd == "0")
                                            {
                                                if (TPCtrl.Text == "&Submit")
                                                {
                                                    TPCtrl.Enabled = true;
                                                }
                                            }
                                            else
                                            {
                                                if (TPCtrl.Text == "&Submit")
                                                {
                                                    TPCtrl.Enabled = true;
                                                }
                                            }
                                            if (MdlAuto.StrUpate == "0")
                                            {
                                                if (TPCtrl.Text == "&Update")
                                                {
                                                    TPCtrl.Enabled = true;
                                                }
                                            }
                                            else
                                            {
                                                if (TPCtrl.Text == "&Update")
                                                {
                                                    TPCtrl.Enabled = true;
                                                }
                                            }
                                        }
                                    }
                                }
                            }
                        }
                    }
                    else if (co is GroupBox || co is Panel)
                    {
                        foreach (Control TPCtrl in co.Controls)
                        {
                            if (TPCtrl.GetType().ToString() == "System.Windows.Forms.Button")
                            {
                                if (strStatus == "Save")
                                {
                                    if (TPCtrl.Text == "&Update")
                                    {
                                        TPCtrl.Text = "&Submit";
                                    }
                                }
                                if (strStatus == "Update")
                                {
                                    if (TPCtrl.Text == "&Submit")
                                    {
                                        TPCtrl.Text = "&Update";
                                    }
                                }
                                if (strStatus == "Cancel")
                                {
                                    if (TPCtrl.Text == "&Update")
                                    {
                                        TPCtrl.Text = "&Submit";
                                    }
                                }
                                if (strStatus == "Exit")
                                {
                                    if (TPCtrl.Text == "&Update")
                                    {
                                        TPCtrl.Text = "&Submit";
                                        if (BoolFlag != false)
                                        {
                                            frmform.Hide();
                                        }
                                    }
                                }
                                if (MdlAuto.StrAdd == "0")
                                {
                                    if (TPCtrl.Text == "&Submit")
                                    {
                                        TPCtrl.Enabled = true;
                                    }
                                }
                                else
                                {
                                    if (TPCtrl.Text == "&Submit")
                                    {
                                        TPCtrl.Enabled = true;
                                    }
                                }
                                if (MdlAuto.StrUpate == "0")
                                {
                                    if (TPCtrl.Text == "&Update")
                                    {
                                        TPCtrl.Enabled = true;
                                    }
                                }
                                else
                                {
                                    if (TPCtrl.Text == "&Update")
                                    {
                                        TPCtrl.Enabled = true;
                                    }
                                }
                            }
                        }
                    }
                    else
                    {
                        if (co.GetType().ToString() == "System.Windows.Forms.Button")
                        {
                            if (strStatus == "Save")
                            {
                                if (co.Text == "&Update")
                                {
                                    co.Text = "&Submit";
                                }
                            }
                            if (strStatus == "Update")
                            {
                                if (co.Text == "&Submit")
                                {
                                    co.Text = "&Update";
                                }
                            }
                            if (strStatus == "Cancel")
                            {
                                if (co.Text == "&Update")
                                {
                                    co.Text = "&Submit";
                                }
                            }
                            if (strStatus == "Exit")
                            {
                                if (co.Text == "&Update")
                                {
                                    co.Text = "&Submit";
                                    if (BoolFlag != false)
                                    {
                                        frmform.Hide();
                                    }
                                }
                            }
                            if (MdlAuto.StrAdd == "0")
                            {
                                if (co.Text == "&Submit")
                                {
                                    co.Enabled = true;
                                }
                            }
                            else
                            {
                                //if (co.Text == "&Submit")
                                //{
                                co.Enabled = true;
                                // }
                            }
                            if (MdlAuto.StrUpate == "0")
                            {
                                if (co.Text == "&Update")
                                {
                                    co.Enabled = true;
                                }
                            }
                            else
                            {
                                //if (co.Text == "&Update")
                                //{
                                co.Enabled = true;
                                //}
                            }
                        }
                    }
                    if (strStatus == "Exit")
                    {
                        if (BoolFlag != false)
                        {
                            frmform.Hide();
                        }
                        if (co.GetType().ToString() == "System.Windows.Forms.Button")
                        {
                            co.Text = "&Submit";
                            if (BoolFlag != false)
                            {
                                frmform.Hide();
                            }
                        }
                    }
                }

            }
        }

        public bool ValidateForm(Form myFormCtl)
        {
            var FormControls = from Control control in myFormCtl.Controls
                               orderby control.TabIndex
                               select control;
            int tmpYearVal, tmpMonVal, tmpDayVal;
            DataGrid fp = new DataGrid();
            bool vali = true;
            bool blnFlag = false;
            foreach (Control formcontrol in FormControls)
            {
                if (formcontrol is GroupBox)
                {
                    var GroupBoxControls = from Control GBcontrol in formcontrol.Controls
                                           orderby GBcontrol.TabIndex
                                           select GBcontrol;
                    foreach (Control GroupCtrl in GroupBoxControls)
                    {
                        if (GroupCtrl is TextBox || GroupCtrl is ComboBox || GroupCtrl is RichTextBox)
                        {
                            if ((GroupCtrl.Tag != null) && (!string.IsNullOrEmpty(Convert.ToString(GroupCtrl.Tag))))
                            {
                                string tags = GroupCtrl.Tag.ToString();
                                //For validating the string data
                                if (tags.Substring(0, 1) == "S")
                                {
                                    if ((GroupCtrl.Text != ""))
                                    {
                                        blnFlag = false;
                                    }
                                    else
                                    {
                                        blnFlag = true;
                                        GroupCtrl.Focus();
                                        goto msg1;
                                    }
                                }
                                //For validating the Numeric data
                                if (tags.Substring(0, 1) == "N")
                                {
                                    try
                                    {
                                        if ((GroupCtrl.Text != ""))
                                        {
                                            if ((Convert.ToDouble(GroupCtrl.Text) != 0))
                                            {
                                                if (IsNumeric(GroupCtrl.Text))
                                                {
                                                    blnFlag = false;
                                                }
                                                else
                                                {
                                                    blnFlag = true;
                                                    goto msg1;
                                                }
                                            }
                                            else
                                            {
                                                blnFlag = true;
                                                goto msg1;
                                            }
                                        }
                                        else
                                        {
                                            blnFlag = true;
                                            formcontrol.Focus();
                                            goto msg1;
                                        }
                                    }
                                    catch
                                    {
                                        blnFlag = true;
                                        formcontrol.Focus();
                                        goto msg1;
                                    }
                                }
                                //For Validating the Date Format
                                if (tags.Substring(0, 1) == "D")
                                {
                                    try
                                    {
                                        if (GroupCtrl.Text.Length == 10)
                                        {
                                            if (Convert.ToDateTime(GroupCtrl.Text).ToString() == GroupCtrl.Text)
                                            {
                                                DateTime dt = Convert.ToDateTime(GroupCtrl.Text);
                                                tmpYearVal = dt.Year;
                                                tmpMonVal = dt.Month;
                                                tmpDayVal = dt.Day;
                                                if ((Convert.ToString(tmpYearVal).Length < 4) || (Convert.ToString(tmpYearVal).Length > 4) || (tmpYearVal <= 0))
                                                {
                                                    blnFlag = true;
                                                    goto msg1;
                                                }
                                                if ((tmpMonVal <= 0) || (tmpMonVal > 12) || (Convert.ToString(tmpMonVal).Length < 2) || (Convert.ToString(tmpMonVal).Length > 2))
                                                {
                                                    blnFlag = true;
                                                    goto msg1;
                                                }
                                                if ((tmpDayVal <= 0) || (tmpDayVal > 31) || (Convert.ToString(tmpDayVal).Length < 2) || (Convert.ToString(tmpDayVal).Length > 2))
                                                {
                                                    blnFlag = true;
                                                    goto msg1;
                                                }
                                                else
                                                {
                                                    blnFlag = false;
                                                }
                                            }
                                        }
                                        else
                                        {
                                            blnFlag = true;
                                            GroupCtrl.Focus();
                                            goto msg1;
                                        }
                                    }
                                    catch
                                    {
                                        //MessageBox.Show(ex.Message);
                                        blnFlag = true;
                                        GroupCtrl.Focus();
                                        goto msg1;
                                    }

                                }
                            msg1:
                                if (blnFlag == true)
                                {
                                    MessageBox.Show(tags.Substring(2) + " should not be empty", strCompanyName);
                                    vali = false;
                                    GroupCtrl.Focus();
                                    goto retval;
                                }
                            }
                        }
                    }
                }
                else if (formcontrol is TabControl)
                {
                    foreach (Control TabPageControl in formcontrol.Controls)
                    {
                        if (TabPageControl is TabPage)
                        {
                            foreach (Control TabPageCtl in TabPageControl.Controls)
                            {
                                if (TabPageCtl is TabControl)
                                {
                                    foreach (Control TabPageControl1 in TabPageCtl.Controls)
                                    {
                                        if (TabPageControl1 is TabPage)
                                        {
                                            foreach (Control TabPageControl2 in TabPageControl1.Controls)
                                            {
                                                if (TabPageControl2 is GroupBox)
                                                {
                                                    foreach (Control GBco in TabPageCtl.Controls)
                                                    {
                                                        var AllTabControls = from Control Tab1control in GBco.Controls
                                                                             orderby Tab1control.TabIndex
                                                                             select Tab1control;
                                                        foreach (Control TabControl in AllTabControls)
                                                        {
                                                            if (TabControl is TextBox || TabControl is ComboBox || TabControl is RichTextBox)
                                                            {
                                                                if ((TabControl.Tag != null) && (!string.IsNullOrEmpty(Convert.ToString(TabControl.Tag))))
                                                                {
                                                                    string tags = TabControl.Tag.ToString();
                                                                    //For validating the string data
                                                                    if (tags.Substring(0, 1) == "S")
                                                                    {
                                                                        if ((TabControl.Text != ""))
                                                                        {
                                                                            blnFlag = false;
                                                                        }
                                                                        else
                                                                        {
                                                                            blnFlag = true;
                                                                            TabControl.Focus();
                                                                            goto msg2;
                                                                        }
                                                                    }
                                                                    //For validating the Numeric data
                                                                    if (tags.Substring(0, 1) == "N")
                                                                    {
                                                                        try
                                                                        {
                                                                            if ((TabControl.Text != ""))
                                                                            {
                                                                                if ((Convert.ToDouble(TabControl.Text) != 0))
                                                                                {
                                                                                    if (IsNumeric(TabControl.Text))
                                                                                    {
                                                                                        blnFlag = false;
                                                                                    }
                                                                                    else
                                                                                    {
                                                                                        blnFlag = true;
                                                                                        goto msg2;
                                                                                    }
                                                                                }
                                                                                else
                                                                                {
                                                                                    blnFlag = true;
                                                                                    goto msg2;
                                                                                }
                                                                            }
                                                                            else
                                                                            {
                                                                                blnFlag = true;
                                                                                formcontrol.Focus();
                                                                                goto msg2;
                                                                            }
                                                                        }
                                                                        catch
                                                                        {
                                                                            blnFlag = true;
                                                                            formcontrol.Focus();
                                                                            goto msg2;
                                                                        }
                                                                    }
                                                                    //For Validating the Date Format
                                                                    if (tags.Substring(0, 1) == "D")
                                                                    {
                                                                        try
                                                                        {
                                                                            if (TabControl.Text.Length == 10)
                                                                            {
                                                                                if (Convert.ToDateTime(TabControl.Text).ToString() == TabControl.Text)
                                                                                {
                                                                                    DateTime dt = Convert.ToDateTime(TabControl.Text);
                                                                                    tmpYearVal = dt.Year;
                                                                                    tmpMonVal = dt.Month;
                                                                                    tmpDayVal = dt.Day;
                                                                                    if ((Convert.ToString(tmpYearVal).Length < 4) || (Convert.ToString(tmpYearVal).Length > 4) || (tmpYearVal <= 0))
                                                                                    {
                                                                                        blnFlag = true;
                                                                                        goto msg2;
                                                                                    }
                                                                                    if ((tmpMonVal <= 0) || (tmpMonVal > 12) || (Convert.ToString(tmpMonVal).Length < 2) || (Convert.ToString(tmpMonVal).Length > 2))
                                                                                    {
                                                                                        blnFlag = true;
                                                                                        goto msg2;
                                                                                    }
                                                                                    if ((tmpDayVal <= 0) || (tmpDayVal > 31) || (Convert.ToString(tmpDayVal).Length < 2) || (Convert.ToString(tmpDayVal).Length > 2))
                                                                                    {
                                                                                        blnFlag = true;
                                                                                        goto msg2;
                                                                                    }
                                                                                    else
                                                                                    {
                                                                                        blnFlag = false;
                                                                                    }
                                                                                }
                                                                            }
                                                                            else
                                                                            {
                                                                                blnFlag = true;
                                                                                TabControl.Focus();
                                                                                goto msg2;
                                                                            }
                                                                        }
                                                                        catch
                                                                        {
                                                                            //MessageBox.Show(ex.Message);
                                                                            blnFlag = true;
                                                                            TabControl.Focus();
                                                                            goto msg2;
                                                                        }

                                                                    }
                                                                msg2:
                                                                    if (blnFlag == true)
                                                                    {
                                                                        MessageBox.Show(tags.Substring(2) + " should not be empty", strCompanyName);
                                                                        vali = false;
                                                                        TabControl.Focus();
                                                                        goto retval;
                                                                    }
                                                                }
                                                            }
                                                        }
                                                    }
                                                }
                                            }
                                        }
                                    }
                                }
                                else if (TabPageCtl is GroupBox)
                                {
                                    var AllTabControls = from Control Tab1control in TabPageCtl.Controls
                                                         orderby Tab1control.TabIndex
                                                         select Tab1control;
                                    foreach (Control TabControl in AllTabControls)
                                    {
                                        if (TabControl is TextBox || TabControl is ComboBox || TabControl is RichTextBox)
                                        {
                                            if ((TabControl.Tag != null) && (!string.IsNullOrEmpty(Convert.ToString(TabControl.Tag))))
                                            {
                                                string tags = TabControl.Tag.ToString();
                                                //For validating the string data
                                                if (tags.Substring(0, 1) == "S")
                                                {
                                                    if ((TabControl.Text != ""))
                                                    {
                                                        blnFlag = false;
                                                    }
                                                    else
                                                    {
                                                        blnFlag = true;
                                                        TabControl.Focus();
                                                        goto msg2;
                                                    }
                                                }
                                                //For validating the Numeric data
                                                if (tags.Substring(0, 1) == "N")
                                                {
                                                    try
                                                    {
                                                        if ((TabControl.Text != ""))
                                                        {
                                                            if ((Convert.ToDouble(TabControl.Text) != 0))
                                                            {
                                                                if (IsNumeric(TabControl.Text))
                                                                {
                                                                    blnFlag = false;
                                                                }
                                                                else
                                                                {
                                                                    blnFlag = true;
                                                                    goto msg2;
                                                                }
                                                            }
                                                            else
                                                            {
                                                                blnFlag = true;
                                                                goto msg2;
                                                            }
                                                        }
                                                        else
                                                        {
                                                            blnFlag = true;
                                                            formcontrol.Focus();
                                                            goto msg2;
                                                        }
                                                    }
                                                    catch
                                                    {
                                                        blnFlag = true;
                                                        formcontrol.Focus();
                                                        goto msg2;
                                                    }
                                                }
                                                //For Validating the Date Format
                                                if (tags.Substring(0, 1) == "D")
                                                {
                                                    try
                                                    {
                                                        if (TabControl.Text.Length == 10)
                                                        {
                                                            if (Convert.ToDateTime(TabControl.Text).ToString() == TabControl.Text)
                                                            {
                                                                DateTime dt = Convert.ToDateTime(TabControl.Text);
                                                                tmpYearVal = dt.Year;
                                                                tmpMonVal = dt.Month;
                                                                tmpDayVal = dt.Day;
                                                                if ((Convert.ToString(tmpYearVal).Length < 4) || (Convert.ToString(tmpYearVal).Length > 4) || (tmpYearVal <= 0))
                                                                {
                                                                    blnFlag = true;
                                                                    goto msg2;
                                                                }
                                                                if ((tmpMonVal <= 0) || (tmpMonVal > 12) || (Convert.ToString(tmpMonVal).Length < 2) || (Convert.ToString(tmpMonVal).Length > 2))
                                                                {
                                                                    blnFlag = true;
                                                                    goto msg2;
                                                                }
                                                                if ((tmpDayVal <= 0) || (tmpDayVal > 31) || (Convert.ToString(tmpDayVal).Length < 2) || (Convert.ToString(tmpDayVal).Length > 2))
                                                                {
                                                                    blnFlag = true;
                                                                    goto msg2;
                                                                }
                                                                else
                                                                {
                                                                    blnFlag = false;
                                                                }
                                                            }
                                                        }
                                                        else
                                                        {
                                                            blnFlag = true;
                                                            TabControl.Focus();
                                                            goto msg2;
                                                        }
                                                    }
                                                    catch
                                                    {
                                                        //MessageBox.Show(ex.Message);
                                                        blnFlag = true;
                                                        TabControl.Focus();
                                                        goto msg2;
                                                    }

                                                }
                                            msg2:
                                                if (blnFlag == true)
                                                {
                                                    MessageBox.Show(tags.Substring(2) + " should not be empty", strCompanyName);
                                                    vali = false;
                                                    TabControl.Focus();
                                                    goto retval;
                                                }
                                            }
                                        }
                                    }
                                }
                                else
                                {
                                    var AllTabControls = from Control Tab1control in TabPageControl.Controls
                                                         orderby Tab1control.TabIndex
                                                         select Tab1control;
                                    foreach (Control TabControl in AllTabControls)
                                    {
                                        if (TabControl is TextBox || TabControl is ComboBox || TabControl is RichTextBox)
                                        {
                                            if ((TabControl.Tag != null) && (!string.IsNullOrEmpty(Convert.ToString(TabControl.Tag))))
                                            {
                                                string tags = TabControl.Tag.ToString();
                                                //For validating the string data
                                                if (tags.Substring(0, 1) == "S")
                                                {
                                                    if ((TabControl.Text != ""))
                                                    {
                                                        blnFlag = false;
                                                    }
                                                    else
                                                    {
                                                        blnFlag = true;
                                                        TabControl.Focus();
                                                        goto msg3;
                                                    }
                                                }
                                                //For validating the Numeric data
                                                if (tags.Substring(0, 1) == "N")
                                                {
                                                    try
                                                    {
                                                        if ((TabControl.Text != ""))
                                                        {
                                                            if ((Convert.ToDouble(TabControl.Text) != 0))
                                                            {
                                                                if (IsNumeric(TabControl.Text))
                                                                {
                                                                    blnFlag = false;
                                                                }
                                                                else
                                                                {
                                                                    blnFlag = true;
                                                                    goto msg3;
                                                                }
                                                            }
                                                            else
                                                            {
                                                                blnFlag = true;
                                                                goto msg3;
                                                            }
                                                        }
                                                        else
                                                        {
                                                            blnFlag = true;
                                                            formcontrol.Focus();
                                                            goto msg3;
                                                        }
                                                    }
                                                    catch
                                                    {
                                                        blnFlag = true;
                                                        formcontrol.Focus();
                                                        goto msg3;
                                                    }
                                                }
                                                //For Validating the Date Format
                                                if (tags.Substring(0, 1) == "D")
                                                {
                                                    try
                                                    {
                                                        if (TabControl.Text.Length == 10)
                                                        {
                                                            if (Convert.ToDateTime(TabControl.Text).ToString() == TabControl.Text)
                                                            {
                                                                DateTime dt = Convert.ToDateTime(TabControl.Text);
                                                                tmpYearVal = dt.Year;
                                                                tmpMonVal = dt.Month;
                                                                tmpDayVal = dt.Day;
                                                                if ((Convert.ToString(tmpYearVal).Length < 4) || (Convert.ToString(tmpYearVal).Length > 4) || (tmpYearVal <= 0))
                                                                {
                                                                    blnFlag = true;
                                                                    goto msg3;
                                                                }
                                                                if ((tmpMonVal <= 0) || (tmpMonVal > 12) || (Convert.ToString(tmpMonVal).Length < 2) || (Convert.ToString(tmpMonVal).Length > 2))
                                                                {
                                                                    blnFlag = true;
                                                                    goto msg3;
                                                                }
                                                                if ((tmpDayVal <= 0) || (tmpDayVal > 31) || (Convert.ToString(tmpDayVal).Length < 2) || (Convert.ToString(tmpDayVal).Length > 2))
                                                                {
                                                                    blnFlag = true;
                                                                    goto msg3;
                                                                }
                                                                else
                                                                {
                                                                    blnFlag = false;
                                                                }
                                                            }
                                                        }
                                                        else
                                                        {
                                                            blnFlag = true;
                                                            TabControl.Focus();
                                                            goto msg3;
                                                        }
                                                    }
                                                    catch
                                                    {
                                                        //MessageBox.Show(ex.Message);
                                                        blnFlag = true;
                                                        TabControl.Focus();
                                                        goto msg3;
                                                    }

                                                }
                                            msg3:
                                                if (blnFlag == true)
                                                {
                                                    MessageBox.Show(tags.Substring(2) + " should not be empty", strCompanyName);
                                                    vali = false;
                                                    TabControl.Focus();
                                                    goto retval;
                                                }
                                            }
                                        }
                                    }
                                }
                            }
                        }
                    }
                }

                else
                {
                    //if (Convert.ToString(formcontrol.GetType().ToString().Substring(0, 3)) != "Erp")
                    if (formcontrol is TextBox || formcontrol is ComboBox || formcontrol is RichTextBox)
                    {
                        if ((formcontrol.Tag != null) && (!string.IsNullOrEmpty(Convert.ToString(formcontrol.Tag))))
                        {
                            string tags = formcontrol.Tag.ToString();
                            //For validating the string data
                            if (tags.Substring(0, 1) == "S")
                            {
                                if ((formcontrol.Text != ""))
                                {
                                    blnFlag = false;
                                }
                                else
                                {
                                    blnFlag = true;
                                    formcontrol.Focus();
                                    goto msg1;
                                }
                            }
                            //For validating the Numeric data
                            if (tags.Substring(0, 1) == "N")
                            {
                                try
                                {
                                    if ((formcontrol.Text != ""))
                                    {
                                        if ((Convert.ToDouble(formcontrol.Text) != 0))
                                        {
                                            if (IsNumeric(formcontrol.Text))
                                            {
                                                blnFlag = false;
                                            }
                                            else
                                            {
                                                blnFlag = true;
                                                goto msg1;
                                            }
                                        }
                                        else
                                        {
                                            blnFlag = true;
                                            goto msg1;
                                        }
                                    }
                                    else
                                    {
                                        blnFlag = true;
                                        formcontrol.Focus();
                                        goto msg1;
                                    }
                                }
                                catch
                                {
                                    blnFlag = true;
                                    formcontrol.Focus();
                                    goto msg1;
                                }
                            }
                            //For Validating the Date Format
                            if (tags.Substring(0, 1) == "D")
                            {
                                try
                                {
                                    if (formcontrol.Text.Length == 10)
                                    {
                                        if (Convert.ToDateTime(formcontrol.Text).ToString() == formcontrol.Text)
                                        {
                                            DateTime dt = Convert.ToDateTime(formcontrol.Text);
                                            tmpYearVal = dt.Year;
                                            tmpMonVal = dt.Month;
                                            tmpDayVal = dt.Day;
                                            if ((Convert.ToString(tmpYearVal).Length < 4) || (Convert.ToString(tmpYearVal).Length > 4) || (tmpYearVal <= 0))
                                            {
                                                blnFlag = true;
                                                goto msg1;
                                            }
                                            if ((tmpMonVal <= 0) || (tmpMonVal > 12) || (Convert.ToString(tmpMonVal).Length < 2) || (Convert.ToString(tmpMonVal).Length > 2))
                                            {
                                                blnFlag = true;
                                                goto msg1;
                                            }
                                            if ((tmpDayVal <= 0) || (tmpDayVal > 31) || (Convert.ToString(tmpDayVal).Length < 2) || (Convert.ToString(tmpDayVal).Length > 2))
                                            {
                                                blnFlag = true;
                                                goto msg1;
                                            }
                                            else
                                            {
                                                blnFlag = false;
                                            }
                                        }
                                    }
                                    else
                                    {
                                        blnFlag = true;
                                        formcontrol.Focus();
                                        goto msg1;
                                    }
                                }
                                catch
                                {
                                    //MessageBox.Show(ex.Message);
                                    blnFlag = true;
                                    formcontrol.Focus();
                                    goto msg1;
                                }

                            }
                        msg1:
                            if (blnFlag == true)
                            {
                                MessageBox.Show(tags.Substring(2) + " should not be empty", strCompanyName);
                                vali = false;
                                formcontrol.Focus();
                                goto retval;
                            }
                        }
                    }
                }
            }
        retval:
            return vali;
        }

        public void SWCntrlsClear(Form myFormCtl)
        {
            foreach (Control co in myFormCtl.Controls)
            {
                if (co is GroupBox)
                {
                    foreach (Control GBco in co.Controls)
                    {
                        //Clearing the textbox
                        if (GBco.GetType().ToString() == "System.Windows.Forms.TextBox")
                        {
                            GBco.Text = "";
                        }
                        if (GBco.GetType().ToString() == "System.Windows.Forms.RichTextBox")
                        {
                            GBco.Text = "";
                        }
                        //Clearing the Combobox
                        if (GBco.GetType().ToString() == "System.Windows.Forms.ComboBox")
                        {
                            GBco.Text = "";
                        }
                        //Clearing the ListBox
                        if (GBco.GetType().ToString() == "System.Windows.Forms.ListBox")
                        {
                            GBco.Text = "";
                        }
                        //Clearing the CheckBox
                        if (GBco.GetType().ToString() == "System.Windows.Forms.CheckBox")
                        {
                            ((CheckBox)GBco).Checked = false;
                        }
                    }
                }
                else if (co is TabControl)
                {
                    foreach (Control TabControl in co.Controls)
                    {
                        if (TabControl is TabPage)
                        {
                            foreach (Control TabPageCtl in TabControl.Controls)
                            {

                                if (TabPageCtl is TabControl)
                                {
                                    foreach (Control TabControl1 in TabPageCtl.Controls)
                                    {
                                        if (TabControl1 is TabPage)
                                        {
                                            foreach (Control TabPageCtl1 in TabControl1.Controls)
                                            {
                                                if (TabPageCtl1 is GroupBox || TabPageCtl1 is Panel)
                                                {
                                                    foreach (Control GBco in TabPageCtl1.Controls)
                                                    {
                                                        //Clearing the textbox
                                                        if (GBco.GetType().ToString() == "System.Windows.Forms.TextBox")
                                                        {
                                                            GBco.Text = "";
                                                        }
                                                        if (GBco.GetType().ToString() == "System.Windows.Forms.RichTextBox")
                                                        {
                                                            GBco.Text = "";
                                                        }
                                                        //Clearing the Combobox
                                                        if (GBco.GetType().ToString() == "System.Windows.Forms.ComboBox")
                                                        {
                                                            GBco.Text = "";
                                                        }
                                                        //Clearing the ListBox
                                                        if (GBco.GetType().ToString() == "System.Windows.Forms.ListBox")
                                                        {
                                                            GBco.Text = "";
                                                        }
                                                        //Clearing the CheckBox
                                                        if (GBco.GetType().ToString() == "System.Windows.Forms.CheckBox")
                                                        {
                                                            ((CheckBox)GBco).Checked = false;
                                                        }
                                                    }
                                                }
                                                else
                                                {
                                                    //Clearing the textbox
                                                    if (TabPageCtl1.GetType().ToString() == "System.Windows.Forms.TextBox")
                                                    {
                                                        TabPageCtl1.Text = "";
                                                    }
                                                    if (TabPageCtl1.GetType().ToString() == "System.Windows.Forms.RichTextBox")
                                                    {
                                                        TabPageCtl1.Text = "";
                                                    }
                                                    //Clearing the Combobox
                                                    if (TabPageCtl1.GetType().ToString() == "System.Windows.Forms.ComboBox")
                                                    {
                                                        TabPageCtl1.Text = "";
                                                    }
                                                    //Clearing the ListBox
                                                    if (TabPageCtl1.GetType().ToString() == "System.Windows.Forms.ListBox")
                                                    {
                                                        TabPageCtl1.Text = "";
                                                    }
                                                    //Clearing the CheckBox
                                                    if (TabPageCtl1.GetType().ToString() == "System.Windows.Forms.CheckBox")
                                                    {
                                                        ((CheckBox)TabPageCtl1).Checked = false;
                                                    }
                                                    if (TabPageCtl1 is GroupBox)
                                                    {
                                                        foreach (Control GBco in co.Controls)
                                                        {
                                                            //Clearing the textbox
                                                            if (GBco.GetType().ToString() == "System.Windows.Forms.TextBox")
                                                            {
                                                                GBco.Text = "";
                                                            }
                                                            if (GBco.GetType().ToString() == "System.Windows.Forms.RichTextBox")
                                                            {
                                                                GBco.Text = "";
                                                            }
                                                            //Clearing the Combobox
                                                            if (GBco.GetType().ToString() == "System.Windows.Forms.ComboBox")
                                                            {
                                                                GBco.Text = "";
                                                            }
                                                            //Clearing the ListBox
                                                            if (GBco.GetType().ToString() == "System.Windows.Forms.ListBox")
                                                            {
                                                                GBco.Text = "";
                                                            }
                                                            //Clearing the CheckBox
                                                            if (GBco.GetType().ToString() == "System.Windows.Forms.CheckBox")
                                                            {
                                                                ((CheckBox)GBco).Checked = false;
                                                            }
                                                        }
                                                    }
                                                }
                                            }
                                        }
                                    }
                                }

                                else if (TabPageCtl is GroupBox || TabPageCtl is Panel)
                                {
                                    foreach (Control GBco in TabPageCtl.Controls)
                                    {
                                        //Clearing the textbox
                                        if (GBco.GetType().ToString() == "System.Windows.Forms.TextBox")
                                        {
                                            GBco.Text = "";
                                        }
                                        if (GBco.GetType().ToString() == "System.Windows.Forms.RichTextBox")
                                        {
                                            GBco.Text = "";
                                        }
                                        //Clearing the Combobox
                                        if (GBco.GetType().ToString() == "System.Windows.Forms.ComboBox")
                                        {
                                            GBco.Text = "";
                                        }
                                        //Clearing the ListBox
                                        if (GBco.GetType().ToString() == "System.Windows.Forms.ListBox")
                                        {
                                            GBco.Text = "";
                                        }
                                        //Clearing the CheckBox
                                        if (GBco.GetType().ToString() == "System.Windows.Forms.CheckBox")
                                        {
                                            ((CheckBox)GBco).Checked = false;
                                        }
                                    }
                                }
                                else
                                {
                                    //Clearing the textbox
                                    if (TabPageCtl.GetType().ToString() == "System.Windows.Forms.TextBox")
                                    {
                                        TabPageCtl.Text = "";
                                    }
                                    if (TabPageCtl.GetType().ToString() == "System.Windows.Forms.RichTextBox")
                                    {
                                        TabPageCtl.Text = "";
                                    }
                                    //Clearing the Combobox
                                    if (TabPageCtl.GetType().ToString() == "System.Windows.Forms.ComboBox")
                                    {
                                        TabPageCtl.Text = "";
                                    }
                                    //Clearing the ListBox
                                    if (TabPageCtl.GetType().ToString() == "System.Windows.Forms.ListBox")
                                    {
                                        TabPageCtl.Text = "";
                                    }
                                    //Clearing the CheckBox
                                    if (TabPageCtl.GetType().ToString() == "System.Windows.Forms.CheckBox")
                                    {
                                        ((CheckBox)TabPageCtl).Checked = false;
                                    }
                                    if (TabPageCtl is GroupBox)
                                    {
                                        foreach (Control GBco in co.Controls)
                                        {
                                            //Clearing the textbox
                                            if (GBco.GetType().ToString() == "System.Windows.Forms.TextBox")
                                            {
                                                GBco.Text = "";
                                            }
                                            if (GBco.GetType().ToString() == "System.Windows.Forms.RichTextBox")
                                            {
                                                GBco.Text = "";
                                            }
                                            //Clearing the Combobox
                                            if (GBco.GetType().ToString() == "System.Windows.Forms.ComboBox")
                                            {
                                                GBco.Text = "";
                                            }
                                            //Clearing the ListBox
                                            if (GBco.GetType().ToString() == "System.Windows.Forms.ListBox")
                                            {
                                                GBco.Text = "";
                                            }
                                            //Clearing the CheckBox
                                            if (GBco.GetType().ToString() == "System.Windows.Forms.CheckBox")
                                            {
                                                ((CheckBox)GBco).Checked = false;
                                            }
                                        }
                                    }
                                }
                            }
                        }
                    }
                }
                else
                {
                    //Clearing the textbox
                    if (co.GetType().ToString() == "System.Windows.Forms.TextBox")
                    {
                        co.Text = "";
                    }
                    if (co.GetType().ToString() == "System.Windows.Forms.RichTextBox")
                    {
                        co.Text = "";
                    }
                    //Clearing the Combobox
                    if (co.GetType().ToString() == "System.Windows.Forms.ComboBox")
                    {
                        co.Text = "";
                    }
                    //Clearing the ListBox
                    if (co.GetType().ToString() == "System.Windows.Forms.ListBox")
                    {
                        co.Text = "";
                    }
                    //Clearing the CheckBox
                    if (co.GetType().ToString() == "System.Windows.Forms.CheckBox")
                    {
                        ((CheckBox)co).Checked = false;
                    }
                }
            }
        }
        public void SWTxtBoxReadonlyTrue(Form Frm)
        {
            foreach (Control ReadOblyFl in Frm.Controls)
            {
                if (ReadOblyFl is GroupBox)
                {
                    foreach (Control GroubCtrl in ReadOblyFl.Controls)
                    {
                        if (GroubCtrl is TextBox)
                            ((TextBox)GroubCtrl).ReadOnly = true;
                    }
                    foreach (Control GroubCtrl in ReadOblyFl.Controls)
                    {
                        if (GroubCtrl is DateTimePicker)
                            ((DateTimePicker)GroubCtrl).Enabled = false;
                    }
                    foreach (Control GroubCtrl in ReadOblyFl.Controls)
                    {
                        if (GroubCtrl is ComboBox)
                            ((ComboBox)GroubCtrl).Enabled = false;
                    }
                    foreach (Control GroubCtrl in ReadOblyFl.Controls)
                    {
                        if (GroubCtrl is CheckBox)
                            ((CheckBox)GroubCtrl).Enabled = false;
                    }
                    foreach (Control GroubCtrl in ReadOblyFl.Controls)
                    {
                        if (GroubCtrl is RadioButton)
                            ((RadioButton)GroubCtrl).Enabled = false;
                    }
                } 
                else if (ReadOblyFl is TabControl)
                {
                    foreach (Control TabPageControl in ReadOblyFl.Controls)
                    {
                        if (TabPageControl is TabPage)
                        {
                            foreach (Control TabPageCtl in TabPageControl.Controls)
                            {
                                if (TabPageCtl is GroupBox)
                                {
                                    foreach (Control GBco in TabPageCtl.Controls)
                                    {
                                        foreach (Control TabControl in GBco.Controls)
                                        {
                                            if (TabControl is TextBox)
                                                ((TextBox)TabControl).ReadOnly = true;
                                        }
                                        foreach (Control TabControl in GBco.Controls)
                                        {
                                            if (TabControl is DateTimePicker)
                                                ((DateTimePicker)TabControl).Enabled = false;
                                        }
                                        foreach (Control TabControl in GBco.Controls)
                                        {
                                            if (TabControl is ComboBox)
                                                ((ComboBox)TabControl).Enabled = false;
                                        }
                                        foreach (Control TabControl in GBco.Controls)
                                        {
                                            if (TabControl is CheckBox)
                                                ((CheckBox)TabControl).Enabled = false;
                                        }
                                        foreach (Control TabControl in GBco.Controls)
                                        {
                                            if (TabControl is RadioButton)
                                                ((RadioButton)TabControl).Enabled = false;
                                        }
                                    }
                                }
                                else
                                {
                                    foreach (Control TabControl in TabPageControl.Controls)
                                    {
                                        if (TabControl is TextBox)
                                            ((TextBox)TabControl).ReadOnly = true;
                                    }
                                    foreach (Control TabControl in TabPageControl.Controls)
                                    {
                                        if (TabControl is DateTimePicker)
                                            ((DateTimePicker)TabControl).Enabled = false;
                                    }
                                    foreach (Control TabControl in TabPageControl.Controls)
                                    {
                                        if (TabControl is ComboBox)
                                            ((ComboBox)TabControl).Enabled = false;
                                    }
                                    foreach (Control TabControl in TabPageControl.Controls)
                                    {
                                        if (TabControl is CheckBox)
                                            ((CheckBox)TabControl).Enabled = false;
                                    }
                                    foreach (Control TabControl in TabPageControl.Controls)
                                    {
                                        if (TabControl is RadioButton)
                                            ((RadioButton)TabControl).Enabled = false;
                                    }
                                }
                            }
                        }
                    }
                }
                else
                {
                    foreach (Control ReadOnlyTr in Frm.Controls)
                    {
                        if (ReadOnlyTr is TextBox)
                            ((TextBox)ReadOnlyTr).ReadOnly = true;
                    }
                    foreach (Control ReadOnlyTr in Frm.Controls)
                    {
                        if (ReadOnlyTr is DateTimePicker)
                            ((DateTimePicker)ReadOnlyTr).Enabled = false;
                    }
                    foreach (Control ReadOnlyTr in Frm.Controls)
                    {
                        if (ReadOnlyTr is ComboBox)
                            ((ComboBox)ReadOnlyTr).Enabled = false;
                    }
                    foreach (Control ReadOnlyTr in Frm.Controls)
                    {
                        if (ReadOnlyTr is CheckBox)
                            ((CheckBox)ReadOnlyTr).Enabled = false;
                    }
                    foreach (Control ReadOnlyTr in Frm.Controls)
                    {
                        if (ReadOnlyTr is RadioButton)
                            ((RadioButton)ReadOnlyTr).Enabled = false;
                    }
                }
            }

        }
        public void SWTxtBoxReadOnlyFalse(Form Frm)
        {
            foreach (Control ReadOblyFl in Frm.Controls)
            {
                if (ReadOblyFl is GroupBox)
                {
                    foreach (Control GroubCtrl in ReadOblyFl.Controls)
                    {
                        if (GroubCtrl is TextBox)
                            ((TextBox)GroubCtrl).ReadOnly = false;
                    }
                    foreach (Control GroubCtrl in ReadOblyFl.Controls)
                    {
                        if (GroubCtrl is DateTimePicker)
                            ((DateTimePicker)GroubCtrl).Enabled = true;
                    }
                    foreach (Control GroubCtrl in ReadOblyFl.Controls)
                    {
                        if (GroubCtrl is ComboBox)
                            ((ComboBox)GroubCtrl).Enabled = true;
                    }
                    foreach (Control GroubCtrl in ReadOblyFl.Controls)
                    {
                        if (GroubCtrl is CheckBox)
                            ((CheckBox)GroubCtrl).Enabled = true;
                    }
                    foreach (Control GroubCtrl in ReadOblyFl.Controls)
                    {
                        if (GroubCtrl is RadioButton)
                            ((RadioButton)GroubCtrl).Enabled = true;
                    }
                }
                else if (ReadOblyFl is TabControl)
                {
                    foreach (Control TabPageControl in ReadOblyFl.Controls)
                    {
                        if (TabPageControl is TabPage)
                        {
                            foreach (Control TabPageCtl in TabPageControl.Controls)
                            {
                                if (TabPageCtl is GroupBox)
                                {
                                    foreach (Control GBco in TabPageCtl.Controls)
                                    {
                                        foreach (Control TabControlF1 in GBco.Controls)
                                        {
                                            if (ReadOblyFl is TextBox)
                                                ((TextBox)ReadOblyFl).ReadOnly = false;
                                        }
                                        foreach (Control TabControlF1 in GBco.Controls)
                                        {
                                            if (ReadOblyFl is DateTimePicker)
                                                ((DateTimePicker)ReadOblyFl).Enabled = true;
                                        }
                                        foreach (Control TabControlF1 in GBco.Controls)
                                        {
                                            if (ReadOblyFl is ComboBox)
                                                ((ComboBox)ReadOblyFl).Enabled = true;
                                        }
                                        foreach (Control TabControlF1 in GBco.Controls)
                                        {
                                            if (ReadOblyFl is CheckBox)
                                                ((CheckBox)ReadOblyFl).Enabled = true;
                                        }
                                        foreach (Control TabControlF1 in GBco.Controls)
                                        {
                                            if (ReadOblyFl is RadioButton)
                                                ((RadioButton)ReadOblyFl).Enabled = true;
                                        }
                                    }
                                }
                                else
                                {
                                    foreach (Control TabControlF1 in TabPageControl.Controls)
                                    {
                                        if (TabControlF1 is TextBox)
                                            ((TextBox)TabControlF1).ReadOnly = false;
                                    }
                                    foreach (Control TabControlF1 in TabPageControl.Controls)
                                    {
                                        if (TabControlF1 is DateTimePicker)
                                            ((DateTimePicker)TabControlF1).Enabled = true;
                                    }
                                    foreach (Control TabControlF1 in TabPageControl.Controls)
                                    {
                                        if (TabControlF1 is ComboBox)
                                            ((ComboBox)TabControlF1).Enabled = true;
                                    }
                                    foreach (Control TabControlF1 in TabPageControl.Controls)
                                    {
                                        if (TabControlF1 is CheckBox)
                                            ((CheckBox)TabControlF1).Enabled = true;
                                    }
                                    foreach (Control TabControlF1 in TabPageControl.Controls)
                                    {
                                        if (TabControlF1 is RadioButton)
                                            ((RadioButton)TabControlF1).Enabled = true;
                                    }
                                }
                            }
                        }
                    }
                }
                else
                {
                    foreach (Control ReadOnlyTr in Frm.Controls)
                    {
                        if (ReadOnlyTr is TextBox)
                            ((TextBox)ReadOnlyTr).ReadOnly = false;
                    }
                    foreach (Control ReadOnlyTr in Frm.Controls)
                    {
                        if (ReadOnlyTr is DateTimePicker)
                            ((DateTimePicker)ReadOnlyTr).Enabled = true;
                    }
                    foreach (Control ReadOnlyTr in Frm.Controls)
                    {
                        if (ReadOnlyTr is ComboBox)
                            ((ComboBox)ReadOnlyTr).Enabled = true;
                    }
                    foreach (Control ReadOnlyTr in Frm.Controls)
                    {
                        if (ReadOnlyTr is CheckBox)
                            ((CheckBox)ReadOnlyTr).Enabled = true;
                    }
                    foreach (Control ReadOnlyTr in Frm.Controls)
                    {
                        if (ReadOnlyTr is RadioButton)
                            ((RadioButton)ReadOnlyTr).Enabled = true;
                    }
                }
            }            
        }
        public void VisibleF1Hlp(Control atxtcntrl, Control alblcntrl, int aPosition)
        {
            if (Convert.ToInt32(aPosition) == 0)
            {
                alblcntrl.Left = atxtcntrl.Left + atxtcntrl.Width + 1;
                alblcntrl.Top = atxtcntrl.Top;
            }
            else
            {
                alblcntrl.Left = atxtcntrl.Left;
                alblcntrl.Top = atxtcntrl.Top - 20;
            }
            alblcntrl.Visible = true;
        }

        public bool SWCallSave(Form MyForm, string action)
        {

            DialogResult result;
            if ((action == "ADD"))
            {
                result = MessageBox.Show("Do you want to Save the details?", SWMsgTitle, MessageBoxButtons.YesNo);
                if (result == DialogResult.Yes)
                {
                    BoolFlag = true;
                    MessageBox.Show("Details are saved");
                }
                else
                {
                    BoolFlag = false;
                }
            }
            //For Udate the Details
            else if ((action == "UPDATE"))
            {
                result = MessageBox.Show("Do you want to Update the details?", SWMsgTitle, MessageBoxButtons.YesNo);
                if (result == DialogResult.Yes)
                {
                    BoolFlag = true;
                    MessageBox.Show("Details are updated");
                }
                else
                {
                    BoolFlag = false;
                }
            }

                //For Delete the details
            else if ((action == "DELETE"))
            {
                result = MessageBox.Show("Do you want to Delete the details?", SWMsgTitle, MessageBoxButtons.YesNo);
                if (result == DialogResult.Yes)
                {
                    BoolFlag = true;
                    MessageBox.Show("Details are deleted");
                }
                else
                {
                    BoolFlag = false;
                }
            }

                //For cancel the details
            else if ((action == "Cancel") || (action == "CANCEL"))
            {
                if (Flag == false)
                {
                    result = MessageBox.Show("Do you want to Cancel the details?", SWMsgTitle, MessageBoxButtons.YesNo);
                    if (result == DialogResult.Yes)
                    {
                        BoolFlag = true;
                    }
                    else
                    {
                        BoolFlag = false;
                    }
                }
                else
                {
                    BoolFlag = true;
                }
                Flag = false;
            }
            //For Exit the form
            else if ((action == "EXIT"))
            {
                result = MessageBox.Show("Do you want to Exit?", SWMsgTitle, MessageBoxButtons.YesNo);
                if (result == DialogResult.Yes)
                {
                    BoolFlag = true;
                }
                else
                {
                    BoolFlag = false;
                }
            }
            return BoolFlag;
        }
        public void SWFormKeyPress(Form MyForm, int intKeyAscii)
        {
            if ((intKeyAscii == 13))
            {
                SendKeys.Send("{Tab}");
            }
            return;
        }
        public void SWTimeNew(int keyascii, System.Windows.Forms.Control cntrls)
        {
            int L = 0;
            L = cntrls.Text.Length;
            string Txt = null;
            string txt1 = null;
            Txt = char.ConvertFromUtf32(keyascii);
            if (L == 0)
            {
                if (Convert.ToInt32(Txt) > 2)
                {
                    cntrls.Text = "0" + Txt.ToString() + ":";
                    keyascii = 0;
                    SendKeys.Send("{End}");
                    return;
                }
                else
                {
                    cntrls.Text = Txt.ToString();
                    keyascii = 0;
                    SendKeys.Send("{End}");
                    return;
                }
            }
            if (L == 1)
            {
                if (IsNumeric(Txt.ToString()) == false)
                {
                    cntrls.Text = "0" + cntrls.Text + ":";
                    keyascii = 0;
                    SendKeys.Send("{End}");
                    return;
                }
                if (Convert.ToInt32(cntrls.Text) >= 2)
                {
                    if (Convert.ToInt32(Txt) == 0 | Convert.ToInt32(Txt) == 1 | Convert.ToInt32(Txt) == 2 | Convert.ToInt32(Txt) == 3)
                    {
                        cntrls.Text = cntrls.Text + Txt.ToString() + ":";
                        keyascii = 0;
                        SendKeys.Send("{End}");
                        return;
                    }
                    else if (Convert.ToInt32(Txt) == 4)
                    {
                        cntrls.Text = "0";
                        cntrls.Text = cntrls.Text + "0" + ":";
                        keyascii = 0;
                        SendKeys.Send("{End}");
                        return;
                    }
                    else
                    {
                        //cntrls.Text = "0" + cntrls.Text + ":";
                        keyascii = 0;
                        SendKeys.Send("{End}");
                        return;
                    }
                }
                else
                {
                    cntrls.Text = cntrls.Text + Txt.ToString() + ":";
                    keyascii = 0;
                    SendKeys.Send("{End}");
                    return;
                }
            }
            if (L == 3)
            {
                if (Convert.ToInt32(Txt) >= 0 & Convert.ToInt32(Txt) <= 5)
                {
                    cntrls.Text = cntrls.Text + Txt.ToString();
                    keyascii = 0;
                    SendKeys.Send("{End}");
                    return;
                }
                else if (Convert.ToInt32(Txt) >= 6)
                {
                    int a = Convert.ToInt16(cntrls.Text.Substring(0, 2));
                    int b = 1;
                    int c = a + b;
                    if (c == 24)
                    {
                        c = 0;
                        cntrls.Text = "0" + c.ToString() + ":" + "0" + ":" + "0";
                    }
                    else if (c < 10)
                    {
                        cntrls.Text = "0" + c.ToString() + ":" + "0" + ":" + "0";
                    }
                    else
                    {
                        cntrls.Text = c.ToString() + ":" + "0";
                    }
                    keyascii = 0;
                    SendKeys.Send("{End}");
                    return;
                }
                else
                {
                    cntrls.Text = cntrls.Text + "0" + Txt.ToString();
                    keyascii = 0;
                    SendKeys.Send("{End}");
                    return;
                }
            }
            if (L == 4)
            {
                if (IsNumeric(Txt.ToString()) == false)
                {
                    string t1 = null;
                    string t2 = null;
                    t1 = cntrls.Text.Substring(0, 3);
                    t2 = cntrls.Text.Substring(3);
                    cntrls.Text = t1 + "0" + t2;
                    keyascii = 0;
                    SendKeys.Send("{End}");
                    return;
                }
                if (Convert.ToInt32(cntrls.Text.Substring(3)) == 1)
                {
                    txt1 = cntrls.Text.Substring(3);
                    if (Convert.ToInt32(Txt) >= 0 & Convert.ToInt32(Txt) <= 2)
                    {
                        cntrls.Text = cntrls.Text + Txt.ToString();
                        keyascii = 0;
                        SendKeys.Send("{End}");
                        return;
                    }
                    else
                    {
                        string t1 = null;
                        string t2 = null;
                        t1 = cntrls.Text.Substring(0, 3);
                        t2 = cntrls.Text.Substring(3);
                        cntrls.Text = t1 + t2 + Txt.ToString()+ ":";
                        keyascii = 0;
                        SendKeys.Send("{End}");
                        return;
                    }
                }
                else
                {
                    cntrls.Text = cntrls.Text + Txt.ToString()+":";
                    keyascii = 0;
                    SendKeys.Send("{End}");
                    return;
                }
            }
            if (L == 6)
            {
                if (Convert.ToInt32(Txt) >= 0 & Convert.ToInt32(Txt) <= 5)
                {
                    string t1 = null;
                    string t2 = null;
                    t1 = cntrls.Text.Substring(0, 3);
                    t2 = cntrls.Text.Substring(3);
                    cntrls.Text = t1 + t2 + Txt.ToString(); 
                    keyascii = 0;
                    SendKeys.Send("{End}");
                    return;
                }
                else if (Convert.ToInt32(Txt) >= 6)
                {
                    int a = Convert.ToInt16(cntrls.Text.Substring(0, 2));
                    int b = 1;
                    int c = a + b;
                    if (c == 24)
                    {
                        c = 0;
                        cntrls.Text = "0" + c.ToString() + ":" + "0" + ":" + "0";
                    }
                    else if (c < 10)
                    {
                        cntrls.Text = "0" + c.ToString() + ":" + "0" + ":" + "0";
                    }
                    else
                    {
                        cntrls.Text = c.ToString() + ":" + "0";
                    }
                    keyascii = 0;
                    SendKeys.Send("{End}");
                    return;
                }
                else
                {
                    cntrls.Text = cntrls.Text + "0" + Txt.ToString();
                    keyascii = 0;
                    SendKeys.Send("{End}");
                    return;
                }
            }
            if (L == 7)
            {
                if (IsNumeric(Txt.ToString()) == false)
                {
                    string t1 = null;
                    string t2 = null;
                    string t3 = null;
                    t1 = cntrls.Text.Substring(0, 3);
                    t2 = cntrls.Text.Substring(3);
                    t3 = cntrls.Text.Substring(6);
                    cntrls.Text = t1 + "0" + t2 +"0"+ t3;
                    keyascii = 0;
                    SendKeys.Send("{End}");
                    return;
                }
                if (Convert.ToInt32(cntrls.Text.Substring(6)) == 1)
                {
                    txt1 = cntrls.Text.Substring(6);
                    if (Convert.ToInt32(Txt) >= 0 & Convert.ToInt32(Txt) <= 2)
                    {
                        cntrls.Text = cntrls.Text + Txt.ToString();
                        keyascii = 0;
                        SendKeys.Send("{End}");
                        return;
                    }
                    else
                    {
                        string t1 = null;
                        string t2 = null;
                        string t3 = null;
                        t1 = cntrls.Text.Substring(0, 3);
                        t2 = cntrls.Text.Substring(3);
                        t3 = cntrls.Text.Substring(6);
                        cntrls.Text = t1 + t2 + t3+ Txt.ToString();
                        keyascii = 0;
                        SendKeys.Send("{End}");
                        return;
                    }
                }
                else
                {
                    cntrls.Text = cntrls.Text + Txt.ToString();
                    keyascii = 0;
                    SendKeys.Send("{End}");
                    return;
                }
            }
        }

        public void SWTime(int keyascii, System.Windows.Forms.Control cntrls)
        {
            int L = 0;
            L = cntrls.Text.Length;
            string Txt = null;
            string txt1 = null;
            Txt = char.ConvertFromUtf32(keyascii);
            if (L == 0)
            {
                if (Convert.ToInt32(Txt) > 2)
                {
                    cntrls.Text = "0" + Txt.ToString() + ":";
                    keyascii = 0;
                    SendKeys.Send("{End}");
                    return;
                }
                else
                {
                    cntrls.Text = Txt.ToString();
                    keyascii = 0;
                    SendKeys.Send("{End}");
                    return;
                }
            }
            if (L == 1)
            {
                if (IsNumeric(Txt.ToString()) == false)
                {
                    cntrls.Text = "0" + cntrls.Text + ":";
                    keyascii = 0;
                    SendKeys.Send("{End}");
                    return;
                }
                if (Convert.ToInt32(cntrls.Text) >= 2)
                {
                    if (Convert.ToInt32(Txt) == 0 | Convert.ToInt32(Txt) == 1 | Convert.ToInt32(Txt) == 2 | Convert.ToInt32(Txt) == 3)
                    {
                        cntrls.Text = cntrls.Text + Txt.ToString() + ":";
                        keyascii = 0;
                        SendKeys.Send("{End}");
                        return;
                    }
                    else if (Convert.ToInt32(Txt) == 4)
                    {
                        cntrls.Text = "0";
                        cntrls.Text = cntrls.Text + "0" + ":";
                        keyascii = 0;
                        SendKeys.Send("{End}");
                        return;
                    }
                    else
                    {
                        //cntrls.Text = "0" + cntrls.Text + ":";
                        keyascii = 0;
                        SendKeys.Send("{End}");
                        return;
                    }
                }
                else
                {
                    cntrls.Text = cntrls.Text + Txt.ToString() + ":";
                    keyascii = 0;
                    SendKeys.Send("{End}");
                    return;
                }
            }
            if (L == 3)
            {
                if (Convert.ToInt32(Txt) >= 0 & Convert.ToInt32(Txt) <= 5)
                {
                    cntrls.Text = cntrls.Text + Txt.ToString();
                    keyascii = 0;
                    SendKeys.Send("{End}");
                    return;
                }
                else if (Convert.ToInt32(Txt) >= 6)
                {
                    int a = Convert.ToInt16(cntrls.Text.Substring(0, 2));
                    int b = 1;
                    int c = a + b;
                    if (c == 24)
                    {
                        c = 0;
                        cntrls.Text = "0" + c.ToString() + ":" + "0";
                    }
                    else if (c < 10)
                    {
                        cntrls.Text = "0" + c.ToString() + ":" + "0";
                    }
                    else
                    {
                        cntrls.Text = c.ToString() + ":" + "0";
                    }
                    keyascii = 0;
                    SendKeys.Send("{End}");
                    return;
                }
                else
                {
                    cntrls.Text = cntrls.Text + "0" + Txt.ToString();
                    keyascii = 0;
                    SendKeys.Send("{End}");
                    return;
                }
            }
            if (L == 4)
            {
                if (IsNumeric(Txt.ToString()) == false)
                {
                    string t1 = null;
                    string t2 = null;
                    t1 = cntrls.Text.Substring(0, 3);
                    t2 = cntrls.Text.Substring(3);
                    cntrls.Text = t1 + "0" + t2;
                    keyascii = 0;
                    SendKeys.Send("{End}");
                    return;
                }
                if (Convert.ToInt32(cntrls.Text.Substring(3)) == 1)
                {
                    txt1 = cntrls.Text.Substring(3);
                    if (Convert.ToInt32(Txt) >= 0 & Convert.ToInt32(Txt) <= 2)
                    {
                        cntrls.Text = cntrls.Text + Txt.ToString();
                        keyascii = 0;
                        SendKeys.Send("{End}");
                        return;
                    }
                    else
                    {
                        string t1 = null;
                        string t2 = null;
                        t1 = cntrls.Text.Substring(0, 3);
                        t2 = cntrls.Text.Substring(3);
                        cntrls.Text = t1 + t2 + Txt.ToString();
                        keyascii = 0;
                        SendKeys.Send("{End}");
                        return;
                    }
                }
                else
                {
                    cntrls.Text = cntrls.Text + Txt.ToString();
                    keyascii = 0;
                    SendKeys.Send("{End}");
                    return;
                }
            }
        }

        public void SWComSearch(string astrQry, string astrTmpfld, string astrSf1, string astrSf2, Form aFrmname, string astrtmpsub, string astrLstH1, string astrLstH2, string astrTmpOrder, string astrSf3, string astrLstH3, string astrSf4, string astrLstH4, string astrSf5, string astrLstH5, string astrSf6, string astrLstH6, string astrSf7, string astrLstH7, string aSortFld, int aFldSize, string aSortFld1)
        {
            MdlAuto.strselectQuery = astrQry;
            MdlAuto.Tmpfield = astrTmpfld;
            MdlAuto.Sfield1 = astrSf1;
            MdlAuto.Sfield2 = astrSf2;
            MdlAuto.Sfield3 = astrSf3;
            MdlAuto.Sfield4 = astrSf4;
            MdlAuto.Sfield5 = astrSf5;
            MdlAuto.Sfield6 = astrSf6;
            MdlAuto.Sfield7 = astrSf7;
            MdlAuto.tmpSub = astrtmpsub;
            MdlAuto.TmpLvwH1 = astrLstH1;
            MdlAuto.TmpLvwH2 = astrLstH2;
            MdlAuto.TmpLvwH3 = astrLstH3;
            MdlAuto.TmpLvwH4 = astrLstH4;
            MdlAuto.TmpLvwH5 = astrLstH5;
            MdlAuto.TmpLvwH6 = astrLstH6;
            MdlAuto.TmpLvwH7 = astrLstH7;
            MdlAuto.TmpSortFld = aSortFld;
            MdlAuto.TmpSortFld1 = aSortFld1;
            MdlAuto.TmpFldSize = aFldSize.ToString();
            MdlAuto.TmpOrder = astrTmpOrder;
            MdlAuto.FrmName = aFrmname;
            //frmview.Show();

        }
        public void SWComSearch1(string astrQry, string astrTmpfld, string astrSf1, string astrSf2, Form aFrmname, string astrtmpsub, string astrLstH1, string astrLstH2, string astrTmpOrder, string astrSf3, string astrLstH3, string astrSf4, string astrLstH4, string astrSf5, string astrLstH5, string astrSf6, string astrLstH6, string astrSf7, string astrLstH7,string astrSf8,string astrLstH8, string aSortFld, int aFldSize, string aSortFld1)
        {
            MdlAuto.strselectQuery = astrQry;
            MdlAuto.Tmpfield = astrTmpfld;
            MdlAuto.Sfield1 = astrSf1;
            MdlAuto.Sfield2 = astrSf2;
            MdlAuto.Sfield3 = astrSf3;
            MdlAuto.Sfield4 = astrSf4;
            MdlAuto.Sfield5 = astrSf5;
            MdlAuto.Sfield6 = astrSf6;
            MdlAuto.Sfield7 = astrSf7;
            MdlAuto.Sfield8 = astrSf8;
            MdlAuto.tmpSub = astrtmpsub;
            MdlAuto.TmpLvwH1 = astrLstH1;
            MdlAuto.TmpLvwH2 = astrLstH2;
            MdlAuto.TmpLvwH3 = astrLstH3;
            MdlAuto.TmpLvwH4 = astrLstH4;
            MdlAuto.TmpLvwH5 = astrLstH5;
            MdlAuto.TmpLvwH6 = astrLstH6;
            MdlAuto.TmpLvwH7 = astrLstH7;
            MdlAuto.TmpLvwH8 = astrLstH8;
            MdlAuto.TmpSortFld = aSortFld;
            MdlAuto.TmpSortFld1 = aSortFld1;
            MdlAuto.TmpFldSize = aFldSize.ToString();
            MdlAuto.TmpOrder = astrTmpOrder;
            MdlAuto.FrmName = aFrmname;
            //frmview.Show();

        }

        public void SWGridColor(DataGridView GV)
        {
            // Color a = ColorTranslator.FromHtml("#D7E6F7");
           // Color a = ColorTranslator.FromHtml("#7E7C7D");
            Color a = ColorTranslator.FromHtml("#C9DAEC");
            Color b = ColorTranslator.FromHtml("#233E6D");
            GV.ColumnHeadersDefaultCellStyle.BackColor = a;
            GV.ColumnHeadersDefaultCellStyle.ForeColor = b;
            GV.RowHeadersDefaultCellStyle.BackColor = a;
            GV.RowHeadersDefaultCellStyle.ForeColor = b;
            GV.DefaultCellStyle.SelectionBackColor = a;
            GV.DefaultCellStyle.SelectionForeColor = b;

            GV.EnableHeadersVisualStyles = false;
            GV.BackgroundColor = Color.Snow;
            GV.TopLeftHeaderCell.Value = "SI No";

            GV.DefaultCellStyle.Font = new Font("Calibri", 11.25F, FontStyle.Regular, GraphicsUnit.Point);
            GV.ColumnHeadersDefaultCellStyle.Font = new Font("Calibri", 11.25F, FontStyle.Bold, GraphicsUnit.Point);
            GV.RowHeadersDefaultCellStyle.Font = new Font("Calibri", 11.25F, FontStyle.Bold, GraphicsUnit.Point);

        }
        public void SWGridStyle(DataGridView GV)
        {
            Color a = ColorTranslator.FromHtml("#D7E6F7");
            GV.ColumnHeadersDefaultCellStyle.BackColor = a;
            GV.ColumnHeadersDefaultCellStyle.ForeColor = Color.DarkBlue;
            GV.RowHeadersDefaultCellStyle.BackColor = a;
            GV.RowHeadersDefaultCellStyle.ForeColor = Color.DarkBlue;
            GV.EnableHeadersVisualStyles = false;
            GV.BackgroundColor = Color.Snow;
            GV.TopLeftHeaderCell.Value = "SI No";

            GV.DefaultCellStyle.Font = new Font("Calibri", 11.25F, FontStyle.Regular, GraphicsUnit.Point);
            GV.ColumnHeadersDefaultCellStyle.Font = new Font("Calibri", 11.25F, FontStyle.Bold, GraphicsUnit.Point);
            GV.RowHeadersDefaultCellStyle.Font = new Font("Calibri", 11.25F, FontStyle.Bold, GraphicsUnit.Point);

        }
        public void SWFormColor(Form FrmName)
        {
            Color a = ColorTranslator.FromHtml("#E4EEFA");
            FrmName.BackColor = a;
            SWLabelColor(FrmName);
        }
        public void SWLabelColor(Form FrmName)
        {
            foreach (Control TxtVisibleFl in FrmName.Controls)
            {
                if (TxtVisibleFl is Label)
                {
                    TxtVisibleFl.BackColor = Color.White;
                }
                if (TxtVisibleFl is TabControl)
                {
                    foreach (Control TabControls in TxtVisibleFl.Controls)
                    {
                        if (TabControls is TabPage)
                        {
                            Color a = ColorTranslator.FromHtml("#E4EEFA");
                            TabControls.BackColor = a;
                        }
                    }
                }
            }
        }
        public bool ChkRepeatData(string strTblName, string strFieldName, string strData)
        {
            bool _retChk = false;
            SWOTCommon SW = new SWOTCommon();
            SqlConnection vmCon = SW.SwotConnection();
            string _sql = "select count(*) Counts from " + strTblName + " where " + strFieldName + "='" + strData + "'";
            SqlCommand vmcmd = new SqlCommand(_sql, vmCon);
            vmCon.Open();
            int _Counts = Convert.ToInt32(vmcmd.ExecuteScalar());
            if (_Counts > 0)
            {
                _retChk = false;
                MessageBox.Show(strData + " is already Exist", SWMsgTitle);
            }
            else
            {
                _retChk = true;
            }
            vmCon.Close();
            return _retChk;
        }
        public bool ChkRepeatDataTwo(string strTblName, string strFieldName, string strData, string strFieldName1, string strData1)
        {
            bool _retChk = false;
            SWOTCommon SW = new SWOTCommon();
            SqlConnection vmCon = SW.SwotConnection();
            string _sql = "select count(*) Counts from " + strTblName + " where " + strFieldName + "='" + strData + "' and " + strFieldName1 + "='" + strData1 + "'";
            SqlCommand vmcmd = new SqlCommand(_sql, vmCon);
            vmCon.Open();
            int _Counts = Convert.ToInt32(vmcmd.ExecuteScalar());
            if (_Counts > 0)
            {
                _retChk = false;
                MessageBox.Show(strData + " is already Exist", SWMsgTitle);
            }
            else
            {
                _retChk = true;
            }
            vmCon.Close();
            return _retChk;
        }
        public bool ChkRepeatDataTwoNew(string strTblName, string strFieldName, string strData, string strFieldName1, string strData1)
        {
            bool _retChk = false;
            SWOTCommon SW = new SWOTCommon();
            SqlConnection vmCon = SW.SwotConnection();
            string _sql = "select count(*) Counts from " + strTblName + " where " + strFieldName + "='" + strData + "' and " + strFieldName1 + "='" + strData1 + "'";
            SqlCommand vmcmd = new SqlCommand(_sql, vmCon);
            vmCon.Open();
            int _Counts = Convert.ToInt32(vmcmd.ExecuteScalar());
            if (_Counts > 0)
            {
                _retChk = false;
            }
            else
            {
                _retChk = true;
            }
            vmCon.Close();
            return _retChk;
        }

        public bool ChkRepeatDataThree(string strTblName, string strFieldName, string strData, string strFieldName1, string strData1, string strFieldName2, string strData2)
        {
            bool _retChk = false;
            SWOTCommon SW = new SWOTCommon();
            SqlConnection vmCon = SW.SwotConnection();
            string _sql = "select count(*) Counts from " + strTblName + " where " + strFieldName + "='" + strData + "' and " + strFieldName1 + "='" + strData1 + "' and " + strFieldName2 + "='" + strData2 + "'";
            SqlCommand vmcmd = new SqlCommand(_sql, vmCon);
            vmCon.Open();
            int _Counts = Convert.ToInt32(vmcmd.ExecuteScalar());
            if (_Counts > 0)
            {
                _retChk = false;
            }
            else
            {
                _retChk = true;
            }
            vmCon.Close();
            return _retChk;
        }

        public int SWGetMaxCode(string strTableName, string strFieldName, string strCondName, string strCondField, string strCondName1, string strCondField1)
        {
            string sql;
            SqlDataReader dr;
            SqlCommand cmd;
            SqlConnection con;
            con = SwotConnection();
            con.Open();

            if (strCondField == "")
            {
                sql = "SELECT MAX(" + strFieldName + ") as IncNo FROM " + strTableName;
            }
            else if (strCondField != "" & strCondField1 == "")
            {
                sql = "SELECT MAX(" + strFieldName + ") as IncNo FROM " + strTableName + " where " + strCondField + " ='" + strCondName1 + "'";
            }
            else
            {
                sql = "SELECT MAX(" + strFieldName + ") as IncNo FROM " + strTableName + " where " + strCondField + " ='" + strCondName1 + "' and " + strCondName + " ='" + strCondField1 + "'";
            }
            cmd = new SqlCommand(sql, con);
            dr = cmd.ExecuteReader();
            while (dr.Read())
            {
                if (dr["IncNo"] == DBNull.Value)
                {
                    count = 1;
                }
                else
                {
                    count = Convert.ToInt32(dr["IncNo"].ToString());
                    count += 1;
                }
            }
            dr.Close();
            con.Close();
            return count;
        }

        public int SWGetMaxCode1(string strTableName, string strFieldName, string strCondName, string strCondField, string strCondName1, string strCondField1)
        {
            string sql;
            SqlDataReader dr;
            SqlCommand cmd;
            SqlConnection con;
            con = SwotConnection();
            con.Open();

            if (strCondField == "")
            {
                sql = "SELECT MAX(" + strFieldName + ") as IncNo FROM " + strTableName;
            }
            else if (strCondField != "" & strCondField1 == "")
            {
                sql = "SELECT MAX(" + strFieldName + ") as IncNo FROM " + strTableName + " where " + strCondName + " ='" + strCondField + "'";
            }
            else
            {
                sql = "SELECT MAX(" + strFieldName + ") as IncNo FROM " + strTableName + " where " + strCondName + " ='" + strCondField + "' and " + strCondName1 + " ='" + strCondField1 + "'";
            }
            cmd = new SqlCommand(sql, con);
            dr = cmd.ExecuteReader();
            while (dr.Read())
            {
                if (dr["IncNo"] == DBNull.Value)
                {
                    count = 1;
                }
                else
                {
                    count = Convert.ToInt32(dr["IncNo"].ToString());
                    count += 1;
                }
            }
            dr.Close();
            con.Close();
            return count;
        }

        public int SWGetMaxCodeThree(string strTableName, string strFieldName, string strCondName, string strCondField, string strCondName1, string strCondField1, string strCondName2, string strCondField2)
        {
            string sql;
            SqlDataReader dr;
            SqlCommand cmd;
            SqlConnection con;
            con = SwotConnection();
            con.Open();
            sql = "SELECT MAX(" + strFieldName + ") as IncNo FROM " + strTableName + " where " + strCondName + " ='" + strCondField + "' and " + strCondName1 + " ='" + strCondField1 + "'and " + strCondName2 + " ='" + strCondField2 + "'";
            cmd = new SqlCommand(sql, con);
            dr = cmd.ExecuteReader();
            while (dr.Read())
            {
                if (dr["IncNo"] == DBNull.Value)
                {
                    count = 1;
                }
                else
                {
                    count = Convert.ToInt32(dr["IncNo"].ToString());
                    count += 1;
                }
            }
            dr.Close();
            con.Close();
            return count;
        }

        public int SWGetMaxCodeFour(string strTableName, string strFieldName, string strCondName, string strCondField, string strCondName1, string strCondField1, string strCondName2, string strCondField2, string strCondName3, string strCondField3)
        {
            string sql;
            SqlDataReader dr;
            SqlCommand cmd;
            SqlConnection con;
            con = SwotConnection();
            con.Open();
            sql = "SELECT MAX(" + strFieldName + ") as IncNo FROM " + strTableName + " where " + strCondName + " ='" + strCondField + "' and " + strCondName1 + " ='" + strCondField1 + "'and " + strCondName2 + " ='" + strCondField2 + "' and " + strCondName3 + " ='" + strCondField3 + "' "; 
            cmd = new SqlCommand(sql, con);
            dr = cmd.ExecuteReader();
            while (dr.Read())
            {
                if (dr["IncNo"] == DBNull.Value)
                {
                    count = 1;
                }
                else
                {
                    count = Convert.ToInt32(dr["IncNo"].ToString());
                    count += 1;
                }
            }
            dr.Close();
            con.Close();
            return count;
        }



        public int SWGetMaxValue(string strTableName, string strFieldName, string strCondName, string strCondField, string strCondName1, string strCondField1)
        {
            string sql;
            SqlDataReader dr;
            SqlCommand cmd;
            SqlConnection con;
            con = SwotConnection();
            con.Open();

            if (strCondField == "")
            {
                sql = "SELECT MAX(" + strFieldName + ") as IncNo FROM " + strTableName;
            }
            else if (strCondField != "" & strCondField1 == "")
            {
                sql = "SELECT MAX(" + strFieldName + ") as IncNo FROM " + strTableName + " where " + strCondField + " ='" + strCondName + "'";
            }
            else
            {
                sql = "SELECT MAX(" + strFieldName + ") as IncNo FROM " + strTableName + " where " + strCondField + " ='" + strCondName1 + "' and " + strCondName + " ='" + strCondField1 + "'";
            }
            cmd = new SqlCommand(sql, con);
            dr = cmd.ExecuteReader();
            while (dr.Read())
            {
                if (dr["IncNo"] == DBNull.Value)
                {
                    count = 0;
                }
                else
                {
                    count = Convert.ToInt32(dr["IncNo"].ToString());
                }
            }
            dr.Close();
            con.Close();
            return count;
        }

        public String SWGetMaxDate(string strTableName, string strFieldName, string strCondName, string strCondField, string strCondName1, string strCondField1)
        {
            string sql;
            SqlDataReader dr;
            SqlCommand cmd;
            SqlConnection con;
            con = SwotConnection();
            con.Open();

            String Date = "";
            if (strCondField == "")
            {
                sql = "SELECT MAX(" + strFieldName + ") as IncNo FROM " + strTableName;
            }
            else if (strCondField != "" & strCondField1 == "")
            {
                sql = "SELECT MAX(" + strFieldName + ") as IncNo FROM " + strTableName + " where " + strCondName + " ='" + strCondField + "'";
            }
            else
            {
                sql = "SELECT MAX(" + strFieldName + ") as IncNo FROM " + strTableName + " where " + strCondName + " ='" + strCondField + "' and " + strCondName1 + " ='" + strCondField1 + "'";
            }
            cmd = new SqlCommand(sql, con);
            dr = cmd.ExecuteReader();
            while (dr.Read())
            {
                if (dr["IncNo"] == DBNull.Value)
                {
                    Date = "";
                }
                else
                {
                    Date = Convert.ToString(dr["IncNo"].ToString());
                }
            }
            dr.Close();
            con.Close();
            return Date;
        }

        public DateTime SWDateNow()
        {
            SWSqlConnection = null;
            SWSqlConnection = SwotConnection();
            SWSqlConnection.Open();
            DateTime dt;
            SqlCommand cmd = new SqlCommand("select GETDATE()", SWSqlConnection);
            dt = Convert.ToDateTime(cmd.ExecuteScalar());
            SWSqlConnection.Close();
            return dt;
        }

        public string STGenAccYear()
        {
            return MdlAuto.StrAccYear;
        }

        public bool SWGridCheckReaptedTwo(DataGridView Grd, string strdata, string strdata1, int intcolumn0, int intcolumn1)
        {
            bool retchk = true;
            int i = 0;
            int j = 0;
            j = Grd.RowCount;

            if (j > 1)
            {
                for (i = 0; i <= j - 1; i++)
                {
                    if (strdata == Convert.ToString(Grd.Rows[i].Cells[intcolumn0].Value))
                    {
                        if (strdata1 == Convert.ToString(Grd.Rows[i].Cells[intcolumn1].Value))
                        {
                            retchk = false;
                            break;
                        }
                    }
                }
            }
            return retchk;
        }

        public double STRndFormatNo(double myNum, double numOfDec)
        {
            int j = 1;
            for (int i = 1; i <= numOfDec; i++)
                j = j * 10;

            double myformat = (Math.Round(myNum * j) / j);
            return myformat;
        }

        public void STRowDelete(System.Windows.Forms.DataGridView GV)
        {
            if (!GV.CurrentRow.IsNewRow)
            {
                if (MessageBox.Show("Do you want to Delete the Row?", strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    GV.Rows.Remove(GV.CurrentRow);
                }
                else
                {
                    return;
                }
            }
        }

        public void STRowDeleteNew(System.Windows.Forms.DataGridView GV)
        {
            if (!GV.CurrentRow.IsNewRow)
            {
                GV.Rows.Remove(GV.CurrentRow);
            }
        }


        public bool VMAmtFldChk(int antikeyascii, string str)
        {
            bool functionReturnValue = false;
            try
            {
                bool res = false;
                if (antikeyascii >= 48 & antikeyascii <= 57 | antikeyascii == 46 | antikeyascii == 8 | antikeyascii == 13)
                {

                }
                else
                {
                    res = true;
                }
                return res;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
            return functionReturnValue;
        }
       
        
        public void Readinifile()    
        
        
        {
           // FileInfo config_file = new FileInfo(String.Format("{0}\\ConnInfo.ini", Path.GetDirectoryName(Application.ExecutablePath)));
       
            FileInfo config_file = new FileInfo(String.Format("{0}\\ConnInfo.ini", Path.GetDirectoryName(Application.StartupPath).Replace("bin", "")));
            if (config_file.Exists)
            {
                //File.SetAttributes(config_file.FullName, File.GetAttributes(config_file.FullName) |
                //          (FileAttributes.System | FileAttributes.Directory));

              

                using (StreamReader stream_reader = new StreamReader(config_file.FullName))
                {
                    string section = "[]";
                    string line;
                    while ((line = stream_reader.ReadLine()) != null)
                    {
                        if (line.StartsWith("[") && line.EndsWith("]") && line != section)
                        {
                           // section = BR.DecryptData("SWOTMAYA", line.ToUpper());
                           section = line.ToUpper();
                        }
                        if (section == "[SERVER INFO]")
                        {
                            if (line.ToUpper().StartsWith("SERVER NAME=") && line.Length > 12)
                            {
                                   ini_SERVERNAME = BR.DecryptData("SWOTMAYA", line.Substring(12));
                                  // ini_SERVERNAME = line.Substring(12);
                            }
                            else if (line.ToUpper().StartsWith("DATABASE NAME=") && line.Length > 14)
                            {
                                    ini_DATABASENAME = BR.DecryptData("SWOTMAYA", line.Substring(14));
                                   //ini_DATABASENAME = line.Substring(14);
                            }
                            

                        }
                        else if (section == "[LOGIN INFO]")
                        {
                            if (line.ToUpper().StartsWith("USER ID=") && line.Length > 8)
                            {
                                 ini_USERID = BR.DecryptData("SWOTMAYA", line.Substring(8));
                                 // ini_USERID = line.Substring(8);
                            }
                            else if (line.ToUpper().StartsWith("PASSWORD=") && line.Length > 9)
                            {
                                   ini_PASSWORD = BR.DecryptData("SWOTMAYA", line.Substring(9));
                                  // ini_PASSWORD = line.Substring(9);
                            }
                        }
                        else if (section == "[ADDRESS INFO]")
                        {
                            if (line.ToUpper().StartsWith("COMPANY=") && line.Length > 8)
                            {
                               //  strCompanyName = BR.DecryptData("SWOTMAYA", line.Substring(8));
                                strCompanyName =  line.Substring(8);
                               MdlAuto.CompanyName = strCompanyName;
                               
                            }
                            else if (line.ToUpper().StartsWith("UNAPPROVEDVENDOR=") && line.Length > 17)
                            {
                                MdlAuto.UNAPPROVEDVENDOR = line.Substring(17);
                            }
                            else if (line.ToUpper().StartsWith("IMAGEPATH=") && line.Length > 10)
                            {
                                MdlAuto.IMAGEPATH = line.Substring(10);
                            }
                            else if (line.ToUpper().StartsWith("ADDRESS1=") && line.Length > 9)
                            {
                                ini_address1 = line.Substring(9);
                            }
                            else if (line.ToUpper().StartsWith("ADDRESS2=") && line.Length > 9)
                            {
                                ini_address2 = line.Substring(9);
                            }
                            else if (line.ToUpper().StartsWith("LATEMINUTE=") && line.Length > 6)
                            {
                                if (Convert.ToString(line.Substring(11)) != "")
                                {
                                    MdlAuto.Lateminute = Convert.ToInt16(line.Substring(11));
                                }
                            }
                            if (line.ToUpper().StartsWith("FINALINSPRPT=") && line.Length > 8)
                            {
                                FINALINSPRPT = line.Substring(8);
                            }
                            if (line.ToUpper().StartsWith("SUP_DEBITNOTE=") && line.Length > 8)
                            {
                                SUP_DEBITNOTE = line.Substring(14);
                            }
                           
                        }
                        else if (section == "[VERSION]")
                        {
                            /*VERSION CONTROL: SVN Source and RELEASE EXE  DEVElOPLER:ELANGO DATE:10/05/2018
                            if (line.ToUpper().StartsWith("RELEASE=") && line.Length > 8)
                            {
                                MdlAuto.ini_Release = line.Substring(8);
                                MdlAuto.ini_Release = "Rel :" + "" + MdlAuto.ini_Release;
                            }
                            else if (line.ToUpper().StartsWith("VERSION=") && line.Length > 8)
                            {
                                MdlAuto.ini_Version = line.Substring(8);
                                MdlAuto.ini_Version = "Ver :" + "" + MdlAuto.ini_Version;
                            }
                            else if (line.ToUpper().StartsWith("REPORTCOUNT=") && line.Length > 12)
                            {
                                MdlAuto.ini_Report = line.Substring(12);
                            }
                            else if (line.ToUpper().StartsWith("REPORTPREFIX=") && line.Length > 13)
                            {
                                MdlAuto.ini_ReportPreFix = line.Substring(13);
                            }
                           
                            */
                        }

                     

                    }
                }
            }
            else
            {
                throw new Exception("INI file is missing.");
            }
        }

        public bool SWChkPercentage(double aintTxt)
        {

            Boolean perchk = false;
            if (aintTxt >= 100)
            {
                MessageBox.Show("Percentage should not be greater than 100",strCompanyName);
                perchk = true;
            }
            return perchk;
        }

        public bool SWPercentChk(double aintTxt)
        {

            Boolean perchk = false;
            if (aintTxt > 100)
            {
                MessageBox.Show("Percentage should not be greater than 100", strCompanyName);
                perchk = true;
            }
            return perchk;
        }

        public void PageNovalidate(TextBox textvalue, int totalpage, Button Previous, Button First, Button Next, Button Last)
        {

            if (Convert.ToInt32(textvalue.Text) == 1 && totalpage == 1)
            {
                Previous.Visible = false;
                First.Visible = false;
                Next.Visible = false;
                Last.Visible = false;
            }
            else
            {
                Previous.Visible = true;
                First.Visible = true;
                Next.Visible = true;
                Last.Visible = true;
            }
        }


        public void PageNoNumeric(TextBox Text, KeyPressEventArgs e)
        {
            if (!char.IsControl(e.KeyChar) && !char.IsDigit(e.KeyChar))
            {
                e.Handled = true;
            }

        }

        public  bool IsNumericNew(object Expression)
        {
            double retNum;

            bool isNum = Double.TryParse(Convert.ToString(Expression), System.Globalization.NumberStyles.Any,
                System.Globalization.NumberFormatInfo.InvariantInfo, out retNum);
            return isNum;
        }

        public bool IsNumeric(string anyString)
        {
            if (anyString == null)
            {
                anyString = "";
            }
            if (anyString.Length > 0)
            {
                double dummyOut = new double();
                System.Globalization.CultureInfo cultureInfo = new System.Globalization.CultureInfo("en-US", true);
                return Double.TryParse(anyString, System.Globalization.NumberStyles.Any, cultureInfo.NumberFormat, out dummyOut);
            }
            else
            {
                MessageBox.Show("Invalid Format", anyString);
                return false;
            }
        }

        public bool IsDateNew(string anyString)
        {
            if (anyString == null)
            {
                anyString = "";
            }
            if (anyString.Length == 22)
            {
                DateTime dummyDate;
                try
                {
                    dummyDate = DateTime.Parse(anyString);
                }
                catch
                {
                    MessageBox.Show("Invalid Date Format ex., dd/MM/yyyy");
                    return false;
                }
                return true;
            }
            else
            {
                MessageBox.Show("Invalid Date Format ex., dd/MM/yyyy");
                return false;
            }
        }

        public void IsDate(string strDate)
        {
            if (strDate != "")
            {
                DateTime Test;
                if (DateTime.TryParseExact(strDate, "dd/MM/yyyy", null, System.Globalization.DateTimeStyles.None, out Test) == true)
                {

                }
                else
                {
                    MessageBox.Show("Invalid Date Format ex., dd/MM/yyyy");
                }
            }
        }
        public bool SWGridValidate(DataGridView Grd)
        {
            bool valids = true;
            try
            {
                int i = 0;
                int j = 0;
                string tags = null;
                string tags1 = null;
                bool flags = false;
                for (i = 0; i <= Grd.RowCount - 1; i++)
                {
                    for (j = 0; j <= Grd.ColumnCount - 1; j++)
                    {
                        if (!string.IsNullOrEmpty(Convert.ToString(Grd.Tag)))
                        {
                            tags = Grd.Tag.ToString();
                            tags1 = tags.Substring(j, 1);
                            if (tags1 == "S")
                            {
                                if (Grd.Rows[i].IsNewRow && i != 0)
                                {
                                    flags = false;
                                }
                                else if (Grd.Rows[i].Cells[j].Value != null &&Convert.ToString(Grd.Rows[i].Cells[j].Value) != "")
                                {
                                    flags = false;
                                }
                                else if (!string.IsNullOrEmpty(Convert.ToString(Grd.Rows[i].Cells[j].Value)))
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
                                if (Grd.Rows[i].IsNewRow && i != 0)
                                {
                                    flags = false;
                                }
                                else if (Grd.Rows[i].Cells[j].Value != null)
                                {
                                    if (IsNumeric(Convert.ToString(Grd.Rows[i].Cells[j].Value)) && Convert.ToDouble(Grd.Rows[i].Cells[j].Value) != 0.00)
                                    {
                                        flags = false;
                                        if (Convert.ToDouble(Grd.Rows[i].Cells[j].Value) == 0)
                                        {
                                            flags = true;

                                        }
                                    }
                                    else
                                    {
                                        flags = true;

                                    }
                                }
                                else if (!string.IsNullOrEmpty(Convert.ToString(Grd.Rows[i].Cells[j].Value)))
                                {
                                    if (IsNumeric(Convert.ToString(Grd.Rows[i].Cells[j].Value)))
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
                                if (Grd.Rows[i].IsNewRow && i != 0)
                                {
                                    flags = false;
                                }
                                else if (Grd.Rows[i].Cells[j].Value != null )
                                {
                                    if (IsDateNew(Convert.ToDateTime(Grd.Rows[i].Cells[j].Value).ToString()) && Convert.ToString(Grd.Rows[i].Cells[j].Value) != "")
                                    {
                                        flags = false;
                                    }
                                    else
                                    {
                                        flags = true;
                                    }
                                }
                                else if (!string.IsNullOrEmpty(Convert.ToString(Grd.Rows[i].Cells[j].Value)))
                                {
                                    if (IsDateNew(Convert.ToString(Grd.Rows[i].Cells[j].Value)))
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
                            MessageBox.Show(Grd.Columns[j].HeaderText + " should not be empty", strCompanyName);
                            valids = false;
                            Grd.Focus();
                            Grd.CurrentCell = Grd.Rows[i].Cells[j];
                            Grd.BeginEdit(false);
                            Grd.Rows[i].Cells[j].Selected = true;

                            goto retval;
                        }
                    }
                }
                //retval:sw
                //return valids;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        retval:
            return valids;
        }

        public bool SWGridValidateRow(DataGridView Grd,int RowNo)
        {
            bool valids = true;
            try
            {
                int j = 0;
                string tags = null;
                string tags1 = null;
                bool flags = false;
                //for (i = 0; i <= Grd.RowCount - 1; i++)
                //{
                    for (j = 0; j <= Grd.ColumnCount - 1; j++)
                    {
                        if (!string.IsNullOrEmpty(Convert.ToString(Grd.Tag)))
                        {
                            tags = Grd.Tag.ToString();
                            tags1 = tags.Substring(j, 1);
                            if (tags1 == "S")
                            {
                                if (Grd.Rows[RowNo].IsNewRow && RowNo != 0)
                                {
                                    flags = false;
                                }
                                else if (Grd.Rows[RowNo].Cells[j].Value != null && Convert.ToString(Grd.Rows[RowNo].Cells[j].Value) != "")
                                {
                                    flags = false;
                                }
                                else if (!string.IsNullOrEmpty(Convert.ToString(Grd.Rows[RowNo].Cells[j].Value)))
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
                                if (Grd.Rows[RowNo].IsNewRow && RowNo != 0)
                                {
                                    flags = false;
                                }
                                else if (Grd.Rows[RowNo].Cells[j].Value != null)
                                {
                                    if (IsNumeric(Convert.ToString(Grd.Rows[RowNo].Cells[j].Value)) && Convert.ToDouble(Grd.Rows[RowNo].Cells[j].Value) != 0.00)
                                    {
                                        flags = false;
                                        if (Convert.ToDouble(Grd.Rows[RowNo].Cells[j].Value) == 0)
                                        {
                                            flags = true;

                                        }
                                    }
                                    else
                                    {
                                        flags = true;

                                    }
                                }
                                else if (!string.IsNullOrEmpty(Convert.ToString(Grd.Rows[RowNo].Cells[j].Value)))
                                {
                                    if (IsNumeric(Convert.ToString(Grd.Rows[RowNo].Cells[j].Value)))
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
                                if (Grd.Rows[RowNo].IsNewRow && RowNo != 0)
                                {
                                    flags = false;
                                }
                                else if (Grd.Rows[RowNo].Cells[j].Value != null)
                                {
                                    if (IsDateNew(Convert.ToString(Grd.Rows[RowNo].Cells[j].Value)) && Convert.ToString(Grd.Rows[RowNo].Cells[j].Value) != "")
                                    {
                                        flags = false;
                                    }
                                    else
                                    {
                                        flags = true;
                                    }
                                }
                                else if (!string.IsNullOrEmpty(Convert.ToString(Grd.Rows[RowNo].Cells[j].Value)))
                                {
                                    if (IsDateNew(Convert.ToString(Grd.Rows[RowNo].Cells[j].Value)))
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
                            MessageBox.Show(Grd.Columns[j].HeaderText + " should not be empty", strCompanyName);
                            valids = false;
                            Grd.Focus();
                            Grd.CurrentCell = Grd.Rows[RowNo].Cells[j];
                            Grd.BeginEdit(false);
                            Grd.Rows[RowNo].Cells[j].Selected = true;

                            goto retval;
                        }
                    }
                //}
                //retval:sw
                //return valids;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        retval:
            return valids;
        }

        public void SWRowHeaderNocomp1(C1.Win.C1FlexGrid.C1FlexGrid gv)
        {
            if (gv.Rows.Count != 0)
            {
                for (int y = 1; y < gv.Rows.Count - 1; y++)
                {
                    gv[y + 1, 0] = "" + Convert.ToString(y) + "";
                }
            }
        }

        public int SWDateChar(int aintkeyascii)
        {
            int functionReturnValue = 0;
            try
            {
                int a = 0;
                if ((aintkeyascii >= 47 & aintkeyascii <= 57) | (aintkeyascii == 8) | (aintkeyascii == 13))
                {
                    a = aintkeyascii;
                }
                else
                {
                    a = 0;
                }
                return a;
                //return functionReturnValue;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
            return functionReturnValue;
        }

        public void SWDate(int keyascii, System.Windows.Forms.Control cntrls)
        {
            int L = 0;
            L = cntrls.Text.Length;
            string Txt = null;
            string txt1 = null;
            Txt = char.ConvertFromUtf32(keyascii);
            if (L == 0)
            {
                if (Convert.ToInt32(Txt) > 3 & Convert.ToInt32(Txt) <= 9)
                {
                    cntrls.Text = "0" + Txt.ToString() + "/";
                    keyascii = 0;
                    SendKeys.Send("{End}");
                    return;
                }
                else
                {
                    cntrls.Text = Txt.ToString();
                    keyascii = 0;
                    SendKeys.Send("{End}");
                    return;
                }
            }
            if (L == 1)
            {
                if (IsNumeric(Txt.ToString()) == false)
                {
                    cntrls.Text = "0" + cntrls.Text + "/";
                    keyascii = 0;
                    SendKeys.Send("{End}");
                    return;
                }
                if (Convert.ToInt32(cntrls.Text) == 3)
                {
                    if (Convert.ToInt32(Txt) == 0 | Convert.ToInt32(Txt) == 1)
                    {
                        cntrls.Text = cntrls.Text + Txt.ToString() + "/";
                        keyascii = 0;
                        SendKeys.Send("{End}");
                        return;
                    }
                    else
                    {
                        cntrls.Text = "0" + cntrls.Text + "/";
                        keyascii = 0;
                        SendKeys.Send("{End}");
                        return;
                    }
                }
                else
                {
                    cntrls.Text = cntrls.Text + Txt.ToString() + "/";
                    keyascii = 0;
                    SendKeys.Send("{End}");
                    return;
                }
            }
            if (L == 3)
            {
                if (Convert.ToInt32(Txt) > 1 & Convert.ToInt32(Txt) <= 9)
                {
                    cntrls.Text = cntrls.Text + "0" + Txt.ToString() + "/";
                    keyascii = 0;
                    SendKeys.Send("{End}");
                    return;
                }
                else
                {
                    cntrls.Text = cntrls.Text + Txt.ToString();
                    keyascii = 0;
                    SendKeys.Send("{End}");
                    return;
                }
            }
            if (L == 4)
            {
                if (IsNumeric(Txt.ToString()) == false)
                {
                    string t1 = null;
                    string t2 = null;
                    t1 = cntrls.Text.Substring(0, 3);
                    t2 = cntrls.Text.Substring(3);
                    cntrls.Text = t1 + "0" + t2 + "/";
                    keyascii = 0;
                    SendKeys.Send("{End}");
                    return;
                }
                if (Convert.ToInt32(cntrls.Text.Substring(3)) == 1)
                {
                    txt1 = cntrls.Text.Substring(3);
                    if (Convert.ToInt32(Txt) >= 0 & Convert.ToInt32(Txt) <= 2)
                    {
                        cntrls.Text = cntrls.Text + Txt.ToString() + "/";
                        keyascii = 0;
                        SendKeys.Send("{End}");
                        return;
                    }
                    else
                    {
                        string t1 = null;
                        string t2 = null;
                        t1 = cntrls.Text.Substring(0, 3);
                        t2 = cntrls.Text.Substring(3);
                        cntrls.Text = t1 + "0" + t2 + "/";
                        keyascii = 0;
                        SendKeys.Send("{End}");
                        return;
                    }
                }
                else
                {
                    cntrls.Text = cntrls.Text + Txt.ToString() + "/";
                    keyascii = 0;
                    SendKeys.Send("{End}");
                    return;
                }
            }
            if (L > 4 & L < 10)
            {
                cntrls.Text = cntrls.Text + Txt.ToString();
                keyascii = 0;
                SendKeys.Send("{End}");
                return;
            }
        }

        public bool SWValidateDateNew(string strDate)
        {

            DataTable dt1 = new DataTable();
            Blayer BL = new Blayer();

            dt1 = BL.CheckDateNew(strDate, MdlAuto.StrAccYear);
            if (Convert.ToInt16(dt1.Rows[0][0].ToString()) == 1)
                return true;
            else
                return false;
        }

        public bool SWGridCheckReapted(DataGridView Grd, string strdata, int intcolumn)
        {
            bool retchk = true;
            int i = 0;
            int j = 0;
            j = Grd.RowCount;
            if (j > 1)
            {
                for (i = 0; i <= j - 1; i++)
                {
                    if (strdata == Convert.ToString(Grd.Rows[i].Cells[intcolumn].Value))
                    {
                        retchk = false;
                        break;
                    }
                }
            }
            return retchk;
        }

        public string SWGet_Name(string S_Name, string Tbl_Name, string ConFild, string Cond)
        {
            SqlConnection con;
            SqlCommand cmd;
            SqlDataReader dr;
            string qry = null;
            code1 = "";
            con = SwotConnection();
            con.Open();
            qry = "Select Distinct " + S_Name + " from " + Tbl_Name + " where " + ConFild + "='" + Cond + "'";
            cmd = new SqlCommand(qry, con);
            dr = cmd.ExecuteReader();
            if (dr.Read())
            {
                code1 = dr[0].ToString();
            }
            dr.Close();
            con.Close();
            return code1;
        }
        public string SWGet_NameTwo(string S_Name, string Tbl_Name, string ConFild, string Cond,string ConFild1,string Cond1)
        {
            SqlConnection con;
            SqlCommand cmd = new SqlCommand(); ;
            SqlDataReader dr;
            string qry = null;
            code1 = "";
            con = SwotConnection();
            con.Open();
            if ((ConFild != "") && (Cond != "") && (ConFild1 != "") && (Cond1 != ""))
            {
                qry = "Select Distinct " + S_Name + " from " + Tbl_Name + " where " + ConFild + "='" + Cond + "' and " + ConFild1 + "='" + Cond1 + "'";
            }
            else if ((ConFild != "") && (Cond != ""))
            {
                qry = "Select Distinct " + S_Name + " from " + Tbl_Name + " where " + ConFild + "='" + Cond + "'";
            }
            
            cmd = new SqlCommand(qry, con);
            dr = cmd.ExecuteReader();
            if (dr.Read())
            {
                code1 = dr[0].ToString();
            }
            dr.Close();
            con.Close();
            return code1;
        }
        public string SWGet_NameThree(string S_Name, string Tbl_Name, string ConFild, string Cond, string ConFild1, string Cond1, string ConFild2, string Cond2)
        {
            SqlConnection con;
            SqlCommand cmd;
            SqlDataReader dr;
            string qry = null;
            code1 = "";
            con = SwotConnection();
            con.Open();
            if ((ConFild != "") && (Cond != ""))
            {
                qry = "Select Distinct " + S_Name + " from " + Tbl_Name + " where " + ConFild + "='" + Cond + "'";
            }
            if ((ConFild != "") && (Cond != "") && (ConFild1 != "") && (Cond1 != ""))
            {
                qry = "Select Distinct " + S_Name + " from " + Tbl_Name + " where " + ConFild + "='" + Cond + "' and " + ConFild1 + "='" + Cond1 + "'";
            }
            if ((ConFild != "") && (Cond != "") && (ConFild1 != "") && (Cond1 != "") && (ConFild2 != "") && (Cond2 != ""))
            {
                qry = "Select Distinct " + S_Name + " from " + Tbl_Name + " where " + ConFild + "='" + Cond + "' and " + ConFild1 + "='" + Cond1 + "' and " + ConFild2 + "='" + Cond2 + "'";
            }
            cmd = new SqlCommand(qry, con);
            dr = cmd.ExecuteReader();
            if (dr.Read())
            {
                code1 = dr[0].ToString();
            }
            dr.Close();
            con.Close();
            return code1;
        }
        public string SWGet_SumQty(string S_Name, string Tbl_Name, string ConFild, string Cond)
        {
            SqlConnection con;
            SqlCommand cmd;
            SqlDataReader dr;
            string qry = null;
            code1 = "";
            con = SwotConnection();
            con.Open();
            qry = "Select Sum(" + S_Name + ") from " + Tbl_Name + " where " + ConFild + "='" + Cond + "'";
            cmd = new SqlCommand(qry, con);
            dr = cmd.ExecuteReader();
            if (dr.Read())
            {
                code1 = dr[0].ToString();
            }
            if (code1 == null || code1 == "")
            {
                code1 = "0.00";
            }
            dr.Close();
            con.Close();
            return code1;
        }

        public string SWGet_SumQtyTwo(string S_Name, string Tbl_Name, string ConFild, string Cond, string ConFild1, string Cond1)
        {
            SqlConnection con;
            SqlCommand cmd;
            SqlDataReader dr;
            string qry = null;
            code1 = "";
            con = SwotConnection();
            con.Open();
            if (ConFild1 == "" && ConFild != "")
            {
                qry = "Select Sum(" + S_Name + ") from " + Tbl_Name + " where " + ConFild + "='" + Cond + "'";
            }
            else if (ConFild1 != "" && ConFild != "")
            {
                qry = "Select Sum(" + S_Name + ") from " + Tbl_Name + " where " + ConFild + "='" + Cond + "' and  " + ConFild1 + "='" + Cond1 + "'";
            }
            cmd = new SqlCommand(qry, con);
            dr = cmd.ExecuteReader();
            if (dr.Read())
            {
                code1 = dr[0].ToString();
            }
            if (code1 == null || code1 == "")
            {
                code1 = "0.00";
            }
            dr.Close();
            con.Close();
            return code1;
        }

        public void SWLabelVisibleFalse(Form Frm)
        {
            foreach (Control TxtVisibleFl in Frm.Controls)
            {
                if (TxtVisibleFl is Label)
                {
                    TxtVisibleFl.Visible = false;
                }
            }
        }

        public void SWLabelVisibleTrue(Form Frm)
        {
            foreach (Control TxtVisibleFl in Frm.Controls)
            {
                if (TxtVisibleFl is Label)
                {
                    TxtVisibleFl.Visible = true;
                }
            }
        }

        //Function for Form TextBox VisibleTure
        public void SWTxtBoxVisibleTrue(Form Frm)
        {
            foreach (Control TxtVisibleTr in Frm.Controls)
            {
                if (TxtVisibleTr is TextBox)
                {
                    TxtVisibleTr.Visible = true;
                }
            }
        }

        //Function for Form TextBox VisisbleFalse
        public void SWTxtBoxVisibleFalse(Form Frm)
        {
            foreach (Control TxtVisibleFl in Frm.Controls)
            {
                if (TxtVisibleFl is TextBox)
                {
                    TxtVisibleFl.Visible = false;
                }
            }
        }

        public String AccountYear()
        {
            return SWOT_MFG.MdlAuto.StrAccYear;
        }
        public void SWNumericMinus(String txtValue, KeyPressEventArgs e)
        {
            txtValue = "1234567890.\b-";
            if (txtValue.Contains(e.KeyChar.ToString()))
            {

            }
            else
            {
                e.Handled = true;
            }
        }
        public void SWNumeric(String txtValue, KeyPressEventArgs e)
        {
            txtValue = "1234567890.\b";
            if (txtValue.Contains(e.KeyChar.ToString()))
            {

            }
            else
            {
                e.Handled = true;
            }
        }

        //public void FlexAllowNumeric(TextBox Text, KeyPressEventArgs e)
        //{
        //    if (!char.IsControl(e.KeyChar) && !char.IsDigit(e.KeyChar) && e.KeyChar != '.')
        //    {
        //        e.Handled = true;
        //    }

        //    if (e.KeyChar == '.'
        //       && (Text).Text.IndexOf('.') > -1)
        //    {
        //        e.Handled = true;
        //    }

        //    int cursorPosLeft = Text.SelectionStart;

        //    int cursorPosRight = Text.SelectionStart + Text.SelectionLength;

        //    string result = Text.Text.Substring(0, cursorPosLeft) + e.KeyChar + Text.Text.Substring(cursorPosRight);

        //    string[] parts = result.Split('.');

        //    if (parts.Length > 1)
        //    {

        //        if (parts[1].Length > 2 || parts.Length > 2)
        //        {
        //            if (e.KeyChar != '\b')
        //            {
        //                e.Handled = true;
        //            }

        //        }

        //    }

        //}

        public void NumbersOnly(String txtValue, KeyPressEventArgs e)
        {
            txtValue = "1234567890\b";
            if (txtValue.Contains(e.KeyChar.ToString()))
            {

            }
            else
            {
                e.Handled = true;
            }
        }

        public string SWAmtToWord(string number)
        {
            string temp;
            string rupees, paisa;
            rupees = paisa = string.Empty;
            int decimalPlace, count;
            string hundreds, words;
            hundreds = words = string.Empty;
            string[] places = new string[9];
            places[0] = "Thousand";
            places[2] = "Lakh";
            places[4] = "Crore";
            places[6] = "Arab";
            places[8] = "Kharab";
            string[] no = number.Split('.');
            decimalPlace = number.IndexOf('.');
            if (decimalPlace > 0)
            {
                temp = no[1].PadLeft(2, '0');
                if (Convert.ToInt16(temp) > 0)
                {
                    paisa = " and " + ConvertTens(temp).Trim() + " Paisa";
                }
            }
            no[0] = no[0].PadLeft(3, '0');
            hundreds = ConvertHundreds(no[0].Substring(no[0].Length - 3));
            no[0] = no[0].Substring(0, no[0].Length - 3);
            count = 0;
            while (no[0] != string.Empty)
            {
                if (no[0].Length == 1)
                {
                    words = ConvertDigit(no[0]) + " " + places[count] + " " + words;
                    no[0] = no[0].Substring(0, no[0].Length - 1);
                }
                else
                {
                    temp = no[0].Substring(no[0].Length - 2);

                    if (temp.Substring(0, 1) == "0" && temp.Substring(1, 1) == "0")
                    {
                        //words = ConvertTens(temp) + " " + places[count] + " " + words;
                        no[0] = no[0].Substring(0, no[0].Length - 2);
                    }
                    else
                    {
                        words = ConvertTens(temp) + " " + places[count] + " " + words;
                        no[0] = no[0].Substring(0, no[0].Length - 2);
                    }
                }
                count += 2;
            }
            return "Rupees " + words.Trim() + " " + hundreds.Trim() + paisa +" Only";
        }

        public static string ConvertHundreds(string value)
        {
            string result = string.Empty;
            if (decimal.Parse(value) == 0)
                return string.Empty;
            value = value.PadRight(3, '0');
            if (int.Parse(value.Substring(0, 1)) != 0)
                result = ConvertDigit(value.Substring(0, 1)) + " Hundred";
            if (int.Parse(value.Substring(1, 1)) != 0)
                result += " " + ConvertTens(value.Substring(1, 2));
            else
                result += " " + ConvertDigit(value.Substring(2, 1));
            return result.Trim();
        }

        public static string ConvertTens(string value)
        {
            string result = string.Empty;
            if (decimal.Parse(value.Substring(0, 1)) == 1)
            {
                switch (int.Parse(value))
                {
                    case 10: result = "Ten"; break;
                    case 11: result = "Eleven"; break;
                    case 12: result = "Twelve"; break;
                    case 13: result = "Thirteen"; break;
                    case 14: result = "Fourteen"; break;
                    case 15: result = "Fifteen"; break;
                    case 16: result = "Sixteen"; break;
                    case 17: result = "Seventeen"; break;
                    case 18: result = "Eighteen"; break;
                    case 19: result = "Nineteen"; break;
                }
            }
            else
            {
                switch (int.Parse(value.Substring(0, 1)))
                {
                    case 2: result = "Twenty"; break;
                    case 3: result = "Thirty"; break;
                    case 4: result = "Forty"; break;
                    case 5: result = "Fifty"; break;
                    case 6: result = "Sixty"; break;
                    case 7: result = "Seventy"; break;
                    case 8: result = "Eighty"; break;
                    case 9: result = "Ninety"; break;
                }
                result += " " + ConvertDigit(value.Substring(1, 1));
            }
            return result.Trim();
        }

        private static string ConvertDigit(string p)
        {
            switch (int.Parse(p))
            {
                case 1: return "One";
                case 2: return "Two";
                case 3: return "Three";
                case 4: return "Four";
                case 5: return "Five";
                case 6: return "Six";
                case 7: return "Seven";
                case 8: return "Eight";
                case 9: return "Nine";
                default: return string.Empty;
            }
        }
        public void SWToolStripItemImg(ToolStrip ToolStripHome, ToolStripButton LogOut, ToolStripLabel User)
        {
            string aPath = null;
            string aName = null;

            aName = System.Reflection.Assembly.GetExecutingAssembly().GetModules()[0].FullyQualifiedName;

            aPath = System.IO.Path.GetDirectoryName(aName);
            aName = aPath.Replace("\\bin\\Debug", "\\Resources\\");
            aPath = aName;

            User.Image = new Bitmap(aPath + "User.jpg");
            LogOut.Image = new Bitmap(aPath + "LogOut.jpeg");

            ToolStripHome.ImageScalingSize = new Size(40, 40);
        }

        //public void SWToolStripItemImg(ToolStrip ToolStripHome, ToolStripButton Home, ToolStripButton LogOut, ToolStripLabel User)
        //{
        //    string aPath = null;
        //    string aName = null;

        //    aName = System.Reflection.Assembly.GetExecutingAssembly().GetModules()[0].FullyQualifiedName;

        //    aPath = System.IO.Path.GetDirectoryName(aName);
        //    aName = aPath.Replace("\\bin\\Debug", "\\Resources\\");
        //    aPath = aName;

        //    Home.Image = new Bitmap(aPath + "Home.png");
        //    Home.ImageAlign = ContentAlignment.MiddleLeft;
        //    Home.TextAlign = ContentAlignment.MiddleRight;

        //    User.Image = new Bitmap(aPath + "User.jpg");
        //    User.ImageAlign = ContentAlignment.MiddleLeft;
        //    User.TextAlign = ContentAlignment.MiddleRight;

        //    LogOut.Image = new Bitmap(aPath + "LogOut.jpeg");
        //    LogOut.ImageAlign = ContentAlignment.MiddleLeft;
        //    LogOut.TextAlign = ContentAlignment.MiddleRight;

        //    ToolStripHome.ImageScalingSize = new Size(40, 40);
        //}

        public void SWButtonImg(Button btn1, Button btn2, Button btn3, Button btn4)
        {
            string aPath = null;
            string aName = null;

            aName = System.Reflection.Assembly.GetExecutingAssembly().GetModules()[0].FullyQualifiedName;

            aPath = System.IO.Path.GetDirectoryName(aName);
            aName = aPath.Replace("\\bin\\Debug", "\\Resources\\");
            aPath = aName;

            if (btn1.Text == "&New")
            {
                string strBtn1 = aPath + "Ok.png";
                btn1.Image = new Bitmap(strBtn1);
                btn1.ImageAlign = ContentAlignment.MiddleLeft;
                btn1.TextAlign = ContentAlignment.MiddleRight;
            }
            if (btn1.Text == "&Save")
            {
                btn1.Image = new Bitmap(aPath + "Save.png");
                btn1.ImageAlign = ContentAlignment.MiddleLeft;
                btn1.TextAlign = ContentAlignment.MiddleRight;
            }
            if (btn2.Text == "&Edit")
            {
                btn2.Image = new Bitmap(aPath + "EditOld.png");
                btn2.ImageAlign = ContentAlignment.MiddleLeft;
                btn2.TextAlign = ContentAlignment.MiddleRight;
            }
            if (btn3.Text == "&Delete")
            {
                btn3.Image = new Bitmap(aPath + "DeleteOld.png");
                btn3.ImageAlign = ContentAlignment.MiddleLeft;
                btn3.TextAlign = ContentAlignment.MiddleRight;
            }
            if (btn2.Text == "&Update")
            {
                btn2.Image = new Bitmap(aPath + "Update.png");
                btn2.ImageAlign = ContentAlignment.MiddleLeft;
                btn2.TextAlign = ContentAlignment.MiddleRight;
            }
            if (btn3.Text == "&View")
            {
                btn3.Image = new Bitmap(aPath + "EditOld.png");
                btn3.ImageAlign = ContentAlignment.MiddleLeft;
                btn3.TextAlign = ContentAlignment.MiddleRight;
            }
            if (btn4.Text == "E&xit")
            {
                btn4.Image = new Bitmap(aPath + "Exit.png");
                btn4.ImageAlign = ContentAlignment.MiddleLeft;
                btn4.TextAlign = ContentAlignment.MiddleRight;
            }
            if (btn4.Text == "&Cancel")
            {
                btn4.Image = new Bitmap(aPath + "Cancel.png");
                btn4.ImageAlign = ContentAlignment.MiddleLeft;
                btn4.TextAlign = ContentAlignment.MiddleRight;
            }
        }

        public void SWDatePicker(Form Frm)
        {
            foreach (Control Dtp in Frm.Controls)
            {
                if (Dtp is DateTimePicker)
                {
                    ((DateTimePicker)Dtp).Value = DateTime.Now;
                }
            }
        }

        public bool SWGridCheckReaptedThree(DataGridView Grd, string strdata, string strdata1, string strdata2, int intcolumn0, int intcolumn1, int intcolumn2)
        {
            bool retchk = true;
            int i = 0;
            int j = 0;
            j = Grd.RowCount;

            if (j > 1)
            {
                for (i = 0; i <= j - 1; i++)
                {
                    if (strdata == Convert.ToString(Grd.Rows[i].Cells[intcolumn0].Value))
                    {
                        if (strdata1 == Convert.ToString(Grd.Rows[i].Cells[intcolumn1].Value))
                        {
                            if (strdata2 == Convert.ToString(Grd.Rows[i].Cells[intcolumn2].Value))
                            {
                                retchk = false;
                                break;
                            }
                        }
                    }
                }
            }
            return retchk;
        }
        public bool SWGridCheckReaptedFour(DataGridView Grd, string strdata, string strdata1, string strdata2, string strdata3, int intcolumn0, int intcolumn1, int intcolumn2, int intcolumn3)
        {
            bool retchk = true;
            int i = 0;
            int j = 0;
            j = Grd.RowCount;

            if (j > 1)
            {
                for (i = 0; i <= j - 1; i++)
                {
                    if (strdata == Convert.ToString(Grd.Rows[i].Cells[intcolumn0].Value))
                    {
                        if (strdata1 == Convert.ToString(Grd.Rows[i].Cells[intcolumn1].Value))
                        {
                            if (strdata2 == Convert.ToString(Grd.Rows[i].Cells[intcolumn2].Value))
                            {
                                if (strdata3 == Convert.ToString(Grd.Rows[i].Cells[intcolumn3].Value))
                                {
                                    retchk = false;
                                    break;
                                }
                            }
                        }
                    }
                }
            }
            return retchk;
        }

        public void EscapeEvent(Form FrmName, KeyPressEventArgs e)
        {
            if (e.KeyChar == 27)
                if ((int)e.KeyChar == (int)Keys.Escape)
                {
                    if (MessageBox.Show("Do You Want To Exit?", strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        Flag = true;
                        FrmName.Hide();
                    }
                    else
                    {
                        return;
                    }
                }
        }

        public void SWGridLastColRowGen(System.Windows.Forms.DataGridView GV, int ColIndex, int keycode)
        {
            int CurrenrRow = GV.CurrentRow.Index;
            int CurrentCol = GV.CurrentCell.ColumnIndex;
            int RowCount = GV.Rows.Count;
            int ColCount = GV.ColumnCount;

            if (keycode == 13)
            {
            ColumnPlus:
                if (CurrentCol == ColCount - 1)
                {
                    if (RowCount == CurrenrRow + 1)
                    {
                        if (SWGridValidate(GV))
                        {
                            GV.Rows.Add();
                            //Add row and move to next row
                            if (SWGridValidate(GV))
                            {
                                RowCount = GV.Rows.Count;
                                if (GV.CurrentRow.Index == RowCount - 1)
                                {
                                    if (GV[0, GV.CurrentRow.Index].Visible == true)
                                    {
                                        GV.CurrentCell = GV[0, GV.CurrentRow.Index];
                                    }
                                }
                                else
                                {
                                    GV.CurrentCell = GV[GV.CurrentCell.ColumnIndex, GV.CurrentRow.Index + 1];
                                }
                            }
                        }
                    }
                    else
                    {
                        //Move to next row without Add
                        if (SWGridValidate(GV))
                        {
                            GV.CurrentCell = GV[ColIndex, CurrenrRow + 1];
                        }

                    }
                }
                else
                {
                    //Move to Next cell
                    if (GV.Rows[GV.CurrentRow.Index].Cells[CurrentCol + 1].Visible == false)
                    {
                        CurrentCol = CurrentCol + 1;
                        goto ColumnPlus;
                    }
                    else
                    {
                        GV.CurrentCell = GV.Rows[CurrenrRow].Cells[CurrentCol + 1];
                    }
                }
                //F1 Key Press for 1st Row
            }
            else if (keycode == 112)
            {
                if (GV.CurrentRow.IsNewRow)
                {
                    GV.Rows.Add();
                    RowCount = GV.Rows.Count;
                    if (GV.CurrentRow.Index == RowCount - 1)
                    {
                        GV.CurrentCell = GV[GV.CurrentCell.ColumnIndex, GV.CurrentRow.Index - 1];
                    }
                    else
                    {
                        GV.CurrentCell = GV[ColIndex, GV.CurrentRow.Index + 1];
                    }
                }
            }
        }
        /////////////////////////////////

        public string SWGetTblFld(string S_Name, string Tbl_Name, string ConFild, string Cond, string ConFild1, string Cond1, string ConFild2, string Cond2)
        {
            SqlConnection con;
            SqlCommand cmd;
            SqlDataReader dr;
            string qry = null;

            con = SwotConnection();
            con.Open();
            qry = "select  data_type   from information_schema.columns where TABLE_NAME ='" + Tbl_Name + "' and Column_Name= '" + S_Name + "' ";
            cmd = new SqlCommand(qry, con);
            dr = cmd.ExecuteReader();
            if (dr.Read())
            {
                varType = dr[0].ToString();
            }
            dr.Close();
            con.Close();


            con = SwotConnection();
            con.Open();
            if (ConFild != "" && ConFild1 != "" && ConFild2 != "")
            {
                qry = "Select Distinct " + S_Name + " from " + Tbl_Name + " where " + ConFild + "='" + Cond + "' and " + ConFild1 + "='" + Cond1 + "' and " + ConFild2 + "='" + Cond2 + "' ";

            }
            else if (ConFild != "" && ConFild1 != "" && ConFild2 == "")
            {
                qry = "Select Distinct " + S_Name + " from " + Tbl_Name + " where " + ConFild + "='" + Cond + "' and " + ConFild1 + "='" + Cond1 + "' ";
            }
            else if (ConFild != "" && ConFild1 == "" && ConFild2 == "")
            {
                qry = "Select Distinct " + S_Name + " from " + Tbl_Name + " where " + ConFild + "='" + Cond + "'";
            }

            cmd = new SqlCommand(qry, con);
            dr = cmd.ExecuteReader();
            if (dr.Read())
            {
                code1 = dr[0].ToString();
            }
            else
            {
                if (varType == "numeric" || varType == "int" || varType == "double" || varType == "float")
                {
                    code1 = "0.00";
                }
                else
                {
                    code1 = "";
                }

            }
            dr.Close();
            con.Close();
            return code1;
        }




      

        public string SWGetTblFldExa(string S_Name, string Tbl_Name, string ConFild, string Cond, string ConFild1, string Cond1, string ConFild2, string Cond2, string ConFild3, string Cond3, string ConFild4, string Cond4)
        {
            SqlConnection con;
            SqlCommand cmd;
            SqlDataReader dr;
            string qry = null;

            con = SwotConnection();
            con.Open();
            qry = "select  data_type   from information_schema.columns where TABLE_NAME ='" + Tbl_Name + "' and Column_Name= '" + S_Name + "' ";
            cmd = new SqlCommand(qry, con);
            dr = cmd.ExecuteReader();
            if (dr.Read())
            {
                varType = dr[0].ToString();
            }
            dr.Close();
            con.Close();


            con = SwotConnection();
            con.Open();
            if (ConFild4 != "")
            {
                qry = "Select Distinct " + S_Name + " from " + Tbl_Name + " where " + ConFild + "='" + Cond + "' and " + ConFild1 + "='" + Cond1 + "' and " + ConFild2 + "='" + Cond2 + "' and " + ConFild3 + "='" + Cond3 + "' and " + ConFild4 + "='" + Cond4 + "' ";
            }
            else
            {
                qry = "Select Distinct " + S_Name + " from " + Tbl_Name + " where " + ConFild + "='" + Cond + "' and " + ConFild1 + "='" + Cond1 + "' and " + ConFild2 + "='" + Cond2 + "' and " + ConFild3 + "='" + Cond3 + "'";
            }

            cmd = new SqlCommand(qry, con);
            dr = cmd.ExecuteReader();
            if (dr.Read())
            {
                code1 = dr[0].ToString();
            }
            else
            {
                if (varType == "numeric" || varType == "int" || varType == "double" || varType == "float")
                {
                    code1 = "0.00";
                }
                else
                {
                    code1 = "";
                }

            }
            dr.Close();
            con.Close();
            return code1;
        }

        public void SWButtonImgInner(Button btn1, Button btn2)
        {
            string aPath = null;
            string aName = null;

            aName = System.Reflection.Assembly.GetExecutingAssembly().GetModules()[0].FullyQualifiedName;

            aPath = System.IO.Path.GetDirectoryName(aName);
            aName = aPath.Replace("\\bin\\Debug", "\\Resources\\");
            aPath = aName;

            if (btn1.Text == "&Ok")
            {
                string strBtn1 = aPath + "Add.png";
                btn1.Image = new Bitmap(strBtn1);
                btn1.ImageAlign = ContentAlignment.MiddleLeft;
                btn1.TextAlign = ContentAlignment.MiddleRight;
            }
            if (btn2.Text == "&Cancel")
            {
                btn2.Image = new Bitmap(aPath + "Cancel.png");
                btn2.ImageAlign = ContentAlignment.MiddleLeft;
                btn2.TextAlign = ContentAlignment.MiddleRight;
            }
        }

        public bool EntryDtChk(string FldName, DateTime ScreenDt, DateTime EntryDt, String FldName1)
        {
            BoolFlag = true;
            if (Convert.ToString(ScreenDt) != "" && Convert.ToString(EntryDt) != "")
            {
                if (EntryDt < ScreenDt)
                {
                    MessageBox.Show(FldName + " " + "should not be less than" + " " + FldName1, strCompanyName);
                    BoolFlag = false;

                }
            }
            return BoolFlag;
        }

        public bool EntryDtChkGrt(string FldName, DateTime ScreenDt, DateTime EntryDt,String FldName1 )
        {
            BoolFlag = true;
            if (Convert.ToString(ScreenDt) != "" && Convert.ToString(EntryDt) != "")
            {
                if (EntryDt > ScreenDt)
                {
                    MessageBox.Show(FldName + " " + "should not be greater than" + " " + FldName1, strCompanyName);
                    BoolFlag = false;
                }
            }
            return BoolFlag;
        }


        public bool EntryDtChkLess(string FldName, DateTime ScreenDt, DateTime EntryDt, String FldName1)
        {
            BoolFlag = true;
            if (Convert.ToString(ScreenDt) != "" && Convert.ToString(EntryDt) != "")
            {
                if (EntryDt < ScreenDt)
                {
                    MessageBox.Show(FldName + " " + "should not less then" + " " + FldName1, strCompanyName);
                    BoolFlag = false;
                }
            }
            return BoolFlag;
        }



        public bool ChkScreenDate(DateTime ScreenDt, string FldName)
        {
            BoolFlag = true;
            DateTime CurrentDate = SWDateNow();
            DateTime ScreenDate = Convert.ToDateTime(ScreenDt);
            if (Convert.ToString(ScreenDt) != "" && Convert.ToString(CurrentDate) != "")
            {
                if (CurrentDate < ScreenDt)
                {
                    MessageBox.Show(FldName + " should not be greater then current date:" + Convert.ToDateTime(CurrentDate).ToString("dd/MM/yyyy"), strCompanyName);
                    BoolFlag = false;
                }
            }
            return BoolFlag;
        }
        public bool ChkReverseData1(String Msg, string strTblName, string strFieldName, string strData, string strFieldName1, string strData1, String Msg1)
        {
            bool _retChk = false;
            string _sql;
            SWOTCommon SW = new SWOTCommon();
            SqlConnection vmCon = SW.SwotConnection();
            if (strData1 != "" && strData != "")
            {
                _sql = "select count(*) Counts from " + strTblName + " where " + strFieldName + "='" + strData + "' and " + strFieldName1 + "='" + strData1 + "' ";
            }
            else
            {
                _sql = "select count(*) Counts from " + strTblName + " where " + strFieldName + " like '" + strData + "' ";
            }
            SqlCommand vmcmd = new SqlCommand(_sql, vmCon);
            vmCon.Open();
            int _Counts = Convert.ToInt32(vmcmd.ExecuteScalar());
            if (_Counts > 0)
            {
                _retChk = false;
                MessageBox.Show(Msg + " " + "" + " moved to " + "next level", SWMsgTitle);
            }
            else
            {
                _retChk = true;
            }
            vmCon.Close();
            return _retChk;
        }
        public bool ChkReverseDatarptchk(String Msg, string strTblName, string strFieldName, string strData, string strFieldName1, string strData1, String Msg1)
        {
            bool _retChk = false;
            string _sql;
            SWOTCommon SW = new SWOTCommon();
            SqlConnection vmCon = SW.SwotConnection();
            if (strData1 != "" && strData != "")
            {
                _sql = "select count(*) Counts from " + strTblName + " where " + strFieldName + "='" + strData + "' and " + strFieldName1 + "='" + strData1 + "' ";
            }
            else
            {
                _sql = "select count(*) Counts from " + strTblName + " where " + strFieldName + "='" + strData + "' ";
            }
            SqlCommand vmcmd = new SqlCommand(_sql, vmCon);
            vmCon.Open();
            int _Counts = Convert.ToInt32(vmcmd.ExecuteScalar());
            if (_Counts > 0)
            {
                _retChk = false;
                MessageBox.Show(Msg + " " + strData + "already" + "exists", SWMsgTitle);
            }
            else
            {
                _retChk = true;
            }
            vmCon.Close();
            return _retChk;
        }


        public bool ChkReverseData(String Msg, string strTblName, string strFieldName, string strData, string strFieldName1, string strData1,String Msg1)
        {
            bool _retChk = false;
            string _sql;
            SWOTCommon SW = new SWOTCommon();
            SqlConnection vmCon = SW.SwotConnection();
            if (strData1 != "" && strData != "")
            {
                _sql = "select count(*) Counts from " + strTblName + " where " + strFieldName + "='" + strData + "' and " + strFieldName1 + "='" + strData1 + "' ";
            }
            else
            {
                _sql = "select count(*) Counts from " + strTblName + " where " + strFieldName + "='" + strData + "' ";
            }
            SqlCommand vmcmd = new SqlCommand(_sql, vmCon);
            vmCon.Open();
            int _Counts = Convert.ToInt32(vmcmd.ExecuteScalar());
            if (_Counts > 0)
            {
                _retChk = false;
                MessageBox.Show(Msg + " " + strData + " moved to " + Msg1, SWMsgTitle);
            }
            else
            {
                _retChk = true;
            }
            vmCon.Close();
            return _retChk;
        }

        public bool ChkReverseDataThree(String Msg, string strTblName, string strFieldName, string strData, string strFieldName1, string strData1, string strFieldName2, string strData2, String Msg1)
        {
            bool _retChk = false;
            string _sql;
            SWOTCommon SW = new SWOTCommon();
            SqlConnection vmCon = SW.SwotConnection();
            if (strData1 != "" && strData != "" && strData2 != "")
            {
                _sql = "select count(*) Counts from " + strTblName + " where " + strFieldName + "='" + strData + "' and " + strFieldName1 + "='" + strData1 + "'and " + strFieldName2 + "='" + strData2 + "' ";
            }
            else if (strData1 != "" && strData == "" && strData2 != "")
            {
                _sql = "select count(*) Counts from " + strTblName + " where " + strFieldName1 + "='" + strData1 + "'and " + strFieldName2 + "='" + strData2 + "' ";
            }
            else if (strData1 == "" && strData != "" && strData2 != "")
            {
                _sql = "select count(*) Counts from " + strTblName + " where " + strFieldName + "='" + strData + "'and " + strFieldName2 + "='" + strData2 + "' ";
            }
            else if (strData1 != "" && strData != "" && strData2 == "")
            {
                _sql = "select count(*) Counts from " + strTblName + " where " + strFieldName + "='" + strData + "'and " + strFieldName1 + "='" + strData1 + "' ";
            }
            else if (strData1 == "" && strData == "" && strData2 != "")
            {
                _sql = "select count(*) Counts from " + strTblName + " where " + strFieldName2 + "='" + strData2 + "' ";
            }
            else if (strData1 != "" && strData == "" && strData2 == "")
            {
                _sql = "select count(*) Counts from " + strTblName + " where " + strFieldName + "='" + strData + "' ";
            }
            else if (strData1 == "" && strData != "" && strData2 != "")
            {
                _sql = "select count(*) Counts from " + strTblName + " where " + strFieldName1 + "='" + strData1 + "' ";
            }
            else
            {
                _sql = "select count(*) Counts from " + strTblName + "";
            }
            SqlCommand vmcmd = new SqlCommand(_sql, vmCon);
            vmCon.Open();
            int _Counts = Convert.ToInt32(vmcmd.ExecuteScalar());
            if (_Counts > 0)
            {
                _retChk = false;
                MessageBox.Show(Msg + " " + strData + " moved to " + Msg1, SWMsgTitle);
            }
            else
            {
                _retChk = true;
            }
            vmCon.Close();
            return _retChk;
        }

        public bool ChkReverseDataQtyOnly(String Msg, string strTblName, string strFieldName, string strData, string strFieldName1, string strData1, String Msg1)
        {
            bool _retChk = false;
            string _sql;
            SWOTCommon SW = new SWOTCommon();
            SqlConnection vmCon = SW.SwotConnection();
            if (strData1 != "" && strData != "")
            {
                _sql = "select count(*) Counts from " + strTblName + " where " + strFieldName + "='" + strData + "' and " + strFieldName1 + "='" + strData1 + "' ";
            }
            else
            {
                _sql = "select count(*) Counts from " + strTblName + " where " + strFieldName + "='" + strData + "' ";
            }
            SqlCommand vmcmd = new SqlCommand(_sql, vmCon);
            vmCon.Open();
            int _Counts = Convert.ToInt32(vmcmd.ExecuteScalar());
            if (_Counts > 0)
            {
                _retChk = false;
            }
            else
            {
                _retChk = true;
            }
            vmCon.Close();
            return _retChk;
        }

        public DateTime GetSeverDate()
        {
            SWOTCommon SW = new SWOTCommon();
            SqlConnection vmCon = SW.SwotConnection();
            String sql = "select getdate()";
            SqlCommand vmcmd = new SqlCommand(sql, vmCon);
            vmCon.Open();
            DateTime ServerDate = Convert.ToDateTime(vmcmd.ExecuteScalar());
            vmCon.Close();
            return ServerDate;
        }

        public void SWTxtLockedFalse(Form Frm)
        {
            foreach (Control ReadOblyFl in Frm.Controls)
            {
                if (ReadOblyFl is GroupBox)
                {
                    foreach (Control GBReadOblyFl in ReadOblyFl.Controls)
                    {
                        if (GBReadOblyFl is TextBox)
                        {
                            ((TextBox)GBReadOblyFl).Enabled = true;
                        }
                    }
                }
                else if (ReadOblyFl is TabControl)
                {
                    foreach (Control TabPageControl in ReadOblyFl.Controls)
                    {
                        if (TabPageControl is TabPage)
                        {
                            foreach (Control TabPageCtl in TabPageControl.Controls)
                            {
                                if (TabPageCtl is GroupBox)
                                {
                                    foreach (Control GBco in TabPageCtl.Controls)
                                    {
                                        foreach (Control TabControlF1 in GBco.Controls)
                                        {
                                            if (TabControlF1 is TextBox)
                                            {
                                                ((TextBox)TabControlF1).Enabled = true;
                                            }
                                        }
                                    }
                                }
                                else
                                {
                                    foreach (Control TabControlF1 in TabPageControl.Controls)
                                    {
                                        if (TabControlF1 is TextBox)
                                        {
                                            ((TextBox)TabControlF1).Enabled = true;
                                        }
                                        else if (TabControlF1 is GroupBox)
                                        {
                                            foreach (Control GBco in TabControlF1.Controls)
                                            {
                                                if (GBco is TextBox)
                                                {
                                                    ((TextBox)GBco).Enabled = true;
                                                }
                                            }
                                        }
                                    }
                                }
                            }
                        }
                    }
                }
                else
                {
                    if (ReadOblyFl is TextBox)
                    {
                        ((TextBox)ReadOblyFl).Enabled = true;
                    }
                }
            }
        }

        public void SWTxtLockedTrue(Form Frm)
        {
            foreach (Control ReadOnlyTr in Frm.Controls)
            {
                if (ReadOnlyTr is GroupBox)
                {
                    foreach (Control GBReadOblyFl in ReadOnlyTr.Controls)
                    {
                        if (GBReadOblyFl is TextBox)
                        {
                            ((TextBox)GBReadOblyFl).Enabled = false;
                        }
                    }
                }
                else if (ReadOnlyTr is TabControl)
                {
                    foreach (Control TabPageControl in ReadOnlyTr.Controls)
                    {
                        if (TabPageControl is TabPage)
                        {
                            foreach (Control TabPageCtl in TabPageControl.Controls)
                            {
                                if (TabPageCtl is GroupBox)
                                {
                                    foreach (Control GBco in TabPageCtl.Controls)
                                    {
                                        foreach (Control TabControlF1 in GBco.Controls)
                                        {
                                            if (TabControlF1 is TextBox)
                                            {
                                                ((TextBox)TabControlF1).Enabled = false;
                                            }
                                        }
                                    }
                                }
                                else
                                {
                                    foreach (Control TabControlF1 in TabPageControl.Controls)
                                    {
                                        if (TabControlF1 is TextBox)
                                        {
                                            ((TextBox)TabControlF1).Enabled = false;
                                        }
                                        else if (TabControlF1 is GroupBox)
                                        {
                                            foreach (Control GBco in TabControlF1.Controls)
                                            {
                                                if (GBco is TextBox)
                                                {
                                                    ((TextBox)GBco).Enabled = false;
                                                }
                                            }
                                        }
                                    }
                                }
                            }
                        }
                    }
                }
                else
                {
                    if (ReadOnlyTr is TextBox)
                    {
                        ((TextBox)ReadOnlyTr).Enabled = false;
                    }
                }
            }
        }

        public void SWRowHeaderNo(System.Windows.Forms.DataGridView GV)
        {
            if (GV.RowCount != 0)
            {
                for (int y = 0; y < GV.RowCount; y++)
                {
                    GV.Rows[y].HeaderCell.Value = "" + Convert.ToString(y + 1) + "";
                }
            }
        }

        public string DuplicateFilter(string sInspNo)
        {
            int j = 0, i = 0;
            string[] InspNo = null;
            string TmpDcNo = "";
            InspNo = sInspNo.Split(',');

            for (i = InspNo.GetLowerBound(0); i <= InspNo.GetUpperBound(0); i++)
            {
                for (j = i + 1; j <= InspNo.GetUpperBound(0); j++)
                {
                    if (InspNo[i] == InspNo[j])
                    {
                        InspNo[i] = "";
                    }
                }
            }
            for (i = InspNo.GetLowerBound(0); i <= InspNo.GetUpperBound(0); i++)
            {
                if (!string.IsNullOrEmpty(InspNo[i]))
                {
                    if (string.IsNullOrEmpty(TmpDcNo))
                    {
                        TmpDcNo = InspNo[i];
                    }
                    else
                    {
                        TmpDcNo += "," + InspNo[i];
                    }
                }
            }
            return TmpDcNo.ToString();
        }

        public bool SWGridCheckReaptedRowTwo(DataGridView Grd, String strdata, String strdata1, String intcolumn0, String intcolumn1)
        {
            bool retchk = true;
            int i = 0;
            int j = 0;
            j = Grd.RowCount;

            if (j > 1)
            {
                for (i = 0; i <= j - 1; i++)
                {
                    if (strdata == intcolumn0)
                    {
                        if (strdata1 == intcolumn1)
                        {
                            retchk = false;
                            break;
                        }
                    }
                }
            }
            return retchk;
        }

        public bool SWGridCheckReaptedData(DataGridView Grd, string strdata, string intcolumn0)
        {
            bool retchk = true;
            int i = 0;
            int j = 0;
            j = Grd.RowCount;

            if (j > 1)
            {
                for (i = 0; i <= j - 1; i++)
                {
                    if (strdata == intcolumn0)
                    {
                        retchk = false;
                        break;
                    }
                }
            }
            return retchk;
        }

        public int ChkRecords(string strTblName)
        {
            string _sql;
            SWOTCommon SW = new SWOTCommon();
            SqlConnection vmCon = SW.SwotConnection();
            _sql = "select count(*) Counts from " + strTblName + "";
            SqlCommand vmcmd = new SqlCommand(_sql, vmCon);
            vmCon.Open();
            int _Counts = Convert.ToInt32(vmcmd.ExecuteScalar());
            vmCon.Close();
            return _Counts;
        }

        public int ChkRecordsOne(string strTblName, string strFieldName, string strData)
        {
            SWOTCommon SW = new SWOTCommon();
            SqlConnection vmCon = SW.SwotConnection();
            string _sql = "select count(*) Counts from " + strTblName + " where " + strFieldName + "='" + strData + "'";
            SqlCommand vmcmd = new SqlCommand(_sql, vmCon);
            vmCon.Open();
            int _Counts = Convert.ToInt32(vmcmd.ExecuteScalar());
            vmCon.Close();
            return _Counts;
        }

        public int ChkRecordsTwo(string strTblName, string strFieldName, string strData, string strFieldName1, string strData1)
        {
            SWOTCommon SW = new SWOTCommon();
            SqlConnection vmCon = SW.SwotConnection();
            string _sql = "select count(*) Counts from " + strTblName + " where " + strFieldName + "='" + strData + "' and " + strFieldName1 + "='" + strData1 + "'";
            SqlCommand vmcmd = new SqlCommand(_sql, vmCon);
            vmCon.Open();
            int _Counts = Convert.ToInt32(vmcmd.ExecuteScalar());
            vmCon.Close();
            return _Counts;
        }

        public int ChkRecordsThree(string strTblName, string strFieldName, string strData, string strFieldName1, string strData1, string strFieldName2, string strData2)
        {
            SWOTCommon SW = new SWOTCommon();
            SqlConnection vmCon = SW.SwotConnection();
            string _sql = "select count(*) Counts from " + strTblName + " where " + strFieldName + "='" + strData + "' and " + strFieldName1 + "='" + strData1 + "' and " + strFieldName2 + "='" + strData2 + "'";
            SqlCommand vmcmd = new SqlCommand(_sql, vmCon);
            vmCon.Open();
            int _Counts = Convert.ToInt32(vmcmd.ExecuteScalar());
            vmCon.Close();
            return _Counts;
        }

        public int ChkRecordsBetween(string strTblName, string strFieldName, string strData, string strData1)
        {
            SWOTCommon SW = new SWOTCommon();
            SqlConnection vmCon = SW.SwotConnection();
            string _sql = "select count(*) Counts from " + strTblName + " where " + strFieldName + " Between '" + strData + "' and '" + strData1 + "'";
            SqlCommand vmcmd = new SqlCommand(_sql, vmCon);
            vmCon.Open();
            int _Counts = Convert.ToInt32(vmcmd.ExecuteScalar());
            vmCon.Close();
            return _Counts;
        }

        //public void SWRowHeaderNoComp(C1.Win.C1FlexGrid.C1FlexGrid GV)
        //{
        //    if (GV.Rows.Count != 0)
        //    {
        //        for (int y = 0; y < GV.Rows.Count - 1; y++)
        //        {
        //            GV[y + 1, 0] = "" + Convert.ToString(y + 1) + "";
        //        }
        //    }
        //}


        public void SWRowHeaderNocomp(C1.Win.C1FlexGrid.C1FlexGrid gv)
        {
            if (gv.Rows.Count != 0)
            {
                for (int y = 0; y < gv.Rows.Count - 1; y++)
                {
                    gv[y + 1, 0] = "" + Convert.ToString(y + 1) + "";
                }
            }
        }


        public void SWRowHeaderNoComp(C1.Win.C1FlexGrid.C1FlexGrid GV)
        {
            if (GV.Rows.Count != 0)
            {
                for (int y = 0; y < GV.Rows.Count - 1; y++)
                {
                    GV[y + 1, 0] = "" + Convert.ToString(y + 1) + "";
                }
            }
        }


        public void SWExecuteQuery(string Qry)
        {
            SqlConnection con;
            SqlCommand cmd;
            SqlDataReader dr;
            con = SwotConnection();
            con.Open();
            cmd = new SqlCommand(Qry, con);
            dr = cmd.ExecuteReader();
            dr.Close();
            con.Close();

        }

        public void C1RowDelete(C1.Win.C1FlexGrid.C1FlexGrid GV)
        {
            if ((GV.Rows.Count - GV.Rows.Fixed) > 1)
            {
                if (MessageBox.Show("Do you want to Delete the Row?", strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    GV.Rows.Remove(GV.RowSel);
                }
                else
                {
                    return;
                }
            }
            else if ((GV.Rows.Count - GV.Rows.Fixed) == 1)
            {
                if (MessageBox.Show("Do you want to Clear the Row?", strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                {

                    GV.Rows.Count = GV.Rows.Fixed;
                    GV.Rows.Count = 2;

                }
                else
                {
                    return;
                }
            }




        }
        public void C1RowInsert(C1.Win.C1FlexGrid.C1FlexGrid GV)
        {
            if (SWFlxGridValidate(GV))
            {
                GV.Rows.Insert(GV.RowSel + 1);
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
                                    if (IsNumeric(Convert.ToString(Grd[i, j])) && Convert.ToDouble(Grd[i, j]) != 0.00)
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
                                    if (IsNumeric(Convert.ToString(Grd[i, j])))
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
                                    if (IsDateNew(Convert.ToDateTime(Grd[i, j]).ToString()) && Convert.ToString(Grd[i, j]) != "")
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
                                    if (IsDateNew(Convert.ToString(Grd[i, j])))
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
                            MessageBox.Show(Grd.Cols[j].Caption + " should not be empty", strCompanyName);
                            valids = false;
                            Grd.Focus();
                            // Grd.ColSel = Convert.ToInt32(Grd.Cols[j]);
                            Grd.Select(i, j);


                            goto retval;
                        }
                    }
                }
                //retval:sw
                //return valids;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        retval:
            return valids;
        }

        public bool SWFlxGridValidate2(C1FlexGrid Grd)
        {
            bool valids = true;
            try
            {
                int i = 2;
                int j = 0;
                string tags = null;
                string tags1 = null;
                bool flags = false;

                for (i = 2; i <= Grd.Rows.Count - 1; i++)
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
                                    if (IsNumeric(Convert.ToString(Grd[i, j])) && Convert.ToDouble(Grd[i, j]) != 0.00)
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
                                    if (IsNumeric(Convert.ToString(Grd[i, j])))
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
                                    if (IsDateNew(Convert.ToDateTime(Grd[i, j]).ToString()) && Convert.ToString(Grd[i, j]) != "")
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
                                    if (IsDateNew(Convert.ToString(Grd[i, j])))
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
                            MessageBox.Show(Grd.Cols[j].Caption + " should not be empty", strCompanyName);
                            valids = false;
                            Grd.Focus();
                            // Grd.ColSel = Convert.ToInt32(Grd.Cols[j]);
                            Grd.Select(i, j);


                            goto retval;
                        }
                    }
                }
                //retval:sw
                //return valids;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        retval:
            return valids;
        }

        public void SWFlexLastColRowGen(C1FlexGrid GV, int ColIndex, int keycode)
        {
            int CurrenrRow = GV.RowSel;
            int CurrentCol = GV.ColSel;
            int RowCount = GV.Rows.Count;
            int ColCount = GV.Cols.Count;

            if (keycode == 13)
            {
            ColumnPlus:
                if (CurrentCol == ColCount - 1)
                {
                    if (RowCount == CurrenrRow + 1)
                    {
                        if (SWFlxGridValidate(GV))
                        {
                            GV.Rows.Add();
                            //Add row and move to next row

                            RowCount = GV.Rows.Count;
                            if (GV.RowSel == RowCount - 1)
                            {

                                if (GV.Cols[GV.RowSel].Visible == true)
                                {
                                    GV.Select(GV.RowSel, GV.RowSel);
                                    // GV.ColSel = GV.RowSel;
                                }
                            }
                            else
                            {
                                int i = 1;
                            ColumnPlus1:
                                GV.RowSel = RowCount - 1;
                                if (GV.Cols[i].Visible == true)
                                {
                                    GV.Select(GV.RowSel, i);
                                }
                                else
                                {
                                    i++;
                                    goto ColumnPlus1;
                                }
                                // GV.ColSel = GV.RowSel + 1;
                            }

                        }
                    }
                    else
                    {
                        //Move to next row without Add
                        if (SWFlxGridValidate(GV))
                        {
                            GV.Select(GV.RowSel + 1, GV.ColSel);
                            //   GV.ColSel = GV.RowSel + 1;
                        }

                    }
                }
                else
                {
                    //Move to Next cell
                    if (GV.Cols[CurrentCol + 1].Visible == false)
                    {
                        CurrentCol = CurrentCol + 1;
                        goto ColumnPlus;
                    }
                    else
                    {
                        GV.Select(GV.RowSel, CurrentCol + 1);
                        //GV.ColSel = GV.ColSel + 1;
                    }
                }
                //F1 Key Press for 1st Row
            }
            else if (keycode == 112)
            {
                if (GV.Rows[GV.RowSel].IsNew)
                {
                    GV.Rows.Add();
                    RowCount = GV.Rows.Count;
                    if (GV.ColSel == RowCount - 1)
                    {
                        GV.ColSel = GV.RowSel - 1;
                    }
                    else
                    {
                        GV.ColSel = GV.RowSel + 1;
                    }
                }
            }
        }

        public void SWFlexLastColRowGen2(C1FlexGrid GV, int ColIndex, int keycode)
        {
            int CurrenrRow = GV.RowSel;
            int CurrentCol = GV.ColSel;
            int RowCount = GV.Rows.Count;
            int ColCount = GV.Cols.Count;

            if (keycode == 13)
            {
            ColumnPlus:
                if (CurrentCol == ColCount - 1)
                {
                    if (RowCount == CurrenrRow + 1)
                    {
                        if (SWFlxGridValidate2(GV))
                        {
                            GV.Rows.Add();
                            //Add row and move to next row

                            RowCount = GV.Rows.Count;
                            if (GV.RowSel == RowCount - 1)
                            {

                                if (GV.Cols[GV.RowSel].Visible == true)
                                {
                                    GV.Select(GV.RowSel, GV.RowSel);
                                    // GV.ColSel = GV.RowSel;
                                }
                            }
                            else
                            {
                                int i = 1;
                            ColumnPlus1:
                                GV.RowSel = RowCount - 1;
                                if (GV.Cols[i].Visible == true)
                                {
                                    GV.Select(GV.RowSel, i);
                                }
                                else
                                {
                                    i++;
                                    goto ColumnPlus1;
                                }
                                // GV.ColSel = GV.RowSel + 1;
                            }

                        }
                    }
                    else
                    {
                        //Move to next row without Add
                        if (SWFlxGridValidate2(GV))
                        {
                            GV.Select(GV.RowSel + 1, GV.ColSel);
                            //   GV.ColSel = GV.RowSel + 1;
                        }

                    }
                }
                else
                {
                    //Move to Next cell
                    if (GV.Cols[CurrentCol + 1].Visible == false)
                    {
                        CurrentCol = CurrentCol + 1;
                        goto ColumnPlus;
                    }
                    else
                    {
                        GV.Select(GV.RowSel, CurrentCol + 1);
                        //GV.ColSel = GV.ColSel + 1;
                    }
                }
                //F1 Key Press for 1st Row
            }
            else if (keycode == 112)
            {
                if (GV.Rows[GV.RowSel].IsNew)
                {
                    GV.Rows.Add();
                    RowCount = GV.Rows.Count;
                    if (GV.ColSel == RowCount - 1)
                    {
                        GV.ColSel = GV.RowSel - 1;
                    }
                    else
                    {
                        GV.ColSel = GV.RowSel + 1;
                    }
                }
            }
        }
        public void AccyearValidation(TextBox FromDate, TextBox Todate, DateTimePicker fromDP, DateTimePicker ToDP)
        {

            FromDate.Text = "01/04/" + Convert.ToString(AccountYear().ToString().Substring(0, 4));
            Todate.Text = SWDateNow().ToString("dd/MM/yyyy");
            if (SWValidateDate(Convert.ToDateTime(Todate.Text).ToString("MM/dd/yyyy")) == false)
            {
                Todate.Text = "31/03/" + AccountYear().Substring(5, 4);
            }
            //fromDP.MaxDate = new DateTime(Convert.ToInt32(AccountYear().ToString().Substring(5, 4)), 03, 31);
            //ToDP.MaxDate = new DateTime(Convert.ToInt32(AccountYear().ToString().Substring(5, 4)), 03, 31);
            //fromDP.MinDate = new DateTime(Convert.ToInt32(AccountYear().ToString().Substring(0, 4)), 04, 01);
            //ToDP.MinDate = new DateTime(Convert.ToInt32(AccountYear().ToString().Substring(0, 4)), 04, 01);

        }


        public void DatePickerValidation(DateTimePicker DP)
        {
            DP.MaxDate = new DateTime(Convert.ToInt32(AccountYear().ToString().Substring(5, 4)), 03, 31);
            DP.MinDate = new DateTime(Convert.ToInt32(AccountYear().ToString().Substring(0, 4)), 04, 01);
        }

        public void SetFunctionalrights(String ModuleName, String ScreenName)
        {
            if (MdlAuto.StrUserName != "SWOT" && MdlAuto.StrUserName != "ADMIN" && MdlAuto.StrUserName != "BA")
            {
                DataTable Dt = new DataTable();
                Blayer BL = new Blayer();
                Dt = BL.SelectUserRoleMaster1(MdlAuto.StrUserName, "ScreenFunctionRights", "", "", ModuleName, ScreenName);
                int Temp = Convert.ToInt16(Dt.Rows[0]["Add1"]);
                if (Temp == 0)
                {
                    MdlAuto.StrAdd = "0";
                }
                else
                {
                    MdlAuto.StrAdd = "1";
                }

                int Temp1 = Convert.ToInt16(Dt.Rows[0]["Edit1"]);
                if (Temp1 == 0)
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }

                int Temp2 = Convert.ToInt16(Dt.Rows[0]["Delete1"]);
                if (Temp2 == 0)
                {
                    MdlAuto.StrDelete = "0";
                }
                else
                {
                    MdlAuto.StrDelete = "1";
                }
                int Temp3 = Convert.ToInt16(Dt.Rows[0]["View1"]);
                if (Temp3 == 0)
                {
                    MdlAuto.StrView = "0";
                }
                else
                {
                    MdlAuto.StrView = "1";
                }
            }
            else if (MdlAuto.StrUserName == "SWOT" || MdlAuto.StrUserName == "ADMIN" || MdlAuto.StrUserName == "BA")
            {
                MdlAuto.StrAdd = "1";
                MdlAuto.StrView = "1";
                MdlAuto.StrUpate = "1";
                MdlAuto.StrDelete = "1";
            }
        }


        public void SplitbuttonVisibleFalse(C1.Win.C1Ribbon.RibbonSplitButton CurrentSplitButton)
        {
            CurrentSplitButton.Visible = false;
            for (int k = 0; k <= CurrentSplitButton.Items.Count - 1; k++)
            {
                CurrentSplitButton.Items[k].Visible = false;
            }
        }

        public void SplitbuttonVisibleTrue(C1.Win.C1Ribbon.RibbonSplitButton CurrentSplitButton, DataTable Dt)
        {
            for (int k = 0; k <= CurrentSplitButton.Items.Count - 1; k++)
            {
                string TagValue = Convert.ToString(CurrentSplitButton.Items[k].Tag);
                bool exists = Dt.AsEnumerable().Where(d => d.Field<string>("ScreenName").Equals(TagValue)).Count() > 0;
                if (exists)
                {
                    CurrentSplitButton.Visible = true;
                    CurrentSplitButton.Items[k].Visible = true;
                }
            }
        }

        public void SWGetUserLocation(string userName, TextBox locationCode, TextBox locationName)
        {
            SWOTCommon SW = new SWOTCommon();
            SqlDataReader dr;
            SqlConnection vmCon = SW.SwotConnection();
            string _sql = "SELECT A.WorkingLocation, C.LocationName FROM Tbl_EmployeeMaster A INNER JOIN Tbl_LoginDetails B ON A.EmployeeCode = B.EmployeeCode INNER JOIN Tbl_Location C ON A.LocationCode = C.LocationCode AND B.UserName = '" + userName + "'";
            SqlCommand vmcmd = new SqlCommand(_sql, vmCon);
            vmCon.Open();
            dr = vmcmd.ExecuteReader();
            while (dr.Read())
            {
                locationCode.Text = (dr["WorkingLocation"]).ToString();
                locationName.Text = Convert.ToString(dr["LocationName"].ToString());
            }
            dr.Close();
            vmCon.Close();

        }


        public int CurrentJCNo(string strAccYear)
        {
            SqlConnection con;
            SqlCommand cmd;
            SqlDataReader dr;
            string Qry = "";
            int JcNo = 0;
            con = SwotConnection();
            con.Open();
            Qry = "select *  from Tbl_JcCalendar where  AccYear='" + strAccYear + "'  and  GETDATE() Between FromDate and  ToDate";
            cmd = new SqlCommand(Qry, con);
            dr = cmd.ExecuteReader();

            if (dr.Read())
            {
                JcNo = Convert.ToInt16(dr["JcNo"]);
            }

            dr.Close();
            con.Close();
            return JcNo;

        }

        public DateTime GetJCStartDate(int StDt, int EndDt)
        {
            SWOTCommon SW = new SWOTCommon();
            SqlConnection vmCon = SW.SwotConnection();
            string sql = "";
            if (StDt == 1)
            {
                sql = "select FromDate  from Tbl_JcCalendar where  AccYear='" + MdlAuto.StrAccYear + "'  and  GETDATE() Between FromDate and  ToDate";
            }
            else
            {
                sql = "select ToDate  from Tbl_JcCalendar where  AccYear='" + MdlAuto.StrAccYear + "'  and  GETDATE() Between FromDate and  ToDate";
            }
            SqlCommand vmcmd = new SqlCommand(sql, vmCon);
            vmCon.Open();
            DateTime ServerDate = Convert.ToDateTime(vmcmd.ExecuteScalar());
            vmCon.Close();
            return ServerDate;
        }
        public bool SWFlexGridCheckReaptedTwo(C1FlexGrid Grd, string strdata, string strdata1, int intcolumn1, int intcolumn2)
        {
            bool retchk = true;
            int i = 0;
            int j = 0;
            j = Grd.Rows.Count;

            if (j > 1)
            {
                for (i = 0; i <= j - 1; i++)
                {
                    if (strdata == Convert.ToString(Grd[i, intcolumn1]))
                    {
                        if (strdata1 == Convert.ToString(Grd[i, intcolumn2]))
                        {
                            retchk = false;
                            break;
                        }
                    }
                }
            }
            return retchk;
        }

        public void TapChangeEvent(TabControl Control, KeyEventArgs e)
        {
            if (e.Alt && e.KeyCode == Keys.A)
            {
                Control.SelectedIndex = 0;
            }
            else if (e.Alt && e.KeyCode == Keys.E)
            {
                Control.SelectedIndex = 1;
            }

        }

        public string SWGet_SumQtyThree(string S_Name, string Tbl_Name, string ConFild, string Cond, string ConFild1, string Cond1, string ConFild2, string Cond2)
        {
            SqlConnection con;
            SqlCommand cmd;
            SqlDataReader dr;
            string qry = null;
            code1 = "";
            con = SwotConnection();
            con.Open();
            qry = "Select Sum(" + S_Name + ") from " + Tbl_Name + " where " + ConFild + "='" + Cond + "' and  " + ConFild1 + "='" + Cond1 + "' and " + ConFild2 + "='" + Cond2 + "'";
            cmd = new SqlCommand(qry, con);
            dr = cmd.ExecuteReader();
            if (dr.Read())
            {
                code1 = dr[0].ToString();
            }
            if (code1 == null || code1 == "")
            {
                code1 = "0.00";
            }
            dr.Close();
            con.Close();
            return code1;
        }
        public void CopyAndPaste(System.Windows.Forms.DataGridView GV, KeyEventArgs e)
        {

            if (e.Control && e.KeyCode == Keys.C)
            {
                DataObject d = GV.GetClipboardContent();
                Clipboard.SetDataObject(d);
                e.Handled = true;
                count = 0;
            }
            else if (e.Control && e.KeyCode == Keys.V)
            {
                if (count == 0)
                {

                    string CopiedContent = Clipboard.GetText();
                    string[] Lines = CopiedContent.Split('\n');
                    int StartingRow = GV.CurrentCell.RowIndex;
                    int StartingColumn = GV.CurrentCell.ColumnIndex;
                    foreach (var line in Lines)
                    {
                        if (StartingRow <= (GV.Rows.Count - 1))
                        {
                            string[] cells = line.Split('\t');
                            int ColumnIndex = StartingColumn;
                            for (int i = 0; i < cells.Length && ColumnIndex <= (GV.Columns.Count - 1); i++)
                            {
                                GV[ColumnIndex++, StartingRow].Value = cells[i];
                            }
                            StartingRow++;
                        }
                    }
                }
                else
                {
                    Clipboard.Clear();
                    return;
                }
            }
        }
        public void CopyAndPasteErrorHandle(object sender, System.Windows.Forms.DataGridView GV, DataGridViewDataErrorEventArgs anError)
        {
            if (count == 0)
            {
                count = 1;
                if (anError.Context == DataGridViewDataErrorContexts.Commit)
                {
                    count = 1;
                    MessageBox.Show("Commit error");
                    return;

                }
                else if (anError.Context == DataGridViewDataErrorContexts.CurrentCellChange)
                {
                    count = 1;
                    MessageBox.Show("Cell change");
                    return;

                }
                else if (anError.Context == DataGridViewDataErrorContexts.Parsing)
                {
                    count = 1;

                    MessageBox.Show("parsing error");
                    count = 1;
                    return;
                }
                else if (anError.Context == DataGridViewDataErrorContexts.LeaveControl)
                {
                    MessageBox.Show("leave control error");
                    count = 1;
                    return;
                }

                else if ((anError.Exception) is ConstraintException)
                {
                    DataGridView view = (DataGridView)sender;
                    view.Rows[anError.RowIndex].ErrorText = "an error";
                    view.Rows[anError.RowIndex].Cells[anError.ColumnIndex].ErrorText = "an error";
                    count = 1;
                    anError.ThrowException = false;
                }
                else
                {
                    MessageBox.Show("Error happened " + anError.Context.ToString());
                    count = 1;
                    return;

                }
            }
        }


        public void MaterialWeightCalculation(string MaterialCode, double Density, string Length, string Width, string Thickness, out double Weight)
        {
            Weight = 0.00;
            string MaterialShape = SWGet_Name("ItemShape", "Tbl_ItemHd", "ItemCode", MaterialCode);
            switch (MaterialShape)
            {
                case "Solid Round":
                    Weight = Convert.ToDouble(Math.Round(((3.14 * Convert.ToDouble(Length) * Convert.ToDouble(Width) * Convert.ToDouble(Width) * Convert.ToDouble(Density)) / 4) / 1000000, 3));
                       

                    //Weight = Convert.ToDouble(Math.Round(((3.14 * ((Math.Pow(Convert.ToDouble(Length), 2)) / 4) * Convert.ToDouble(Width)) / 1000000) * Convert.ToDouble(Density), 3));
                    break;

                case "Perforated Sheet":
                    Density = 4.58;
                    Weight = (Convert.ToDouble(Length) * Convert.ToDouble(Width) * Convert.ToDouble(Thickness) * Convert.ToDouble(Density)) / 1000000;
                    Weight = Math.Round(Weight, 3);
                    break;

                case "Sheet/Plate/Flat":
                case "Square Bar":
                case "Square Tube":
                    if (Density == 0.00)
                    {
                        Density = 7.85;
                    }

                    Weight = (Convert.ToDouble(Length) * Convert.ToDouble(Width) * Convert.ToDouble(Thickness) * Convert.ToDouble(Density)) / 1000000;
                    Weight = Math.Round(Weight, 5);
                  
                    break;
                case "Round Tube":
                    Weight = Convert.ToDouble(Math.Round((Convert.ToDouble(Convert.ToString(Math.Round((Convert.ToDouble(Width) - Convert.ToDouble(Thickness)) * (Convert.ToDouble(Thickness) * 0.024653), 3))) * Convert.ToDouble(Length)) / 1000, 3));
                    break;

                case "Rectangular Tube":
                    int L = 0;
                    int B = 0;
                    if (Width.IndexOf('X') > 0)
                    {
                        L = Convert.ToInt32(Width.Substring(1, Width.IndexOf('X') - 1));
                        B = Convert.ToInt32(Width.Substring(Width.IndexOf('X') + 1, Width.Length));
                    }
                    string WtMtr = Convert.ToString(Math.Round(((2 * (L + B) / 3.14) - Convert.ToDouble(Thickness)) * Convert.ToDouble(Thickness) * 0.024653, 3));
                    Weight = Convert.ToDouble(Math.Round((Convert.ToDouble(WtMtr) * Convert.ToDouble(Length)) / 1000, 3));
                   
                    break;
                case "Angles":
                    Weight = Convert.ToDouble(Math.Round((Convert.ToDouble(Length) * Convert.ToDouble(Length) * Convert.ToDouble(Width)) * Convert.ToDouble(Density) / 1000000, 3));
                    break;

                case "Profilling Component":
                case "Roll/Coil":
                    string Pro = SWGet_Name("WeightQty", "Tbl_ItemHd", "ItemCode", MaterialCode);
                    if (Convert.ToString(Pro) == "")
                    {
                        Weight = 0.00;
                    }
                    else
                    {
                        Weight = Convert.ToDouble(Pro);
                    }
                    break;
            }
        }
        public string SWUpdate(string Tbl_Name, string ConFild, string Cond)
        {
            SqlConnection con;
         
         
            con = SwotConnection();
            con.Open();

            string sql = null;
            SqlCommand cmd = new SqlCommand();
            cmd.Connection = con;
            cmd.CommandText = "Update " + Tbl_Name + " Set " + ConFild + "='" + Cond + "'";
            cmd.CommandType = CommandType.Text;
            cmd.ExecuteNonQuery();

            return sql;
        }

        public void SWRowHeaderNoComp1(C1.Win.C1FlexGrid.C1FlexGrid GV)
        {
            if (GV.Rows.Count != 0)
            {
                for (int y = 1; y < GV.Rows.Count - 1; y++)
                {
                    GV[y + 1, 0] = "" + Convert.ToString(y + 1) + "";
                }
            }
        }
    }
}
    
