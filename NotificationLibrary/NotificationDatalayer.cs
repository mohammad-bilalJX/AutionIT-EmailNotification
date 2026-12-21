using System;
using System.Net;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Threading.Tasks;
using System.Data;
using System.Data.SqlClient;
using System.Configuration;
using System.Linq;
using System.Security.Cryptography.X509Certificates;
using OfficeOpenXml;
using OfficeOpenXml.Style;
using OfficeOpenXml.Drawing.Chart;


namespace NotificationLibrary
{
    class NotificationDatalayer
    {
        string connectionString = "";

        int ColCount = 0;
        int NextMonthFirstRow = 0;
        public NotificationDatalayer()
        {
            connectionString = ConfigurationManager.AppSettings["ConnectionString"];

        }

        public DataSet GetAuctionForNotification(NotificationType objNotificationType)
        {
            DataSet ds = new DataSet();
            using (SqlConnection con = new SqlConnection(connectionString))
            {

                //SqlCommand cm = new SqlCommand("GetAuctionDetailsForNotification", con);
                SqlCommand cm = new SqlCommand("GetAuctionDetailsForNotification", con);

                cm.CommandType = CommandType.StoredProcedure;
                cm.CommandTimeout = 400;
                cm.Parameters.Add("@NotificationType", SqlDbType.BigInt).Value = (int)objNotificationType;
                SqlDataAdapter ad = new SqlDataAdapter(cm);
                ad.Fill(ds);
            }
            return ds;
        }

        public DataSet GetPaymentNotificationData(bool IsForNewBuyer)
        {
            DataSet ds = new DataSet();
            using (SqlConnection con = new SqlConnection(connectionString))
            {

                SqlCommand cm = new SqlCommand("usp_GetPaymentLinkBuyerDetails", con);
                cm.CommandType = CommandType.StoredProcedure;
                cm.CommandTimeout = 400;
                cm.Parameters.Add("@IsForNewBuyer", SqlDbType.Bit).Value = IsForNewBuyer;
                SqlDataAdapter ad = new SqlDataAdapter(cm);
                ad.Fill(ds);
            }
            return ds;
        }

        public bool GetErrorLogRepetitiveStatus(int auctionId, int NotificationId, int userId, string parm = "notification")
        {
            bool IsError = false;
            using (SqlConnection con = new SqlConnection(connectionString))
            {
                DataTable dt = new DataTable();
                SqlCommand cm = new SqlCommand("Usp_GetNotificationErrorStatus", con);
                cm.CommandType = CommandType.StoredProcedure;
                cm.Parameters.Add("@parm", SqlDbType.VarChar).Value = parm;
                cm.Parameters.Add("@auctionId", SqlDbType.Int).Value = auctionId;
                cm.Parameters.Add("@notificationId", SqlDbType.Int).Value = NotificationId;
                cm.Parameters.Add("@userId", SqlDbType.Int).Value = userId;
                SqlDataAdapter ad = new SqlDataAdapter(cm);
                ad.Fill(dt);
                if (dt != null && dt.Rows.Count > 0)
                    IsError = Convert.ToBoolean(dt.Rows[0]["IsError"]);
            }
            return IsError;
        }


        public void AddUpdateNotificationLog(int AuctionId, int NotificationId, string UserId, bool IsSentEmail, bool IsSentSms, string ToEmailId, string CCEmailId, string BCC, bool IsError = false, string LotIds = "", string iteamId = "", string EmailMessage = "")
        {
            using (SqlConnection cn = new SqlConnection(connectionString))
            {
                if (cn.State == ConnectionState.Closed)
                    cn.Open();
                SqlCommand cm = new SqlCommand("AddUpdateNotificationLog", cn);
                cm.CommandType = CommandType.StoredProcedure;
                cm.Parameters.Add("@AuctionId", SqlDbType.BigInt).Value = AuctionId;
                cm.Parameters.Add("@NotificationId", SqlDbType.BigInt).Value = NotificationId;
                cm.Parameters.Add("@UserId", SqlDbType.VarChar).Value = UserId;
                cm.Parameters.Add("@IsSentEmail", SqlDbType.Bit).Value = IsSentEmail;
                cm.Parameters.Add("@IsSentSms", SqlDbType.Bit).Value = IsSentSms;
                cm.Parameters.Add("@ToEmailId", SqlDbType.VarChar).Value = ToEmailId;
                cm.Parameters.Add("@CCEmailId", SqlDbType.VarChar).Value = CCEmailId;
                cm.Parameters.Add("@BCC", SqlDbType.VarChar).Value = BCC;
                cm.Parameters.Add("@IsError", SqlDbType.Bit).Value = IsError;
                cm.Parameters.Add("@LotIds", SqlDbType.VarChar).Value = LotIds;
                cm.Parameters.Add("@ItemIds", SqlDbType.VarChar).Value = iteamId;
                cm.Parameters.Add("@EmailMessage", SqlDbType.VarChar).Value = EmailMessage;
                cm.ExecuteNonQuery();
            }

        }

        public string GetTrakingImage(int auctionId, int userId, int bidderId, int notificationTypeId, string EmailId)
        {
            string guidout = "";
            using (SqlConnection cn = new SqlConnection(connectionString))
            {
                if (cn.State == ConnectionState.Closed)
                    cn.Open();
                SqlCommand cm = new SqlCommand("usp_BeaconEmailTracking", cn);
                cm.CommandType = CommandType.StoredProcedure;
                cm.Parameters.Add("@param", SqlDbType.VarChar).Value = "add";
                cm.Parameters.Add("@auctionId", SqlDbType.Int).Value = auctionId;
                cm.Parameters.Add("@userId", SqlDbType.Int).Value = userId;
                cm.Parameters.Add("@bidderId", SqlDbType.Int).Value = bidderId;
                cm.Parameters.Add("@notificationTypeId", SqlDbType.Int).Value = notificationTypeId;
                cm.Parameters.Add("@EmailId", SqlDbType.VarChar).Value = EmailId;
                cm.Parameters.Add("@guidout", SqlDbType.Char, 32).Direction = ParameterDirection.Output;
                // read output value from @NewId

                cm.ExecuteNonQuery();

                guidout = cm.Parameters["@guidout"].Value.ToString();

                //string temppixelSrc = @"http://103.239.139.235:8082/" + guidout + ".gif";
                string temppixelSrc = @"http://206.1.13.88:8082/" + guidout + ".gif";

                guidout = " <br> <img src='" + temppixelSrc + "' alt=''>";
            }
            return guidout;
        }

        public void UpdateCatalogNotification(string NotificationCatalogIds)
        {
            using (SqlConnection cn = new SqlConnection(connectionString))
            {
                if (cn.State == ConnectionState.Closed)
                    cn.Open();
                SqlCommand cm = new SqlCommand("UpdatecatalogNotification", cn);
                cm.CommandType = CommandType.StoredProcedure;
                cm.Parameters.Add("@NotificationCatalogIds", SqlDbType.VarChar).Value = NotificationCatalogIds;
                cm.ExecuteNonQuery();
            }
        }

        public void UpdateLotConfirmationLogForWhatsApp(int auctionId, int bidderCompId, string fileName, string WhatsAppMobileNumber)
        {
            using (SqlConnection cn = new SqlConnection(connectionString))
            {
                if (cn.State == ConnectionState.Closed)
                    cn.Open();
                SqlCommand cm = new SqlCommand("Proc_AddLotConfirmationLogForWhatsAPP", cn);
                cm.CommandType = CommandType.StoredProcedure;
                cm.Parameters.Add("@param", SqlDbType.VarChar).Value = "add";
                cm.Parameters.Add("@auctionId", SqlDbType.Int).Value = auctionId;
                cm.Parameters.Add("@bidderCompId", SqlDbType.Int).Value = bidderCompId;
                cm.Parameters.Add("@fileName", SqlDbType.VarChar).Value = fileName;
                cm.Parameters.Add("@WhatsAppMobileNumber", SqlDbType.VarChar).Value = WhatsAppMobileNumber;

                cm.ExecuteNonQuery();
            }
        }


        public string SMSCount(ref DataSet ds)
        {
            string s = "";
            //DataSet ds = new DataSet();
            try
            {
                using (SqlConnection connection = new SqlConnection(connectionString))
                {
                    connection.Open();
                    using (SqlCommand cmd = new SqlCommand())
                    {
                        cmd.Connection = connection;
                        cmd.CommandType = CommandType.StoredProcedure;
                        cmd.CommandText = "sp_Get_EmailNotification_Detail";

                        using (SqlDataAdapter da = new SqlDataAdapter(cmd))
                        {
                            da.Fill(ds);
                        }
                    }
                }


                if (ds.Tables.Count > 2)
                {
                    WebClient htpclient = new WebClient();
                    //string baseurl = "http://bulksms.analytixmantra.com/sendsms/checkbalance.php?username=AMjintel&password=welcome1";
                    string baseurl = ds.Tables[2].Rows[0][0].ToString();
                    Stream data = htpclient.OpenRead(baseurl);
                    StreamReader reader = new StreamReader(data);
                    s = reader.ReadToEnd();
                    data.Close();
                    reader.Close();
                }
            }
            catch (Exception ex)
            {
                s = ex.Message;
            }

            return s;
        }


        public bool GenerateExcelFileforMonthlyReport(string filename, string Month, string Year, ref DataSet rDs, ref string msg)
        {
            bool status = true;

            try
            {
                //DataSet ds = new DataSet();
                rDs = GenerateMonthlyReport_ExcelFile(filename, Month, Year);
                //rDs = ds;
            }
            catch (Exception ex)
            {
                status = false;
                msg = ex.Message;
            }

            return status;

        }

        public bool GenerateExcelFileforInactiveBidder(string filename, ref DataSet rDs, ref string msg)
        {
            bool status = true;

            try
            {
                rDs = GenerateInActiveBidderReport_ExcelFile(filename);
            }
            catch (Exception ex)
            {
                status = false;
                msg = ex.Message;
            }

            return status;

        }

        public bool GenerateExcelFileforBidderMonthlyReport(string filename, string Month, string Year, ref DataSet rDs, ref string msg)
        {
            bool status = true;

            try
            {
                rDs = GenerateBidderMonthlyReport_ExcelFile(filename, Month, Year);
            }
            catch (Exception ex)
            {
                status = false;
                msg = ex.Message;
            }

            return status;

        }

        //
        public bool GenerateOpenEmailStatsReport(string filename, string Startdate, string EndDate, ref DataSet rDs, ref string msg)
        {
            bool status = true;

            try
            {

                rDs = GenerateOpenEmailReport(filename, Startdate, EndDate);
            }
            catch (Exception ex)
            {
                status = false;
                msg = ex.Message;
            }

            return status;

        }

        public bool GenerateExcelFileforWeeklyReport(string filename, string Startdate, string EndDate, ref DataSet rDs, ref string msg)
        {
            bool status = true;

            try
            {
                rDs = GenerateReport(filename, Startdate, EndDate);
            }
            catch (Exception ex)
            {
                status = false;
                msg = ex.Message;
            }

            return status;

        }

        public bool GenerateExcelFileforNonJSLRevenueReport(string filename, ref DataSet rDs, ref string msg)
        {
            bool status = true;

            try
            {
                //DataSet ds = new DataSet();
                rDs = GenerateNonJSLRevenueReport(filename);
                //rDs = ds;
            }
            catch (Exception ex)
            {
                status = false;
                msg = ex.Message;
            }

            return status;

        }

        public bool GenerateExcelFileforNonJSLRevenueReportNewLogic(string filename, ref DataSet rDs, ref string msg)
        {
            bool status = true;

            try
            {
                //DataSet ds = new DataSet();
                rDs = GenerateNonJSLRevenueReportNewLogic(filename);
                //rDs = ds;
            }
            catch (Exception ex)
            {
                status = false;
                msg = ex.Message;
            }

            return status;

        }
        private DataSet GenerateNonJSLRevenueReport(string filename)
        {

            if (File.Exists(filename)) File.Delete(filename);
            FileInfo newFile = new FileInfo(filename);
            DataSet ds = new DataSet();

            using (SqlConnection connection = new SqlConnection(connectionString))
            {
                connection.Open();
                SqlParameter param;
                using (SqlCommand cmd = new SqlCommand())
                {
                    cmd.Connection = connection;
                    cmd.CommandType = CommandType.StoredProcedure;
                    cmd.CommandText = "usp_Revenue_Report";
                    cmd.CommandTimeout = 0;
                    param = new SqlParameter("@outmsg", SqlDbType.VarChar, 4000);
                    param.Direction = ParameterDirection.Output;

                    cmd.Parameters.Add(param);

                    using (SqlDataAdapter da = new SqlDataAdapter(cmd))
                    {
                        da.Fill(ds);
                    }

                    string msg = param.Value.ToString();

                    if (msg.ToUpper().Contains("SUCCESS"))
                    {
                        string sheetname = "";


                        if (ds.Tables.Count >= 3)
                        {
                            DataTable dt1;
                            for (int i = ds.Tables.Count - 3; i >= 1; i--)
                            {

                                dt1 = ds.Tables[i - 1];

                                if (i == ds.Tables.Count - 3)
                                {
                                    RevenueDetailExcelSheet(dt1, newFile, "Summary", false);
                                }
                                else if (i % 2 == 0)
                                {
                                    sheetname = dt1.Rows[0][0].ToString();
                                    //Console.WriteLine(sheetname + " at " + i.ToString());

                                }
                                else if (i % 2 == 1)
                                {

                                    RevenueDetailExcelSheet(dt1, newFile, sheetname, true);
                                }
                            }
                        }
                    }
                }
            }

            return ds;
        }
        private DataSet GenerateNonJSLRevenueReportNewLogic(string filename)
        {

            if (File.Exists(filename)) File.Delete(filename);
            FileInfo newFile = new FileInfo(filename);
            DataSet ds = new DataSet();

            using (SqlConnection connection = new SqlConnection(connectionString))
            {
                connection.Open();
                SqlParameter param;
                using (SqlCommand cmd = new SqlCommand())
                {
                    cmd.Connection = connection;
                    cmd.CommandType = CommandType.StoredProcedure;
                    cmd.CommandText = "usp_Revenue_Report_NewLogic";
                    cmd.CommandTimeout = 0;
                    param = new SqlParameter("@outmsg", SqlDbType.VarChar, 4000);
                    param.Direction = ParameterDirection.Output;

                    cmd.Parameters.Add(param);

                    using (SqlDataAdapter da = new SqlDataAdapter(cmd))
                    {
                        da.Fill(ds);
                    }

                    string msg = param.Value.ToString();

                    if (msg.ToUpper().Contains("SUCCESS"))
                    {
                        string sheetname = "";


                        if (ds.Tables.Count >= 3)
                        {
                            DataTable dt1;
                            for (int i = ds.Tables.Count - 3; i >= 1; i--)
                            {

                                dt1 = ds.Tables[i - 1];

                                if (i == ds.Tables.Count - 3)
                                {
                                    RevenueDetailExcelSheet(dt1, newFile, "Summary", false);
                                }
                                else if (i % 2 == 0)
                                {
                                    sheetname = dt1.Rows[0][0].ToString();
                                    //Console.WriteLine(sheetname + " at " + i.ToString());

                                }
                                else if (i % 2 == 1)
                                {

                                    RevenueDetailExcelSheet(dt1, newFile, sheetname, true);
                                }
                            }
                        }
                    }
                }
            }

            return ds;
        }
        public bool GenerateBenchmarkPriceStatus(ref DataSet rDs, ref string msg)
        {
            bool status = true;

            try
            {
                rDs = GetBenchmarkPriceStatus(ref msg);
            }
            catch (Exception ex)
            {
                status = false;
                msg = ex.Message;
            }
            return status;
        }

        private DataSet GetBenchmarkPriceStatus(ref string msg)
        {

            DataSet ds = new DataSet();

            using (SqlConnection connection = new SqlConnection(connectionString))
            {
                connection.Open();
                SqlParameter param;
                using (SqlCommand cmd = new SqlCommand())
                {
                    cmd.Connection = connection;
                    cmd.CommandType = CommandType.StoredProcedure;
                    cmd.CommandText = "usp_BenchmarkMaterialPrice_Status";
                    param = new SqlParameter("@outmsg", SqlDbType.VarChar, 4000);
                    param.Direction = ParameterDirection.Output;

                    cmd.Parameters.Add(param);
                    using (SqlDataAdapter da = new SqlDataAdapter(cmd))
                    {
                        da.Fill(ds);
                    }

                    msg = param.Value.ToString();
                }
            }
            return ds;
        }

        private DataSet GenerateMonthlyReport_ExcelFile(string filename, string Month, string Year)
        {

            if (File.Exists(filename)) File.Delete(filename);
            FileInfo newFile = new FileInfo(filename);
            DataSet ds = new DataSet();

            using (SqlConnection connection = new SqlConnection(connectionString))
            {
                connection.Open();
                SqlParameter param;
                using (SqlCommand cmd = new SqlCommand())
                {
                    cmd.Connection = connection;
                    cmd.CommandType = CommandType.StoredProcedure;
                    cmd.CommandText = "usp_Get_Client_monthly_report";
                    param = new SqlParameter("@Month", SqlDbType.VarChar, 20);
                    param.Value = Month;
                    param.Direction = ParameterDirection.Input;
                    cmd.Parameters.Add(param);

                    param = new SqlParameter("@Year", SqlDbType.VarChar, 20);
                    param.Value = Year;
                    param.Direction = ParameterDirection.Input;
                    cmd.Parameters.Add(param);

                    param = new SqlParameter("@outmsg", SqlDbType.VarChar, 4000);
                    param.Direction = ParameterDirection.Output;

                    cmd.Parameters.Add(param);


                    using (SqlDataAdapter da = new SqlDataAdapter(cmd))
                    {
                        da.Fill(ds);
                    }

                    string sheetname = "";
                    string TypeOfData = "";
                    bool NewSheet = true;

                    if (ds.Tables.Count > 2)
                    {
                        foreach (DataTable dt in ds.Tables)
                        {
                            if (ds.Tables.IndexOf(dt) < ds.Tables.Count - 2)
                            {
                                if (ds.Tables.IndexOf(dt) % 4 == 0)
                                {
                                    sheetname = dt.Rows[0][0].ToString();
                                    NewSheet = true;
                                    TypeOfData = "NewSheetName";
                                }
                                else if (ds.Tables.IndexOf(dt) % 4 == 1)
                                {
                                    NewSheet = false;
                                    TypeOfData = "CurrentMonthData";
                                }

                                else if (ds.Tables.IndexOf(dt) % 4 == 2)
                                {
                                    NewSheet = false;
                                    TypeOfData = "NextMonthData";
                                }
                                else if (ds.Tables.IndexOf(dt) % 4 == 3)
                                {
                                    NewSheet = false;
                                    TypeOfData = "ChartData";
                                }

                                DumpExcelForMonthlyReport(dt, newFile, sheetname, NewSheet, TypeOfData);
                            }
                        }
                    }
                }
            }

            return ds;
        }



        public DataSet GenerateMonthlyReport_ForManojSir(string Month, string Year)
        {

            DataSet ds = new DataSet();
            using (SqlConnection connection = new SqlConnection(connectionString))
            {
                connection.Open();
                SqlParameter param;
                using (SqlCommand cmd = new SqlCommand())
                {
                    cmd.Connection = connection;
                    cmd.CommandType = CommandType.StoredProcedure;
                    cmd.CommandText = "usp_Get_Client_monthly_report_NEWBack";
                    param = new SqlParameter("@Month", SqlDbType.VarChar, 20);
                    param.Value = Month;
                    param.Direction = ParameterDirection.Input;
                    cmd.Parameters.Add(param);

                    param = new SqlParameter("@Year", SqlDbType.VarChar, 20);
                    param.Value = Year;
                    param.Direction = ParameterDirection.Input;
                    cmd.Parameters.Add(param);

                    param = new SqlParameter("@outmsg", SqlDbType.VarChar, 4000);
                    param.Direction = ParameterDirection.Output;

                    cmd.Parameters.Add(param);


                    using (SqlDataAdapter da = new SqlDataAdapter(cmd))
                    {
                        da.Fill(ds);
                    }
                }
            }
            return ds;
        }


        private DataSet GenerateInActiveBidderReport_ExcelFile(string filename)
        {

            if (File.Exists(filename)) File.Delete(filename);
            FileInfo newFile = new FileInfo(filename);
            DataSet ds = new DataSet();

            using (SqlConnection connection = new SqlConnection(connectionString))
            {
                connection.Open();
                SqlParameter param;
                using (SqlCommand cmd = new SqlCommand())
                {
                    cmd.Connection = connection;
                    cmd.CommandType = CommandType.StoredProcedure;
                    cmd.CommandText = "usp_Weekly_Report_For_Not_Active_Buyer_Detail";
                    param = new SqlParameter("@outmsg", SqlDbType.VarChar, 4000);
                    param.Direction = ParameterDirection.Output;

                    cmd.Parameters.Add(param);


                    using (SqlDataAdapter da = new SqlDataAdapter(cmd))
                    {
                        da.Fill(ds);
                    }

                    if (ds.Tables.Count > 4)
                    {
                        DataTable tbl = ds.Tables[0];

                        using (ExcelPackage pck = new ExcelPackage(newFile))
                        {
                            //Create the worksheet
                            ExcelWorksheet ws = pck.Workbook.Worksheets.Add("Data");

                            //Load the datatable into the sheet, starting from cell A1. Print the column names on row 1
                            ws.Cells["A1"].LoadFromDataTable(tbl, true);

                            using (ExcelRange rng = ws.Cells[1, 1, 1, tbl.Columns.Count])
                            {
                                rng.Style.Font.Bold = true;
                                rng.Style.Fill.PatternType = ExcelFillStyle.Solid;                      //Set Pattern for the background to Solid
                                rng.Style.Fill.BackgroundColor.SetColor(Color.FromArgb(79, 129, 189));  //Set color to dark blue
                                rng.Style.Font.Color.SetColor(Color.White);
                                //rng.AutoFitColumns();
                            }

                            using (ExcelRange rng = ws.Cells["B:B"])
                            {
                                rng.Style.Numberformat.Format = "dd-MMM-yyyy";
                            }

                            using (ExcelRange rng = ws.Cells[1, 1, tbl.Rows.Count + 1, tbl.Columns.Count])
                            {
                                rng.AutoFitColumns(20, 75);
                                rng.Style.WrapText = true;
                                rng.Style.Border.Bottom.Style = ExcelBorderStyle.Thin;
                                rng.Style.Border.Top.Style = ExcelBorderStyle.Thin;
                                rng.Style.Border.Left.Style = ExcelBorderStyle.Thin;
                                rng.Style.Border.Right.Style = ExcelBorderStyle.Thin;
                            }

                            DataTable tbl1 = ds.Tables[1];
                            ExcelWorksheet ws1 = pck.Workbook.Worksheets.Add("Never Participated");

                            //Load the datatable into the sheet, starting from cell A1. Print the column names on row 1
                            ws1.Cells["A1"].LoadFromDataTable(tbl1, true);

                            using (ExcelRange rng = ws1.Cells[1, 1, 1, tbl1.Columns.Count])
                            {
                                rng.Style.Font.Bold = true;
                                rng.Style.Fill.PatternType = ExcelFillStyle.Solid;                      //Set Pattern for the background to Solid
                                rng.Style.Fill.BackgroundColor.SetColor(Color.FromArgb(79, 129, 189));  //Set color to dark blue
                                rng.Style.Font.Color.SetColor(Color.White);
                                //rng.AutoFitColumns();
                            }

                            using (ExcelRange rng = ws1.Cells[1, 1, tbl1.Rows.Count + 1, tbl1.Columns.Count])
                            {
                                rng.AutoFitColumns(20, 75);
                                rng.Style.WrapText = true;
                                rng.Style.Border.Bottom.Style = ExcelBorderStyle.Thin;
                                rng.Style.Border.Top.Style = ExcelBorderStyle.Thin;
                                rng.Style.Border.Left.Style = ExcelBorderStyle.Thin;
                                rng.Style.Border.Right.Style = ExcelBorderStyle.Thin;
                            }
                            using (ExcelRange rng = ws1.Cells["G:G"])
                            {
                                rng.Style.Numberformat.Format = "dd-MMM-yyyy";
                            }

                            DataTable tbl2 = ds.Tables[2];
                            ExcelWorksheet ws2 = pck.Workbook.Worksheets.Add("Who Not Attached In 90 Days");

                            //Load the datatable into the sheet, starting from cell A1. Print the column names on row 1
                            ws2.Cells["A1"].LoadFromDataTable(tbl2, true);

                            using (ExcelRange rng = ws2.Cells[1, 1, 1, tbl2.Columns.Count])
                            {
                                rng.Style.Font.Bold = true;
                                rng.Style.Fill.PatternType = ExcelFillStyle.Solid;                      //Set Pattern for the background to Solid
                                rng.Style.Fill.BackgroundColor.SetColor(Color.FromArgb(79, 129, 189));  //Set color to dark blue
                                rng.Style.Font.Color.SetColor(Color.White);
                                //rng.AutoFitColumns();
                            }

                            using (ExcelRange rng = ws2.Cells[1, 1, tbl2.Rows.Count + 1, tbl2.Columns.Count])
                            {
                                rng.AutoFitColumns(20, 75);
                                rng.Style.WrapText = true;
                                rng.Style.Border.Bottom.Style = ExcelBorderStyle.Thin;
                                rng.Style.Border.Top.Style = ExcelBorderStyle.Thin;
                                rng.Style.Border.Left.Style = ExcelBorderStyle.Thin;
                                rng.Style.Border.Right.Style = ExcelBorderStyle.Thin;
                            }
                            using (ExcelRange rng = ws2.Cells["G:G"])
                            {
                                rng.Style.Numberformat.Format = "dd-MMM-yyyy";
                            }
                            pck.Save();
                        }
                    }
                }
            }

            return ds;
        }






        public DataSet GenerateWeeklyCallingReport_ExcelFile(string filename)
        {

            if (File.Exists(filename)) File.Delete(filename);
            FileInfo newFile = new FileInfo(filename);
            DataSet ds = new DataSet();

            using (SqlConnection connection = new SqlConnection(connectionString))
            {
                connection.Open();
                //SqlParameter param;
                using (SqlCommand cmd = new SqlCommand())
                {
                    cmd.Connection = connection;
                    cmd.CommandType = CommandType.StoredProcedure;
                    cmd.CommandText = "usp_Weekly_Report_ForAuctionCallingReport";
                    using (SqlDataAdapter da = new SqlDataAdapter(cmd))
                    {
                        da.Fill(ds);
                    }

                    if (ds.Tables.Count >=5)
                    {
                        DataRow header = ds.Tables[0].Rows[0];
                        DataTable tbl2 = ds.Tables[1];
                        DataTable tbl3 = ds.Tables[2];
                        DataTable tbl4 = ds.Tables[3];
                        DataTable tbl5 = ds.Tables[4];

                        using (ExcelPackage pck = new ExcelPackage(newFile))
                        {
                            //Create the worksheet
                           // ExcelWorksheet ws = pck.Workbook.Worksheets.Add("Summary");

                            //ws.Cells["A6"].LoadFromDataTable(tbl2, false);

                            //ws.Cells[4, 2,4,3].Merge = true;

                            //ws.Cells["B4"].Value = header["LastWeekh"].ToString();
                            //ws.Cells["B5"].Value = "# Suggested";
                            //ws.Cells["C5"].Value = "# Called";
                            
                            
                            //ws.Cells[4, 4,4,5].Merge = true;
                            //ws.Cells["D4"].Value = header["LastWeekh_1"].ToString();
                            //ws.Cells["D5"].Value = "# Suggested";
                            //ws.Cells["E5"].Value = "# Called";

                            
                            //ws.Cells[4, 6, 4, 7].Merge = true;
                            //ws.Cells["F4"].Value = header["LastWeekh_2"].ToString();
                            //ws.Cells["F5"].Value = "# Suggested";
                            //ws.Cells["G5"].Value = "# Called";

                            
                            //ws.Cells[4, 8, 4, 9].Merge = true;
                            //ws.Cells["H4"].Value = header["LastWeekh_3"].ToString();
                            //ws.Cells["H5"].Value = "# Suggested";
                            //ws.Cells["I5"].Value = "# Called";


                            //ws.Cells["A1"].LoadFromDataTable(tbl3, true);

                            //using (ExcelRange rng = ws.Cells[1, 1, 1, tbl3.Columns.Count])
                            //{
                            //    rng.Style.Font.Bold = true;
                            //    rng.Style.Fill.PatternType = ExcelFillStyle.Solid;                      //Set Pattern for the background to Solid
                            //    rng.Style.Fill.BackgroundColor.SetColor(Color.FromArgb(79, 129, 189));  //Set color to dark blue
                            //    rng.Style.Font.Color.SetColor(Color.White);
                            //    //rng.AutoFitColumns();
                            //}

                            //using (ExcelRange rng = ws.Cells[1, 1, tbl3.Rows.Count + 1, tbl3.Columns.Count])
                            //{
                            //    rng.AutoFitColumns();
                            //    //rng.Style.Border.Bottom.Style = ExcelBorderStyle.Thin;
                            //    //rng.Style.Border.Top.Style = ExcelBorderStyle.Thin;
                            //    //rng.Style.Border.Left.Style = ExcelBorderStyle.Thin;
                            //    //rng.Style.Border.Right.Style = ExcelBorderStyle.Thin;
                            //}

                            //using (ExcelRange rng = ws.Cells[tbl.Rows.Count + 1, 1, tbl.Rows.Count + 1, tbl.Columns.Count])
                            //{
                            //    rng.Style.Font.Bold = true;
                            //    rng.Style.Fill.PatternType = ExcelFillStyle.Solid;                      //Set Pattern for the background to Solid
                            //    rng.Style.Fill.BackgroundColor.SetColor(Color.FromArgb(79, 129, 189));  //Set color to dark blue
                            //    rng.Style.Font.Color.SetColor(Color.White);
                            //    //rng.AutoFitColumns();
                            //}


                            ExcelWorksheet Detail = pck.Workbook.Worksheets.Add("Detail");

                            Detail.Cells["A3"].LoadFromDataTable(tbl4, false);

                            Detail.Cells[1, 1, 2, 1].Merge = true;
                            Detail.Cells["A1"].Value = "Auction Number";

                            Detail.Cells[1, 2, 1, 3].Merge = true;
                            Detail.Cells["B1"].Value = "Previously attached buyers";
                            Detail.Cells["B2"].Value = "# Suggested";
                            Detail.Cells["C2"].Value = "# Called";

                            Detail.Cells[1, 4, 1, 5].Merge = true;
                            Detail.Cells["D1"].Value = "Registered buyers";
                            Detail.Cells["D2"].Value = "# Suggested";
                            Detail.Cells["E2"].Value = "# Called";

                            Detail.Cells[1, 6, 1, 7].Merge = true;
                            Detail.Cells["F1"].Value = "Unregistered buyers";
                            Detail.Cells["F2"].Value = "# Suggested";
                            Detail.Cells["G2"].Value = "# Called";

                            using (ExcelRange rng = Detail.Cells[1,1,2, 7])
                            {
                                rng.Style.Font.Bold = true;
                                rng.Style.Fill.PatternType = ExcelFillStyle.Solid;                      //Set Pattern for the background to Solid
                                rng.Style.Fill.BackgroundColor.SetColor(Color.FromArgb(79, 129, 189));  //Set color to dark blue
                                rng.Style.Font.Color.SetColor(Color.White);
                                //rng.AutoFitColumns();
                            }



                            using (ExcelRange rng = Detail.Cells[2, 1, tbl4.Rows.Count + 2, tbl4.Columns.Count])
                            {
                                rng.AutoFitColumns();
                                rng.Style.Border.Bottom.Style = ExcelBorderStyle.Thin;
                                rng.Style.Border.Top.Style = ExcelBorderStyle.Thin;
                                rng.Style.Border.Left.Style = ExcelBorderStyle.Thin;
                                rng.Style.Border.Right.Style = ExcelBorderStyle.Thin;
                            }


                            pck.Save();
                        }
                    }
                }
            }

            return ds;
        }




        private DataSet GenerateBidderMonthlyReport_ExcelFile(string filename, string Month, string Year)
        {

            if (File.Exists(filename)) File.Delete(filename);
            FileInfo newFile = new FileInfo(filename);
            DataSet ds = new DataSet();

            using (SqlConnection connection = new SqlConnection(connectionString))
            {
                connection.Open();
                SqlParameter param;
                using (SqlCommand cmd = new SqlCommand())
                {
                    cmd.Connection = connection;
                    cmd.CommandType = CommandType.StoredProcedure;
                    cmd.CommandText = "usp_Get_Bidder_monthly_report";
                    param = new SqlParameter("@Month", SqlDbType.VarChar, 20);
                    param.Value = Month;
                    param.Direction = ParameterDirection.Input;
                    cmd.Parameters.Add(param);

                    param = new SqlParameter("@Year", SqlDbType.VarChar, 20);
                    param.Value = Year;
                    param.Direction = ParameterDirection.Input;
                    cmd.Parameters.Add(param);

                    param = new SqlParameter("@outmsg", SqlDbType.VarChar, 4000);
                    param.Direction = ParameterDirection.Output;

                    cmd.Parameters.Add(param);


                    using (SqlDataAdapter da = new SqlDataAdapter(cmd))
                    {
                        da.Fill(ds);
                    }

                    if (ds.Tables.Count > 2)
                    {
                        DataTable tbl = ds.Tables[0];

                        using (ExcelPackage pck = new ExcelPackage(newFile))
                        {
                            //Create the worksheet
                            ExcelWorksheet ws = pck.Workbook.Worksheets.Add("Data");

                            //Load the datatable into the sheet, starting from cell A1. Print the column names on row 1
                            ws.Cells["A1"].LoadFromDataTable(tbl, true);

                            using (ExcelRange rng = ws.Cells[1, 1, 1, tbl.Columns.Count])
                            {
                                rng.Style.Font.Bold = true;
                                rng.Style.Fill.PatternType = ExcelFillStyle.Solid;                      //Set Pattern for the background to Solid
                                rng.Style.Fill.BackgroundColor.SetColor(Color.FromArgb(79, 129, 189));  //Set color to dark blue
                                rng.Style.Font.Color.SetColor(Color.White);
                                //rng.AutoFitColumns();
                            }

                            using (ExcelRange rng = ws.Cells[1, 1, tbl.Rows.Count + 1, tbl.Columns.Count])
                            {
                                rng.AutoFitColumns();
                                rng.Style.Border.Bottom.Style = ExcelBorderStyle.Thin;
                                rng.Style.Border.Top.Style = ExcelBorderStyle.Thin;
                                rng.Style.Border.Left.Style = ExcelBorderStyle.Thin;
                                rng.Style.Border.Right.Style = ExcelBorderStyle.Thin;
                            }

                            using (ExcelRange rng = ws.Cells[tbl.Rows.Count + 1, 1, tbl.Rows.Count + 1, tbl.Columns.Count])
                            {
                                rng.Style.Font.Bold = true;
                                rng.Style.Fill.PatternType = ExcelFillStyle.Solid;                      //Set Pattern for the background to Solid
                                rng.Style.Fill.BackgroundColor.SetColor(Color.FromArgb(79, 129, 189));  //Set color to dark blue
                                rng.Style.Font.Color.SetColor(Color.White);
                                //rng.AutoFitColumns();
                            }

                            pck.Save();
                        }
                    }
                }
            }

            return ds;
        }

        private void DumpExcelForMonthlyReport(DataTable tbl, FileInfo filename, string sheetname, bool IsNewSheet, string TypeOfData)
        {
            using (ExcelPackage pck = new ExcelPackage(filename))
            {
                ExcelWorksheet ws;

                if (IsNewSheet)
                {
                    ws = pck.Workbook.Worksheets.Add(sheetname);
                    ColCount = 0;
                }
                else
                {
                    ws = pck.Workbook.Worksheets[sheetname];
                    #region CurrentMonthData
                    if (TypeOfData == "CurrentMonthData")
                    {
                        //Load the datatable into the sheet, starting from cell A1. Print the column names on row 1
                        for (int i = 0; i <= tbl.Columns.Count - 1; i++)
                        {
                            ws.Cells[1, i + 1].Value = tbl.Columns[i].ColumnName;
                        }

                        for (int r = 0; r <= tbl.Rows.Count - 1; r++)
                        {
                            for (int c = 0; c <= tbl.Columns.Count - 1; c++)
                            {
                                if (r > 1 && c > 0)
                                {
                                    ws.Cells[r + 2, c + 1].Value = Double.Parse(tbl.Rows[r][c].ToString());
                                    if (ws.Cells[r + 2, c + 1].Value.ToString() == "")
                                        ws.Cells[r + 2, c + 1].Value = "0";
                                }
                                else
                                {
                                    ws.Cells[r + 2, c + 1].Value = tbl.Rows[r][c];
                                }
                            }
                        }


                        ColCount = tbl.Columns.Count;
                        //Header Row Format
                        using (ExcelRange rng = ws.Cells[1, 1, 3, tbl.Columns.Count])
                        {
                            rng.Style.Font.Bold = true;
                            rng.Style.Fill.PatternType = ExcelFillStyle.Solid;                      //Set Pattern for the background to Solid
                            rng.Style.Fill.BackgroundColor.SetColor(Color.LightGray);//  Color.FromArgb(79, 129, 189));  //Set color to dark blue
                            rng.Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
                        }

                        using (ExcelRange rng = ws.Cells[1, 1, tbl.Rows.Count + 1, tbl.Columns.Count])
                        {
                            rng.Style.Border.Bottom.Style = ExcelBorderStyle.Thin;
                            rng.Style.Border.Top.Style = ExcelBorderStyle.Thin;
                            rng.Style.Border.Left.Style = ExcelBorderStyle.Thin;
                            rng.Style.Border.Right.Style = ExcelBorderStyle.Thin;
                        }

                        if (tbl.Columns.Count > 1)
                        {
                            using (ExcelRange col = ws.Cells[2, 2, 2, tbl.Columns.Count])
                            {
                                col.Style.Numberformat.Format = "dd-mmm-yyyy";
                            }

                            using (ExcelRange rng = ws.Cells[4, 2, 5, tbl.Columns.Count])
                            {

                                rng.Style.Numberformat.Format = "_-* #,##.00_-;-* #,##.00_-;_-* \"-\"??_-;_-@_-";
                            }

                            using (ExcelRange rng = ws.Cells[6, 2, 6, tbl.Columns.Count])
                            {

                                rng.Style.Numberformat.Format = "_-* #,##_-;-* #,##_-;_-* \"-\"??_-;_-@_-";
                            }

                            using (ExcelRange rng = ws.Cells[7, 2, 7, tbl.Columns.Count])
                            {

                                //rng.Style.Numberformat.Format = "##,##,##,##,##0.00";
                                rng.Style.Numberformat.Format = "_-* #,##.00_-;-* #,##.00_-;_-* \"-\"??_-;_-@_-";
                            }


                            using (ExcelRange rng = ws.Cells[8, 2, 10, tbl.Columns.Count])
                            {
                                rng.Style.Numberformat.Format = "_-* #,##_-;-* #,##_-;_-* \"-\"??_-;_-@_-";
                                //rng.Style.Numberformat.Format = "_-$* #,##0.00_-;-$* #,##0.00_-;_-$* \"-\"??_-;_-@_-";
                                //rng.Style.Numberformat.Format = "##";
                            }

                        }

                    }
                    #endregion

                    #region chart
                    else if (TypeOfData == "ChartData")
                    {

                        ws.Cells["A10000"].LoadFromDataTable(tbl, true);
                        using (ExcelRange rng = ws.Cells[10000, 1, 10000 + tbl.Rows.Count, tbl.Columns.Count])
                        {
                            rng.Style.Font.Color.SetColor(Color.White);
                        }

                        //create a new piechart of type Line
                        ExcelLineChart lineChart = ws.Drawings.AddChart("lineChart", eChartType.Line) as ExcelLineChart;

                        //set the title
                        lineChart.Title.Text = "Market Report";

                        //create the ranges for the chart
                        var rangeLabel = ws.Cells[10000, 2, 10000, tbl.Columns.Count];

                        var range1 = ws.Cells["A1:A1"]; // fake initialization

                        for (int i = 0; i <= tbl.Rows.Count - 1; i++)
                        {
                            range1 = ws.Cells[10001 + i, 2, 10001 + i, tbl.Columns.Count];

                            lineChart.Series.Add(range1, rangeLabel);

                            lineChart.Series[i].Header = ws.Cells["A" + (10001 + i).ToString()].Value.ToString();
                        }

                        //position of the legend
                        lineChart.Legend.Position = eLegendPosition.Bottom;

                        //size of the chart
                        lineChart.SetSize(780, 275);

                        //add the chart at cell B11
                        lineChart.SetPosition(11, 0, 0, 50);




                    }
                    #endregion

                    #region NextMonthData
                    else if (TypeOfData == "NextMonthData")
                    {
                        NextMonthFirstRow = 28;
                        //Load the datatable into the sheet, starting from cell A1. Print the column names on row 1
                        ws.Cells["A" + NextMonthFirstRow.ToString()].LoadFromDataTable(tbl, true);

                        if (ColCount < tbl.Columns.Count)
                            ColCount = tbl.Columns.Count;

                        //Header Row Format
                        using (ExcelRange rng = ws.Cells[NextMonthFirstRow, 1, NextMonthFirstRow, tbl.Columns.Count])
                        {
                            rng.Style.Font.Bold = true;
                            rng.Style.Fill.PatternType = ExcelFillStyle.Solid;                      //Set Pattern for the background to Solid
                            rng.Style.Fill.BackgroundColor.SetColor(Color.LightGray);//  Color.FromArgb(79, 129, 189));  //Set color to dark blue

                        }

                        using (ExcelRange rng = ws.Cells[NextMonthFirstRow, 1, tbl.Rows.Count + NextMonthFirstRow, tbl.Columns.Count])
                        {
                            rng.Style.Border.Bottom.Style = ExcelBorderStyle.Thin;
                            rng.Style.Border.Top.Style = ExcelBorderStyle.Thin;
                            rng.Style.Border.Left.Style = ExcelBorderStyle.Thin;
                            rng.Style.Border.Right.Style = ExcelBorderStyle.Thin;
                        }

                        using (ExcelRange col = ws.Cells[NextMonthFirstRow, 1, NextMonthFirstRow + tbl.Rows.Count, tbl.Columns.Count])
                        {
                            col.Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
                        }

                        using (ExcelRange rng = ws.Cells[NextMonthFirstRow, tbl.Columns.Count, NextMonthFirstRow + tbl.Rows.Count, tbl.Columns.Count])
                        {
                            rng.Style.Numberformat.Format = "##,##,##,##,###.00";
                        }


                        using (ExcelRange rng = ws.Cells[1, 1, NextMonthFirstRow + tbl.Rows.Count, ColCount])
                        {
                            rng.AutoFitColumns(50, 50);
                            rng.Style.WrapText = true;
                        }
                    }
                    #endregion
                }

                pck.Save();
            }
        }

        //
        private DataSet GenerateOpenEmailReport(string filename, string Startdate, string EndDate)
        {

            if (File.Exists(filename)) File.Delete(filename);
            FileInfo newFile = new FileInfo(filename);
            DataSet ds = new DataSet();

            using (SqlConnection connection = new SqlConnection(connectionString))
            {
                connection.Open();
                //SqlParameter param;
                using (SqlCommand cmd = new SqlCommand())
                {
                    cmd.Connection = connection;
                    cmd.CommandType = CommandType.StoredProcedure;
                    cmd.CommandText = "usp_OpenRateEmail";
                    //param = new SqlParameter("@Startdate", SqlDbType.VarChar, 20);
                    //param.Value = Startdate;
                    //param.Direction = ParameterDirection.Input;
                    //cmd.Parameters.Add(param);

                    //param = new SqlParameter("@EndDate", SqlDbType.VarChar, 20);
                    //param.Value = EndDate;
                    //param.Direction = ParameterDirection.Input;
                    //cmd.Parameters.Add(param);

                    using (SqlDataAdapter da = new SqlDataAdapter(cmd))
                    {
                        da.Fill(ds);
                    }

                    if (ds.Tables.Count == 4)
                    {
                        DumpOpenEmailExcel(ds.Tables[1], newFile);
                    }
                }
            }

            return ds;
        }

        private DataSet GenerateReport(string filename, string Startdate, string EndDate)
        {

            if (File.Exists(filename)) File.Delete(filename);
            FileInfo newFile = new FileInfo(filename);
            DataSet ds = new DataSet();

            using (SqlConnection connection = new SqlConnection(connectionString))
            {
                connection.Open();
                SqlParameter param;
                using (SqlCommand cmd = new SqlCommand())
                {
                    cmd.Connection = connection;
                    cmd.CommandType = CommandType.StoredProcedure;
                    cmd.CommandText = "sp_Weekly_Report_to_Madhav";
                    param = new SqlParameter("@Startdate", SqlDbType.VarChar, 20);
                    param.Value = Startdate;
                    param.Direction = ParameterDirection.Input;
                    cmd.Parameters.Add(param);

                    param = new SqlParameter("@EndDate", SqlDbType.VarChar, 20);
                    param.Value = EndDate;
                    param.Direction = ParameterDirection.Input;
                    cmd.Parameters.Add(param);

                    using (SqlDataAdapter da = new SqlDataAdapter(cmd))
                    {
                        da.Fill(ds);
                    }

                    string sheetname = "";

                    if (ds.Tables.Count > 2)
                    {
                        foreach (DataTable dt in ds.Tables)
                        {

                            if (ds.Tables.IndexOf(dt) == 0)
                                sheetname = "Client Wise Bidder Count";
                            else if (ds.Tables.IndexOf(dt) == 1)
                                sheetname = "Bidders Added in Last 7 Days";
                            else if (ds.Tables.IndexOf(dt) == 2)
                                sheetname = "Unique Bidder Count";
                            else if (ds.Tables.IndexOf(dt) == 3)
                                sheetname = "List - Client Wise Bidder ";
                            else if (ds.Tables.IndexOf(dt) == 4)
                                sheetname = "List of Client";
                            else if (ds.Tables.IndexOf(dt) == 5)
                                sheetname = "List Of Bidder";

                            //"Sheet" + ds.Tables.IndexOf(dt).ToString()
                            if (ds.Tables.IndexOf(dt) <= 5)
                                DumpExcel(dt, newFile, sheetname, false);

                        }
                    }
                }
            }

            return ds;
        }

        private void RevenueDetailExcelSheet(DataTable tbl, FileInfo filename, string sheetname, bool isDetailReport)
        {
            using (ExcelPackage pck = new ExcelPackage(filename))
            {
                //Create the worksheet
                ExcelWorksheet ws = pck.Workbook.Worksheets.Add(sheetname);

                //Load the datatable into the sheet, starting from cell A1. Print the column names on row 1
                ws.Cells["A1"].LoadFromDataTable(tbl, true);

                //Format the header for column 1-3

                using (ExcelRange rng = ws.Cells[1, 1, 1, tbl.Columns.Count])
                {
                    rng.Style.Font.Bold = true;
                    rng.Style.Fill.PatternType = ExcelFillStyle.Solid;                      //Set Pattern for the background to Solid
                    rng.Style.Fill.BackgroundColor.SetColor(Color.FromArgb(79, 129, 189));  //Set color to dark blue
                    rng.Style.Font.Color.SetColor(Color.White);
                    //rng.AutoFitColumns();
                }

                if (isDetailReport)
                {
                    using (ExcelRange col = ws.Cells["B:B"])
                    {
                        col.Style.Numberformat.Format = "dd/mmm/yyyy";
                    }


                    using (ExcelRange col = ws.Cells["F:G"])
                    {
                        col.Style.Numberformat.Format = "#,##0.00";
                        col.Style.HorizontalAlignment = ExcelHorizontalAlignment.Right;
                    }


                    //ws.Cells["F" + (tbl.Rows.Count + 2).ToString()].Formula = "Sum(F2:F" + (tbl.Rows.Count + 1).ToString() + ")";
                    //ws.Cells["G" + (tbl.Rows.Count + 2).ToString()].Formula = "Sum(G2:G" + (tbl.Rows.Count + 1).ToString() + ")";

                    //using (ExcelRange col = ws.Cells["F"+tbl.Rows.Count+1])
                    //{

                    //    col.Formula = "SUM(F2:F"+tbl.Rows.Count.ToString()+")";
                    //    col.Style.HorizontalAlignment = ExcelHorizontalAlignment.Right;
                    //}

                    using (ExcelRange col = ws.Cells["H:H"])
                    {
                        col.Style.Numberformat.Format = "dd/mmm/yyyy";
                    }

                    using (ExcelRange col = ws.Cells["J:J"])
                    {
                        col.Style.Numberformat.Format = "#,##0.00";
                        col.Style.HorizontalAlignment = ExcelHorizontalAlignment.Right;
                    }

                    using (ExcelRange col = ws.Cells["M:P"])
                    {
                        col.Style.Numberformat.Format = "#,##0.00";
                        col.Style.HorizontalAlignment = ExcelHorizontalAlignment.Right;
                    }

                    //ws.Cells["M" + (tbl.Rows.Count + 2).ToString()].Formula = "Sum(M2:M" + (tbl.Rows.Count + 1).ToString() + ")";
                    //ws.Cells["N" + (tbl.Rows.Count + 2).ToString()].Formula = "Sum(N2:N" + (tbl.Rows.Count + 1).ToString() + ")";
                    //ws.Cells["O" + (tbl.Rows.Count + 2).ToString()].Formula = "Sum(O2:O" + (tbl.Rows.Count + 1).ToString() + ")";
                    //ws.Cells["P" + (tbl.Rows.Count + 2).ToString()].Formula = "Sum(P2:O" + (tbl.Rows.Count + 1).ToString() + ")";

                    using (ExcelRange col = ws.Cells["Q:R"])
                    {
                        col.Style.Numberformat.Format = "dd/mmm/yyyy";
                    }

                    using (ExcelRange col = ws.Cells["U:AC"])
                    {
                        col.Style.Numberformat.Format = "#,##0.00";
                        col.Style.HorizontalAlignment = ExcelHorizontalAlignment.Right;
                    }

                    //ws.Cells["U" + (tbl.Rows.Count + 2).ToString()].Formula = "Sum(U2:U" + (tbl.Rows.Count + 1).ToString() + ")";
                    //ws.Cells["V" + (tbl.Rows.Count + 2).ToString()].Formula = "Sum(V2:V" + (tbl.Rows.Count + 1).ToString() + ")";
                    //ws.Cells["W" + (tbl.Rows.Count + 2).ToString()].Formula = "Sum(W2:W" + (tbl.Rows.Count + 1).ToString() + ")";
                    //ws.Cells["X" + (tbl.Rows.Count + 2).ToString()].Formula = "Sum(X2:X" + (tbl.Rows.Count + 1).ToString() + ")";
                    //ws.Cells["Y" + (tbl.Rows.Count + 2).ToString()].Formula = "Sum(Y2:Y" + (tbl.Rows.Count + 1).ToString() + ")";
                    //ws.Cells["Z" + (tbl.Rows.Count + 2).ToString()].Formula = "Sum(Z2:Z" + (tbl.Rows.Count + 1).ToString() + ")";
                    //ws.Cells["AA" + (tbl.Rows.Count + 2).ToString()].Formula = "Sum(AA2:AA" + (tbl.Rows.Count + 1).ToString() + ")";
                    //ws.Cells["AB" + (tbl.Rows.Count + 2).ToString()].Formula = "Sum(AB2:AB" + (tbl.Rows.Count + 1).ToString() + ")";
                    //ws.Cells["AC" + (tbl.Rows.Count + 2).ToString()].Formula = "Sum(AC2:AC" + (tbl.Rows.Count + 1).ToString() + ")";

                    using (ExcelRange col = ws.Cells["A" + (tbl.Rows.Count + 1).ToString() + ":AC" + (tbl.Rows.Count + 1).ToString()])
                    {
                        col.Style.Font.Bold = true;
                    }

                }
                else
                {

                    //ws.Cells["A" + (tbl.Rows.Count + 2).ToString()].Value = "Total";

                    using (ExcelRange col = ws.Cells["A" + (tbl.Rows.Count + 1).ToString() + ":P" + (tbl.Rows.Count + 1).ToString()])
                    {
                        col.Style.Font.Bold = true;
                    }

                    using (ExcelRange col = ws.Cells["B:P"])
                    {
                        col.Style.Numberformat.Format = "#,##0.00";
                        col.Style.HorizontalAlignment = ExcelHorizontalAlignment.Right;
                    }

                    //ws.Cells["B" + (tbl.Rows.Count + 2).ToString()].Formula = "Sum(B2:B" + (tbl.Rows.Count + 1).ToString() + ")";
                    //ws.Cells["C" + (tbl.Rows.Count + 2).ToString()].Formula = "Sum(C2:C" + (tbl.Rows.Count + 1).ToString() + ")";
                    //ws.Cells["D" + (tbl.Rows.Count + 2).ToString()].Formula = "Sum(D2:D" + (tbl.Rows.Count + 1).ToString() + ")";
                    //ws.Cells["E" + (tbl.Rows.Count + 2).ToString()].Formula = "Sum(E2:E" + (tbl.Rows.Count + 1).ToString() + ")";
                    //ws.Cells["F" + (tbl.Rows.Count + 2).ToString()].Formula = "Sum(F2:F" + (tbl.Rows.Count + 1).ToString() + ")";
                    //ws.Cells["G" + (tbl.Rows.Count + 2).ToString()].Formula = "Sum(G2:G" + (tbl.Rows.Count + 1).ToString() + ")";
                    //ws.Cells["H" + (tbl.Rows.Count + 2).ToString()].Formula = "Sum(H2:H" + (tbl.Rows.Count + 1).ToString() + ")";
                    //ws.Cells["I" + (tbl.Rows.Count + 2).ToString()].Formula = "Sum(I2:I" + (tbl.Rows.Count + 1).ToString() + ")";
                    //ws.Cells["J" + (tbl.Rows.Count + 2).ToString()].Formula = "Sum(J2:J" + (tbl.Rows.Count + 1).ToString() + ")";
                    //ws.Cells["K" + (tbl.Rows.Count + 2).ToString()].Formula = "Sum(K2:K" + (tbl.Rows.Count + 1).ToString() + ")";
                    //ws.Cells["L" + (tbl.Rows.Count + 2).ToString()].Formula = "Sum(L2:L" + (tbl.Rows.Count + 1).ToString() + ")";
                    //ws.Cells["M" + (tbl.Rows.Count + 2).ToString()].Formula = "Sum(M2:M" + (tbl.Rows.Count + 1).ToString() + ")";
                    //ws.Cells["N" + (tbl.Rows.Count + 2).ToString()].Formula = "Sum(N2:N" + (tbl.Rows.Count + 1).ToString() + ")";
                    //ws.Cells["O" + (tbl.Rows.Count + 2).ToString()].Formula = "Sum(O2:O" + (tbl.Rows.Count + 1).ToString() + ")";
                    //ws.Cells["P" + (tbl.Rows.Count + 2).ToString()].Formula = "Sum(P2:P" + (tbl.Rows.Count + 1).ToString() + ")";
                }


                using (ExcelRange rng = ws.Cells[1, 1, tbl.Rows.Count + 1, tbl.Columns.Count])
                {
                    rng.AutoFitColumns();
                    rng.Style.Border.Bottom.Style = ExcelBorderStyle.Thin;
                    rng.Style.Border.Top.Style = ExcelBorderStyle.Thin;
                    rng.Style.Border.Left.Style = ExcelBorderStyle.Thin;
                    rng.Style.Border.Right.Style = ExcelBorderStyle.Thin;
                }

                pck.Save();
            }
        }

        private void DumpOpenEmailExcel(DataTable tbl, FileInfo filename)
        {
            using (ExcelPackage pck = new ExcelPackage(filename))
            {
                //Create the worksheet
                ExcelWorksheet ws = pck.Workbook.Worksheets.Add("Report");

                //Load the datatable into the sheet, starting from cell A1. Print the column names on row 1
                ws.Cells["A1"].LoadFromDataTable(tbl, true);

                //Format the header for column 1-3

                using (ExcelRange rng = ws.Cells[1, 1, 1, tbl.Columns.Count])
                {
                    rng.Style.Font.Bold = true;
                    rng.Style.Fill.PatternType = ExcelFillStyle.Solid;                      //Set Pattern for the background to Solid
                    rng.Style.Fill.BackgroundColor.SetColor(Color.FromArgb(79, 129, 189));  //Set color to dark blue
                    rng.Style.Font.Color.SetColor(Color.White);
                    //rng.AutoFitColumns();
                }

                using (ExcelRange col = ws.Cells[2, 4, 2 + tbl.Rows.Count, 5])
                {
                    col.Style.Numberformat.Format = "###,###";
                    col.Style.HorizontalAlignment = ExcelHorizontalAlignment.Right;
                }

                using (ExcelRange col = ws.Cells[2, 6, 2 + tbl.Rows.Count, 6])
                {
                    col.Style.Numberformat.Format = "0.00";
                    col.Style.HorizontalAlignment = ExcelHorizontalAlignment.Right;
                }
                
                using (ExcelRange rng = ws.Cells[1, 1, tbl.Rows.Count + 1, tbl.Columns.Count])
                {
                    rng.AutoFitColumns();
                    rng.Style.Border.Bottom.Style = ExcelBorderStyle.Thin;
                    rng.Style.Border.Top.Style = ExcelBorderStyle.Thin;
                    rng.Style.Border.Left.Style = ExcelBorderStyle.Thin;
                    rng.Style.Border.Right.Style = ExcelBorderStyle.Thin;
                }
                
                pck.Save();
            }
        }

        private void DumpExcel(DataTable tbl, FileInfo filename, string sheetname, bool setNumeric)
        {
            using (ExcelPackage pck = new ExcelPackage(filename))
            {
                //Create the worksheet
                ExcelWorksheet ws = pck.Workbook.Worksheets.Add(sheetname);

                //Load the datatable into the sheet, starting from cell A1. Print the column names on row 1
                ws.Cells["A1"].LoadFromDataTable(tbl, true);

                //Format the header for column 1-3

                using (ExcelRange rng = ws.Cells[1, 1, 1, tbl.Columns.Count])
                {
                    rng.Style.Font.Bold = true;
                    rng.Style.Fill.PatternType = ExcelFillStyle.Solid;                      //Set Pattern for the background to Solid
                    rng.Style.Fill.BackgroundColor.SetColor(Color.FromArgb(79, 129, 189));  //Set color to dark blue
                    rng.Style.Font.Color.SetColor(Color.White);
                    //rng.AutoFitColumns();
                }


                using (ExcelRange rng = ws.Cells[1, 1, tbl.Rows.Count + 1, tbl.Columns.Count])
                {
                    rng.AutoFitColumns();
                    rng.Style.Border.Bottom.Style = ExcelBorderStyle.Thin;
                    rng.Style.Border.Top.Style = ExcelBorderStyle.Thin;
                    rng.Style.Border.Left.Style = ExcelBorderStyle.Thin;
                    rng.Style.Border.Right.Style = ExcelBorderStyle.Thin;
                }


                if (tbl.Columns.Count == 3)
                {
                    using (ExcelRange col = ws.Cells["C:C"])
                    {
                        col.Style.Numberformat.Format = "mm/dd/yyyy";
                    }
                }


                if (setNumeric)
                {
                    using (ExcelRange col = ws.Cells[2, 2, 2 + tbl.Rows.Count, 2 + tbl.Columns.Count])
                    {
                        col.Style.Numberformat.Format = "#,##0.00";
                        col.Style.HorizontalAlignment = ExcelHorizontalAlignment.Right;
                    }
                }
                pck.Save();
            }
        }
        public bool GenerateExcelFileforNewItemsStatus(string filename, ref DataSet rDs, ref string msg)
        {
            bool status = true;

            try
            {
                rDs = GenerateNewItemsStatusReport(filename);
            }
            catch (Exception ex)
            {
                status = false;
                msg = ex.Message;
            }

            return status;

        }


        private DataSet GenerateNewItemsStatusReport(string filename)
        {

            if (File.Exists(filename)) File.Delete(filename);
            FileInfo newFile = new FileInfo(filename);
            DataSet ds = new DataSet();

            using (SqlConnection connection = new SqlConnection(connectionString))
            {
                connection.Open();
                SqlParameter param;
                using (SqlCommand cmd = new SqlCommand())
                {
                    cmd.Connection = connection;
                    cmd.CommandType = CommandType.StoredProcedure;
                    cmd.CommandText = "usp_Get_Newly_Added_Item";

                    param = new SqlParameter("@outmsg", SqlDbType.VarChar, 4000);
                    param.Direction = ParameterDirection.Output;

                    cmd.Parameters.Add(param);

                    using (SqlDataAdapter da = new SqlDataAdapter(cmd))
                    {
                        da.Fill(ds);
                    }

                    string msg = param.Value.ToString();

                    if (msg.ToUpper().Contains("SUCCESS"))
                    {
                        string sheetname = "";

                        if (ds.Tables.Count >= 3)
                        {
                            DataTable dt1;
                            for (int i = ds.Tables.Count - 2; i >= 1; i--)
                            {

                                dt1 = ds.Tables[i - 1];

                                if (i == ds.Tables.Count - 2)
                                {
                                    DumpExcel(dt1, newFile, "Summary", false);
                                }
                                else if (i % 2 == 0)
                                {
                                    sheetname = dt1.Rows[0][0].ToString();

                                }
                                else if (i % 2 == 1)
                                {

                                    DumpExcel(dt1, newFile, sheetname, false);
                                }
                            }
                        }
                    }
                }
            }

            return ds;
        }

        //private DataSet GenerateNewItemsStatusReport(string filename)
        //{

        //    if (File.Exists(filename)) File.Delete(filename);
        //    FileInfo newFile = new FileInfo(filename);
        //    DataSet ds = new DataSet();

        //    using (SqlConnection connection = new SqlConnection(connectionString))
        //    {
        //        connection.Open();
        //        SqlParameter param;
        //        using (SqlCommand cmd = new SqlCommand())
        //        {
        //            cmd.Connection = connection;
        //            cmd.CommandType = CommandType.StoredProcedure;
        //            cmd.CommandText = "usp_Get_Newly_Added_Item";

        //            param = new SqlParameter("@outmsg", SqlDbType.VarChar, 4000);
        //            param.Direction = ParameterDirection.Output;

        //            cmd.Parameters.Add(param);

        //            using (SqlDataAdapter da = new SqlDataAdapter(cmd))
        //            {
        //                da.Fill(ds);
        //            }

        //            string msg = param.Value.ToString();

        //            if (msg.ToUpper().Contains("SUCCESS"))
        //            {
        //                string sheetname = "";

        //                if (ds.Tables.Count >= 3)
        //                {
        //                    DataTable dt1;
        //                    for (int i = ds.Tables.Count - 2; i >= 1; i--)
        //                    {

        //                        dt1 = ds.Tables[i - 1];

        //                        if (i == ds.Tables.Count - 2)
        //                        {
        //                            DumpExcel(dt1, newFile, "Summary", false);
        //                        }
        //                        else if (i % 2 == 0)
        //                        {
        //                            sheetname = dt1.Rows[0][0].ToString();

        //                        }
        //                        else if (i % 2 == 1)
        //                        {

        //                            DumpExcel(dt1, newFile, sheetname, false);
        //                        }
        //                    }
        //                }
        //            }
        //        }
        //    }

        //    return ds;
        //}

        public DataSet GetDataForRefundEMDReport()
        {
            //bool status = true;
            string msg = "";
            DataSet ds= new DataSet();
            try
            {
                using (SqlConnection connection = new SqlConnection(connectionString))
                {
                    connection.Open();
                    //SqlParameter param;
                    using (SqlCommand cmd = new SqlCommand())
                    {
                        cmd.Connection = connection;
                        cmd.CommandType = CommandType.StoredProcedure;
                        cmd.CommandText = "usp_Weekly_Report_ForRefundEMDReport";

                        //param = new SqlParameter("@outmsg", SqlDbType.VarChar, 4000);
                        //param.Direction = ParameterDirection.Output;
                        //cmd.Parameters.Add(param);

                        using (SqlDataAdapter da = new SqlDataAdapter(cmd))
                        {
                            da.Fill(ds);
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                msg = ex.Message;
            }

            return ds;

        }

        public DataTable GetBidderDetails()
        {
            //bool status = true;
            string msg = "";
            DataTable dt = new DataTable();
            try
            {
                using (SqlConnection connection = new SqlConnection(connectionString))
                {
                    connection.Open();
                    //SqlParameter param;
                    using (SqlCommand cmd = new SqlCommand())
                    {
                        cmd.Connection = connection;
                        cmd.CommandType = CommandType.StoredProcedure;
                        cmd.CommandText = "proc_GSTCheck";
                        cmd.Parameters.AddWithValue("@parm", "get");
                        using (SqlDataAdapter da = new SqlDataAdapter(cmd))
                        {
                            da.Fill(dt);
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                msg = ex.Message;
            }
            return dt;

        }


        internal bool SendWeeklyCountofRegisteredAndUnregisteredBuyers(string currDate, ref DataSet ds, ref string msg)
        {
            bool status = true;

            try
            {
                using (SqlConnection connection = new SqlConnection(connectionString))
                {
                    connection.Open();
                    SqlParameter param;
                    using (SqlCommand cmd = new SqlCommand())
                    {
                        cmd.Connection = connection;
                        cmd.CommandType = CommandType.StoredProcedure;
                        cmd.CommandText = "usp_Weekly_Report_For_Registered_And_UnRegistered_Buyer_Count";
                        param = new SqlParameter("@CurrDate", SqlDbType.VarChar, 20);
                        param.Value = currDate;
                        param.Direction = ParameterDirection.Input;
                        cmd.Parameters.Add(param);

                        param = new SqlParameter("@outmsg", SqlDbType.VarChar, 4000);
                        param.Direction = ParameterDirection.Output;

                        cmd.Parameters.Add(param);

                        using (SqlDataAdapter da = new SqlDataAdapter(cmd))
                        {
                            da.Fill(ds);
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                status = false;
                msg = ex.Message;
            }

            return status;

        }

        internal bool GenerateExcelFileforSubscriptionBuyer(ref DataSet ds, ref string msg)
        {
            bool status = true;

            try
            {
                using (SqlConnection connection = new SqlConnection(connectionString))
                {
                    connection.Open();
                    SqlParameter param;
                    using (SqlCommand cmd = new SqlCommand())
                    {
                        cmd.Connection = connection;
                        cmd.CommandType = CommandType.StoredProcedure;
                        cmd.CommandText = "usp_BuyerListForSubscription";
                        param = new SqlParameter("@outmsg", SqlDbType.VarChar, 4000);
                        param.Direction = ParameterDirection.Output;

                        cmd.Parameters.Add(param);

                        using (SqlDataAdapter da = new SqlDataAdapter(cmd))
                        {
                            da.Fill(ds);
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                status = false;
                msg = ex.Message;
            }

            return status;

        }
        internal bool SendLeadDispositionReport(string currDate, ref DataSet ds, ref string msg)
        {
            bool status = true;
            try
            {
                using (SqlConnection connection = new SqlConnection(connectionString))
                {
                    connection.Open();
                    SqlParameter param;
                    using (SqlCommand cmd = new SqlCommand())
                    {
                        cmd.Connection = connection;
                        cmd.CommandType = CommandType.StoredProcedure;
                        cmd.CommandText = "usp_Get_Lead_Disposition_Report";
                        param = new SqlParameter("@CurrDate", SqlDbType.VarChar, 20);
                        param.Value = currDate;
                        param.Direction = ParameterDirection.Input;
                        cmd.Parameters.Add(param);

                        param = new SqlParameter("@outmsg", SqlDbType.VarChar, 4000);
                        param.Direction = ParameterDirection.Output;

                        cmd.Parameters.Add(param);

                        using (SqlDataAdapter da = new SqlDataAdapter(cmd))
                        {
                            da.Fill(ds);
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                status = false;
                msg = ex.Message;
            }

            return status;

        }

        public bool GenerateExcelFileforSurveyStatus(string filename, ref DataSet rDs, ref string msg)
        {
            bool status = true;

            try
            {
                rDs = GenerateSurveyStatusReport(filename);
            }
            catch (Exception ex)
            {
                status = false;
                msg = ex.Message;
            }

            return status;

        }

        public bool GenerateExcelFileforSubscriptionPaymentDetail(string filename, ref DataSet rDs, ref string msg)
        {
            bool status = true;

            try
            {
                rDs = GenerateSubscriptionPaymentDetailReport(filename);
            }
            catch (Exception ex)
            {
                status = false;
                msg = ex.Message;
            }

            return status;

        }


        private DataSet GenerateSubscriptionPaymentDetailReport(string filename)
        {

            if (File.Exists(filename)) File.Delete(filename);
            FileInfo newFile = new FileInfo(filename);
            DataSet ds = new DataSet();

            using (SqlConnection connection = new SqlConnection(connectionString))
            {
                connection.Open();
                SqlParameter param;
                using (SqlCommand cmd = new SqlCommand())
                {
                    cmd.Connection = connection;
                    cmd.CommandType = CommandType.StoredProcedure;
                    cmd.CommandText = "usp_subscription_Summary";
                    param = new SqlParameter("@outmsg", SqlDbType.VarChar, 4000);
                    param.Direction = ParameterDirection.Output;

                    cmd.Parameters.Add(param);

                    using (SqlDataAdapter da = new SqlDataAdapter(cmd))
                    {
                        da.Fill(ds);
                    }

                    string msg = param.Value.ToString();

                    if (msg.ToUpper().Contains("SUCCESS"))
                    {
                        if (ds.Tables.Count >= 3)
                        {
                            GenericDumpExcel(ds.Tables[0], newFile);
                        }
                    }
                }
            }

            return ds;
        }

        public bool GenerateExcelFileforSubscriptionBuyer(string filename, ref DataSet rDs, ref string msg)
        {
            bool status = true;

            try
            {
                rDs = GenerateBuyerList(filename);
            }
            catch (Exception ex)
            {
                status = false;
                msg = ex.Message;
            }

            return status;

        }

        private DataSet GenerateBuyerList(string filename)
        {

            if (File.Exists(filename)) File.Delete(filename);
            FileInfo newFile = new FileInfo(filename);
            DataSet ds = new DataSet();

            using (SqlConnection connection = new SqlConnection(connectionString))
            {
                connection.Open();
                SqlParameter param;
                using (SqlCommand cmd = new SqlCommand())
                {
                    cmd.Connection = connection;
                    cmd.CommandType = CommandType.StoredProcedure;
                    cmd.CommandText = "usp_BuyerListForSubscription";
                    param = new SqlParameter("@outmsg", SqlDbType.VarChar, 4000);
                    param.Direction = ParameterDirection.Output;

                    cmd.Parameters.Add(param);

                    using (SqlDataAdapter da = new SqlDataAdapter(cmd))
                    {
                        da.Fill(ds);
                    }

                    string msg = param.Value.ToString();

                    if (msg.ToUpper().Contains("SUCCESS"))
                    {
                        if (ds.Tables.Count >= 3)
                        {
                            GenericDumpExcel(ds.Tables[0], newFile);
                        }
                    }
                }
            }

            return ds;
        }


        private DataSet GenerateSurveyStatusReport(string filename)
        {

            if (File.Exists(filename)) File.Delete(filename);
            FileInfo newFile = new FileInfo(filename);
            DataSet ds = new DataSet();

            using (SqlConnection connection = new SqlConnection(connectionString))
            {
                connection.Open();
                SqlParameter param;
                using (SqlCommand cmd = new SqlCommand())
                {
                    cmd.Connection = connection;
                    cmd.CommandType = CommandType.StoredProcedure;
                    cmd.CommandText = "usp_Survey_Summary_Report";
                    param = new SqlParameter("@outmsg", SqlDbType.VarChar, 4000);
                    param.Direction = ParameterDirection.Output;

                    cmd.Parameters.Add(param);

                    using (SqlDataAdapter da = new SqlDataAdapter(cmd))
                    {
                        da.Fill(ds);
                    }

                    string msg = param.Value.ToString();

                    if (msg.ToUpper().Contains("SUCCESS"))
                    {
                        if (ds.Tables.Count >= 4)
                        {
                            GenericDumpExcel(ds.Tables[1], newFile);
                        }
                    }
                }
            }

            return ds;
        }

        private void GenericDumpExcel(DataTable tbl, FileInfo filename)
        {
            using (ExcelPackage pck = new ExcelPackage(filename))
            {
                //Create the worksheet
                ExcelWorksheet ws = pck.Workbook.Worksheets.Add("Data");

                //Load the datatable into the sheet, starting from cell A1. Print the column names on row 1
                ws.Cells["A1"].LoadFromDataTable(tbl, true);

                //Format the header for column 1-3

                using (ExcelRange rng = ws.Cells[1, 1, 1, tbl.Columns.Count])
                {
                    rng.Style.Font.Bold = true;
                    rng.Style.Fill.PatternType = ExcelFillStyle.Solid;                      //Set Pattern for the background to Solid
                    rng.Style.Fill.BackgroundColor.SetColor(Color.FromArgb(79, 129, 189));  //Set color to dark blue
                    rng.Style.Font.Color.SetColor(Color.White);
                    //rng.AutoFitColumns();
                }

                foreach (DataColumn dc in tbl.Columns)
                {
                    if (dc.ColumnName.ToUpper().Contains("DATE"))
                    {
                        using (ExcelRange col = ws.Cells[1, dc.Ordinal + 1, tbl.Rows.Count + 1, dc.Ordinal + 1])
                        {
                            col.Style.Numberformat.Format = "dd-MMM-yyyy";
                        }
                    }
                }

                using (ExcelRange rng = ws.Cells[1, 1, tbl.Rows.Count + 1, tbl.Columns.Count])
                {
                    rng.AutoFitColumns();
                    rng.Style.Border.Bottom.Style = ExcelBorderStyle.Thin;
                    rng.Style.Border.Top.Style = ExcelBorderStyle.Thin;
                    rng.Style.Border.Left.Style = ExcelBorderStyle.Thin;
                    rng.Style.Border.Right.Style = ExcelBorderStyle.Thin;
                }



                pck.Save();
            }
        }

    }
    public enum NotificationType
    {
        //NotificationPublished=1,
        NotificationMapped = 2,
        NotificationAboutToStart = 3,
        NotificationWinners = 4,
        NotificationConcluded = 5,
        NotificationHiBidder = 6,
        NotificationCatalog = 7,
        NotificationEmailForSOISentAfter3days = 10,
        NotificationSMSForSOISentAfter7Days = 11,
        NotificationNoParticipationIn3Month = 12,
        NotificationBuyerPreference = 13,
        NorificationUpcomingAuctionSMSToRegister = 14,
        NorificationUpcomingAuctionSMSToUnRegister = 15,
        NotificationClientWiseBuyersReport = 16,
        NotificationSubscriptionEmail = 17,
        NotificationSubscriptionSMS = 18,
        NorificationUpcomingAuctionEmail = 19,
        NotificationPaymentLink = 60,
        NotificationDashboardGuideline = 61,
        HOTLead = 71,
        HOTLeadReconnect = 72,
        SubscriptionForUnregisteredBuyerForPayLater = 84,
        SubscriptionReminderForUnregisteredBuyer = 85,
        RevisedSubscriptionAmountNotification=86,
        NewClientNotificationEmail = 88,
        EmailSenttoAttendMaterialPrefSurvey=89,
        ServiceInvoicePaymentReminderBeforeDueDate = 90,
        ServiceInvoicePaymentReminderAfterDueDate = 91
    }
}
