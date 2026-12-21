using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Data;
using System.Configuration;
using System.IO;
using OfficeOpenXml.FormulaParsing.Excel.Functions.Logical;

namespace NotificationLibrary
{
    public class NotificationBusinessLayers
    {
        public string WhatsUpTest = "";
        public string strimage = "";
        public string ErrorEmail = "";
        public string BCCEmail = "";
        public string ErrorSubject = "";
        public string ErrorMeesage = "";
        public string InfoSubject = "";

        public string strFromEmailId = "";
        public string strFromDisplayName = "";
        public string strToEmailId = "";
        public string strCCEmailId = "";
        public string strBCCEmailId = "";
        public string strSmtpHost = "";
        public int intSmtpPort = 0;
        public bool boolIsSSLEnabled = false;
        public string strSmptUserId = "";
        public string strSmptPassword = "";        

        public bool SendReports()
        {

            string Year = System.DateTime.Now.Month < 4 ? (System.DateTime.Now.Year - 1).ToString() : System.DateTime.Now.Year.ToString();
            string FY = (System.DateTime.Now.Month < 4 ? (System.DateTime.Now.Year - 1).ToString() : System.DateTime.Now.Year.ToString()) + "-";
            FY = FY + (System.DateTime.Now.Month < 4 ? System.DateTime.Now.Year.ToString() : (System.DateTime.Now.Year + 1).ToString()).Substring(2, 2);

            try
            {
                strFromEmailId = ConfigurationManager.AppSettings["DailyReportFromEmailId"] != null ? ConfigurationManager.AppSettings["DailyReportFromEmailId"].ToString() : "";
                strFromDisplayName = ConfigurationManager.AppSettings["DailyReportFromDisplayName"] != null ? ConfigurationManager.AppSettings["DailyReportFromDisplayName"].ToString() : "";
                strToEmailId = ConfigurationManager.AppSettings["DailyReportToEmailId"] != null ? ConfigurationManager.AppSettings["DailyReportToEmailId"].ToString() : "";
                strCCEmailId = ConfigurationManager.AppSettings["DailyReportCCEmailId"] != null ? ConfigurationManager.AppSettings["DailyReportCCEmailId"].ToString() : "";
                strBCCEmailId = ConfigurationManager.AppSettings["DailyReportBCCEmailId"] != null ? ConfigurationManager.AppSettings["DailyReportBCCEmailId"].ToString() : "";
                strSmtpHost = ConfigurationManager.AppSettings["DailyReportSmtpHost"] != null ? ConfigurationManager.AppSettings["DailyReportSmtpHost"].ToString() : "";
                intSmtpPort = ConfigurationManager.AppSettings["DailyReportSmtpPort"] != null ? Convert.ToInt16(ConfigurationManager.AppSettings["DailyReportSmtpPort"].ToString()) : 0;
                boolIsSSLEnabled = ConfigurationManager.AppSettings["DailyReportIsSSLEnabled"] != null ? Convert.ToBoolean(ConfigurationManager.AppSettings["DailyReportIsSSLEnabled"].ToString()) : false;
                strSmptUserId = ConfigurationManager.AppSettings["DailyReportSmptUserId"] != null ? ConfigurationManager.AppSettings["DailyReportSmptUserId"].ToString() : "";
                strSmptPassword = ConfigurationManager.AppSettings["DailyReportSmptPassword"] != null ? ConfigurationManager.AppSettings["DailyReportSmptPassword"].ToString() : "";
            }
            catch (Exception)
            {

                return false;
            }
            
            if ((System.DateTime.Now.Hour == 8 || System.DateTime.Now.Hour == 12 || System.DateTime.Now.Hour == 16 || System.DateTime.Now.Hour == 20) && System.DateTime.Now.Minute < 10)
            {
                SMSAlert();
            }

            #region Monthly Reports
            // on 3rd day of the Month
            //if (System.DateTime.Now.Day == 3)
            //{
                DateTime dt1 = System.DateTime.Now.AddMonths(-1); //Previous Month Report
                SendBidderMonthlyReport(dt1.Month.ToString("00"), dt1.Year.ToString());
            //}
            #endregion



            if (System.DateTime.Now.Hour == 5 && System.DateTime.Now.Minute < 10)
            {
                #region Daily Reports
                //Daily
                //SendSurveyStatus();
                SendSubscriptionSummary();
                if (System.DateTime.Now.DayOfWeek != DayOfWeek.Sunday)
                {
                    SendBenchmarkPriceStatus();
                }
                #endregion

                #region Weekly Reports
                //weekly report                
                if (System.DateTime.Now.DayOfWeek == DayOfWeek.Monday)
                {
                    string StartDate = DateTime.Now.Date.AddDays(-7).ToShortDateString()
                    , EndDate = DateTime.Now.Date.AddDays(-1).ToShortDateString();

                    SendWeeklyReport(StartDate, EndDate);

                    SendWeeklyOpenEmailStats(StartDate, EndDate);

                    string currDate = DateTime.Now.Date.AddDays(-1).ToShortDateString();
                    SendUnregisteredAndRegisteredBuyerCount(currDate);

                    currDate = DateTime.Now.Date.ToShortDateString();
                    SendLeadDispositionReport(currDate);
                }
                else if (System.DateTime.Now.DayOfWeek == DayOfWeek.Tuesday)
                {
                    SendInActiveBuyer();
                }
                else if (System.DateTime.Now.DayOfWeek == DayOfWeek.Wednesday)
                {
                    SendWeeklyCallingReport();
                    sendEMDRefundReport();
                }
                else if (System.DateTime.Now.DayOfWeek == DayOfWeek.Friday)
                {
                    SendNewItems();
                }
                #endregion
                
                //#region Monthly Reports
                //// on 3rd day of the Month
                //if (System.DateTime.Now.Day == 3)
                //{
                //    DateTime dt = System.DateTime.Now.AddMonths(-1); //Previous Month Report
                //    SendBidderMonthlyReport(dt.Month.ToString("00"), dt.Year.ToString());
                //}
                //#endregion
                
                //if (System.DateTime.Now.DayOfWeek == DayOfWeek.Tuesday || System.DateTime.Now.DayOfWeek == DayOfWeek.Friday)
                //{
                //    SendBuyerListForAnnualSubscriptionForWhatsAppMsgBlast();
                //}
            }

            if ((System.DateTime.Now.Day == 8 || System.DateTime.Now.Day == 3) && System.DateTime.Now.Hour == 20 && System.DateTime.Now.Minute < 10)
            {
                DateTime dt = System.DateTime.Now.AddMonths(-1); //Previous Month Report
                SendMonthlyReport(dt.Month.ToString("00"), dt.Year.ToString());
            }

            if ((System.DateTime.Now.Hour == 19 && (System.DateTime.Now.Minute >= 15 && System.DateTime.Now.Minute < 25)))
            {
                //SendNonJSLRevenueReport();
                SendNonJSLRevenueReportNewLogic();
            }

            //// For manoj Sir
            //if (System.DateTime.Now.Day == 8)
            //{
            //    // For New Report 
            //    NotificationDatalayer objNotificationDatalayer = new NotificationDatalayer();
            //    DataSet ds = new DataSet();
            //    ds = objNotificationDatalayer.GenerateMonthlyReport_ForManojSir(dt.Month.ToString("00"), dt.Year.ToString());
            //    OpenXMLForDoc objDoc = new OpenXMLForDoc();
            //    List<string> FileNameList = new List<string>();
            //    FileNameList = objDoc.CreateDocument(ds);
            //}
            
            //if (System.DateTime.Now.Month != 2)
            //{
            //    if (System.DateTime.Now.Day == 15 || System.DateTime.Now.Day == 30)
            //    {
            //        if (System.DateTime.Now.Hour == 19 && (System.DateTime.Now.Minute >= 30 && System.DateTime.Now.Minute < 40))
            //        {
            //            SendPaymentLinkNotification(NotificationType.NotificationPaymentLink, true);
            //            SendPaymentLinkNotification(NotificationType.NotificationPaymentLink, false);
            //        }
            //    }
            //}
            //else
            //{
            //    if (System.DateTime.IsLeapYear(System.DateTime.Now.Year))
            //    {
            //        if (System.DateTime.Now.Day == 15 || System.DateTime.Now.Day == 29)
            //        {
            //            if (System.DateTime.Now.Hour == 19 && (System.DateTime.Now.Minute >= 30 && System.DateTime.Now.Minute < 40))
            //            {
            //                SendPaymentLinkNotification(NotificationType.NotificationPaymentLink, true);
            //                SendPaymentLinkNotification(NotificationType.NotificationPaymentLink, false);
            //            }
            //        }
            //    }
            //    else
            //    {
            //        if (System.DateTime.Now.Day == 15 || System.DateTime.Now.Day == 28)
            //        {
            //            if (System.DateTime.Now.Hour == 19 && (System.DateTime.Now.Minute >= 30 && System.DateTime.Now.Minute < 40))
            //            {
            //                SendPaymentLinkNotification(NotificationType.NotificationPaymentLink, true);
            //                SendPaymentLinkNotification(NotificationType.NotificationPaymentLink, false);
            //            }
            //        }
            //    }
            //}

            return true;
        }


        private bool SendSOINotification()
        {
            bool status = true;

            string currDate = System.DateTime.Now.ToShortDateString();

            DataSet ds = new DataSet();
            string msg = "";
            NotificationDatalayer objNotificationDatalayer = new NotificationDatalayer();
            status = objNotificationDatalayer.SendWeeklyCountofRegisteredAndUnregisteredBuyers(currDate, ref ds, ref msg);

            Notification objNotification = new Notification();

            if (!status)
            {
                status = objNotification.SendEmail(FromEmailId: strFromEmailId, FromDisplayName: strFromDisplayName
                    , ToEmailId: strToEmailId
                    , CCEmailId: strCCEmailId
                    , BCCEmailId: strBCCEmailId
                    , SmtpHost: strSmtpHost
                    , SmtpPort: intSmtpPort
                    , IsSSLEnabled: boolIsSSLEnabled
                    , SmptUserId: strSmptUserId
                    , SmptPassword: strSmptPassword
                    , strSubtect: "**Error while generating weekly report"
                    , strBody: "Error while generating weekly report is " + msg
                    , IsSendAttachment: false, path: null);
            }
            else if (ds.Tables.Count == 2 && status == true)
            {
                DataRow SmtpDetails = ds.Tables[ds.Tables.Count - 2].Rows[0];
                DataRow AddressDetail = ds.Tables[ds.Tables.Count - 1].Rows[0];

                status = objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString()
                    , ToEmailId: AddressDetail["ToEmail"].ToString()
                    , CCEmailId: AddressDetail["CCEmail"].ToString()
                    , BCCEmailId: AddressDetail["BCCEmail"].ToString()
                    , SmtpHost: SmtpDetails["Host"].ToString()
                    , SmtpPort: Convert.ToInt32(SmtpDetails["Port"])
                    , IsSSLEnabled: false
                    , SmptUserId: SmtpDetails["EmailUserName"].ToString()
                    , SmptPassword: SmtpDetails["EmailPassword"].ToString()
                    , strSubtect: AddressDetail["Subject"].ToString()
                    , strBody: "Weekly Count already sent for date " + currDate + ".<br />Thanks & regards,<br />Auction-IT team."
                    , IsSendAttachment: false, path: null);
            }
            else if (ds.Tables.Count > 2 && status == true)
            {
                DataRow SmtpDetails = ds.Tables[ds.Tables.Count - 2].Rows[0];
                DataRow AddressDetail = ds.Tables[ds.Tables.Count - 1].Rows[0];


                status = objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString()
                    , ToEmailId: AddressDetail["ToEmail"].ToString()
                    , CCEmailId: AddressDetail["CCEmail"].ToString()
                    , BCCEmailId: AddressDetail["BCCEmail"].ToString()
                    , SmtpHost: SmtpDetails["Host"].ToString()
                    , SmtpPort: Convert.ToInt32(SmtpDetails["Port"])
                    , IsSSLEnabled: false
                    , SmptUserId: SmtpDetails["EmailUserName"].ToString()
                    , SmptPassword: SmtpDetails["EmailPassword"].ToString()
                    , strSubtect: AddressDetail["Subject"].ToString()
                    , strBody: "SOI Notification Sent for the day"
                    , IsSendAttachment: false, path: null);
            }

            return status;
        }

        public bool sendEMDRefundReport()
        {
            bool status = true;

            DataSet ds = new DataSet();

            NotificationDatalayer objNotificationDatalayer = new NotificationDatalayer();
            ds = objNotificationDatalayer.GetDataForRefundEMDReport();

            if (ds.Tables.Count == 2)
            {
                DataRow AddressDetail = ds.Tables[0].Rows[0];
                DataRow SmtpDetails = ds.Tables[1].Rows[0];
                string strBody =
                    "<div> Hi All, <br><br> Greetings. <br><br>Please find below weekly count update of EMD refund requests.<br><br> <table border='1'>" +
                    "<tr style='background-color:gray; color:#fff; font-weight:bold;'><th colspan='2' style='text-align:left;'> </th> <th style='text-align:center;width:150px;'>Last Week </th><th style='text-align:center;width:150px;'>" +
                    AddressDetail["LastWeekh_1"].ToString() + "</th><th style='text-align:center;width:150px;'>" +
                    AddressDetail["LastWeekh_2"].ToString() + "</th><th style='text-align:center;width:150px;'>" +
                    AddressDetail["LastWeekh_3"].ToString() + "</th> </tr>" +
                    "<tr><td rowspan='3'>EMD amount available</td> <td >Total (Rs.)</td> <td style='text-align:right;'>" +
                    Convert.ToDecimal(AddressDetail["EmdAmount_Last_t"]).ToString("#,#",
                        System.Globalization.CultureInfo.CreateSpecificCulture("hi-IN")) +
                    " </td><td  style='text-align:right;'>" +
                    Convert.ToDecimal(AddressDetail["EmdAmount_1_t"]).ToString("#,#",
                        System.Globalization.CultureInfo.CreateSpecificCulture("hi-IN")) +
                    "</td><td  style='text-align:right;'> " +
                    Convert.ToDecimal(AddressDetail["EmdAmount_2_t"]).ToString("#,#",
                        System.Globalization.CultureInfo.CreateSpecificCulture("hi-IN")) +
                    "</td><td  style='text-align:right;'>" +
                    Convert.ToDecimal(AddressDetail["EmdAmount_3_t"]).ToString("#,#",
                        System.Globalization.CultureInfo.CreateSpecificCulture("hi-IN")) + "</td> </tr> " +
                    "<tr><td>With iCom (Rs.)</td> <td style='text-align:right;'>" +
                    Convert.ToDecimal(AddressDetail["EmdAmount_Last"]).ToString("#,#",
                        System.Globalization.CultureInfo.CreateSpecificCulture("hi-IN")) +
                    " </td><td  style='text-align:right;'>" +
                    Convert.ToDecimal(AddressDetail["EmdAmount_1"]).ToString("#,#",
                        System.Globalization.CultureInfo.CreateSpecificCulture("hi-IN")) +
                    "</td><td  style='text-align:right;'> " +
                    Convert.ToDecimal(AddressDetail["EmdAmount_2"]).ToString("#,#",
                        System.Globalization.CultureInfo.CreateSpecificCulture("hi-IN")) +
                    "</td><td  style='text-align:right;'>" +
                    Convert.ToDecimal(AddressDetail["EmdAmount_3"]).ToString("#,#",
                        System.Globalization.CultureInfo.CreateSpecificCulture("hi-IN")) + "</td> </tr> " +
                    "<tr><td>With Client (Rs.)</td> <td style='text-align:right;'>" +
                    Convert.ToDecimal(AddressDetail["EmdAmount_Last_b"]).ToString("#,#",
                        System.Globalization.CultureInfo.CreateSpecificCulture("hi-IN")) +
                    " </td><td  style='text-align:right;'>" +
                    Convert.ToDecimal(AddressDetail["EmdAmount_1_b"]).ToString("#,#",
                        System.Globalization.CultureInfo.CreateSpecificCulture("hi-IN")) +
                    "</td><td  style='text-align:right;'> " +
                    Convert.ToDecimal(AddressDetail["EmdAmount_2_b"]).ToString("#,#",
                        System.Globalization.CultureInfo.CreateSpecificCulture("hi-IN")) +
                    "</td><td  style='text-align:right;'>" +
                    Convert.ToDecimal(AddressDetail["EmdAmount_3_b"]).ToString("#,#",
                        System.Globalization.CultureInfo.CreateSpecificCulture("hi-IN")) + "</td> </tr> " +

                    "<tr><td colspan='2' style='text-align:left;'>Number of EMD refund requests</td> <td style='text-align:right;'>" +
                    AddressDetail["LastWeekh_NoOfRefundRequest"].ToString() + "</td><td  style='text-align:right;'>" +
                    AddressDetail["LastWeekh_1_NoOfRefundRequest"].ToString() +
                    "</td><td  style='text-align:right;'> " +
                    AddressDetail["LastWeekh_2_NoOfRefundRequest"].ToString() + "</td><td  style='text-align:right;'>" +
                    AddressDetail["LastWeekh_3_NoOfRefundRequest"].ToString() + "</td> </tr> " +
                    "<tr><td colspan='2'>Requested Amount (Rs.)</td> <td style='text-align:right;'>" +
                    Convert.ToDecimal(AddressDetail["LastWeekh_RequestedAmount"]).ToString("#,#",
                        System.Globalization.CultureInfo.CreateSpecificCulture("hi-IN")) +
                    " </td><td  style='text-align:right;'>" +
                    Convert.ToDecimal(AddressDetail["LastWeekh_1_RequestedAmount"]).ToString("#,#",
                        System.Globalization.CultureInfo.CreateSpecificCulture("hi-IN")) +
                    "</td><td  style='text-align:right;'> " +
                    Convert.ToDecimal(AddressDetail["LastWeekh_2_RequestedAmount"]).ToString("#,#",
                        System.Globalization.CultureInfo.CreateSpecificCulture("hi-IN")) +
                    "</td><td  style='text-align:right;'>" +
                    Convert.ToDecimal(AddressDetail["LastWeekh_3_RequestedAmount"]).ToString("#,#",
                        System.Globalization.CultureInfo.CreateSpecificCulture("hi-IN")) + "</td> </tr> " +
                    "<tr><td colspan='2'>No. of Request from Buyers</td> <td style='text-align:right;'>" +
                    AddressDetail["LastWeekh_NoOfRefundRequestFromBidder"].ToString() +
                    "</td><td  style='text-align:right;'>" +
                    AddressDetail["LastWeekh_1_NoOfRefundRequestFromBidder"].ToString() +
                    "</td><td  style='text-align:right;'> " +
                    AddressDetail["LastWeekh_2_NoOfRefundRequestFromBidder"].ToString() +
                    "</td><td  style='text-align:right;'>" +
                    AddressDetail["LastWeekh_3_NoOfRefundRequestFromBidder"].ToString() + "</td> </tr> " +

                    "<tr><td colspan='2'>No. of Request from Admin</td> <td style='text-align:right;'>" +
                    AddressDetail["LastWeekh_NoOfRefundRequestFromAdmin"].ToString() +
                    "</td><td  style='text-align:right;'>" +
                    AddressDetail["LastWeekh_1_NoOfRefundRequestFromAdmin"].ToString() +
                    "</td><td  style='text-align:right;'> " +
                    AddressDetail["LastWeekh_2_NoOfRefundRequestFromAdmin"].ToString() +
                    "</td><td  style='text-align:right;'>" +
                    AddressDetail["LastWeekh_3_NoOfRefundRequestFromAdmin"].ToString() + "</td> </tr> " +
                    "</table> <br><br> Thanks & regards,<br>Auction-IT team.</div>'";


                Notification objNotification = new Notification();

                status = objNotification.SendEmail(
                    FromEmailId: SmtpDetails["EmailUserName"].ToString(),
                    FromDisplayName: SmtpDetails["DisplayName"].ToString()
                    , ToEmailId: AddressDetail["ToEmail"].ToString()
                    , CCEmailId: AddressDetail["CCEmail"].ToString()
                    , BCCEmailId: AddressDetail["BCCEmail"].ToString()
                    , SmtpHost: SmtpDetails["Host"].ToString()
                    , SmtpPort: Convert.ToInt32(SmtpDetails["Port"])
                    , IsSSLEnabled: false
                    , SmptUserId: SmtpDetails["EmailUserName"].ToString()
                    , SmptPassword: SmtpDetails["EmailPassword"].ToString()
                    , strSubtect: AddressDetail["Subject"].ToString()
                    , strBody: strBody
                    , IsSendAttachment: false, path: null);
                if (status)
                {
                    objNotificationDatalayer.AddUpdateNotificationLog(0, 83,"0", true, false, AddressDetail["ToEmail"].ToString(), AddressDetail["CCEmail"].ToString(),  AddressDetail["BCCEmail"].ToString(), false, "", "", strBody);
                }
            }

            return status;
        }


        private bool SendLeadDispositionReport(string currDate)
        {
            bool status = true;

            DataSet ds = new DataSet();
            string msg = "";
            NotificationDatalayer objNotificationDatalayer = new NotificationDatalayer();
            status = objNotificationDatalayer.SendLeadDispositionReport(currDate, ref ds, ref msg);

            Notification objNotification = new Notification();

            if (!status)
            {
                status = objNotification.SendEmail(FromEmailId: strFromEmailId, FromDisplayName: strFromDisplayName
                    , ToEmailId: strToEmailId
                    , CCEmailId: strCCEmailId
                    , BCCEmailId: strBCCEmailId
                    , SmtpHost: strSmtpHost
                    , SmtpPort: intSmtpPort
                    , IsSSLEnabled: boolIsSSLEnabled
                    , SmptUserId: strSmptUserId
                    , SmptPassword: strSmptPassword
                    , strSubtect: "**Error while generating weekly report"
                    , strBody: "Error while generating weekly report is " + msg
                    , IsSendAttachment: false, path: null);
            }
            else if (ds.Tables.Count == 2 && status == true)
            {
                DataRow SmtpDetails = ds.Tables[ds.Tables.Count - 2].Rows[0];
                DataRow AddressDetail = ds.Tables[ds.Tables.Count - 1].Rows[0];

                status = objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString()
                    , ToEmailId: AddressDetail["ToEmail"].ToString()
                    , CCEmailId: AddressDetail["CCEmail"].ToString()
                    , BCCEmailId: AddressDetail["BCCEmail"].ToString()
                    , SmtpHost: SmtpDetails["Host"].ToString()
                    , SmtpPort: Convert.ToInt32(SmtpDetails["Port"])
                    , IsSSLEnabled: false
                    , SmptUserId: SmtpDetails["EmailUserName"].ToString()
                    , SmptPassword: SmtpDetails["EmailPassword"].ToString()
                    , strSubtect: AddressDetail["Subject"].ToString()
                    , strBody: "Weekly Count already sent for date " + currDate + ".<br />Thanks & regards,<br />Auction-IT team."
                    , IsSendAttachment: false, path: null);
            }
            else if (ds.Tables.Count > 2 && status == true)
            {
                DataRow SmtpDetails = ds.Tables[ds.Tables.Count - 2].Rows[0];
                DataRow AddressDetail = ds.Tables[ds.Tables.Count - 1].Rows[0];

                string strMsg = "";

                if (ds.Tables[0].Rows.Count > 0)
                {
                    DataTable dt = ds.Tables[0];
                    strMsg = "<html><body><table border='0' style ='font-family:Calibri; font-size:15px;'><tr><td>Dear All,<br /><br />";
                    strMsg = strMsg + "Please find below the weekly Lead Disposition Count update of Unregistered Buyers.<br /><br />";
                    strMsg = strMsg + "<table border='1' style ='font-family:Calibri; font-size:15px;text-align:center;'>";
                    strMsg = strMsg + "<tr>";

                    foreach (DataColumn dc in dt.Columns)
                    {
                        strMsg = strMsg + "<td>" + dc.ColumnName + "</td>";
                    }
                    strMsg = strMsg + "</tr>";
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        strMsg = strMsg + "<tr>";
                        for (int c = 0; c < dt.Columns.Count; c++)
                        {
                            strMsg = strMsg + "<td style='text-align:center;'>" + dt.Rows[i][c].ToString() + "</td>";
                        }
                    }
                    strMsg = strMsg + "</tr>";
                    strMsg = strMsg + "</table><br><br>With Best Regards,<br>Auction-it Team<br><br><span style='font:8'>This is an auto generated email. Please do not reply on this.</span></td></tr></table></body></html>";
                }

                status = objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString()
                    , ToEmailId: AddressDetail["ToEmail"].ToString()
                    , CCEmailId: AddressDetail["CCEmail"].ToString()
                    , BCCEmailId: AddressDetail["BCCEmail"].ToString()
                    , SmtpHost: SmtpDetails["Host"].ToString()
                    , SmtpPort: Convert.ToInt32(SmtpDetails["Port"])
                    , IsSSLEnabled: false
                    , SmptUserId: SmtpDetails["EmailUserName"].ToString()
                    , SmptPassword: SmtpDetails["EmailPassword"].ToString()
                    , strSubtect: AddressDetail["Subject"].ToString()
                    , strBody: strMsg
                    , IsSendAttachment: false, path: null);
            }

            return status;
        }

        private bool SendUnregisteredAndRegisteredBuyerCount(string currDate)
        {
            bool status = true;

            DataSet ds = new DataSet();
            string msg = "";
            NotificationDatalayer objNotificationDatalayer = new NotificationDatalayer();
            status = objNotificationDatalayer.SendWeeklyCountofRegisteredAndUnregisteredBuyers(currDate, ref ds, ref msg);

            Notification objNotification = new Notification();

            if (!status)
            {
                status = objNotification.SendEmail(FromEmailId: strFromEmailId, FromDisplayName: strFromDisplayName
                    , ToEmailId: strToEmailId
                    , CCEmailId: strCCEmailId
                    , BCCEmailId: strBCCEmailId
                    , SmtpHost: strSmtpHost
                    , SmtpPort: intSmtpPort
                    , IsSSLEnabled: boolIsSSLEnabled
                    , SmptUserId: strSmptUserId
                    , SmptPassword: strSmptPassword
                    , strSubtect: "**Error while generating weekly report"
                    , strBody: "Error while generating weekly report is " + msg
                    , IsSendAttachment: false, path: null);
            }
            else if (ds.Tables.Count == 2 && status == true)
            {
                DataRow SmtpDetails = ds.Tables[ds.Tables.Count - 2].Rows[0];
                DataRow AddressDetail = ds.Tables[ds.Tables.Count - 1].Rows[0];

                status = objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString()
                    , ToEmailId: AddressDetail["ToEmail"].ToString()
                    , CCEmailId: AddressDetail["CCEmail"].ToString()
                    , BCCEmailId: AddressDetail["BCCEmail"].ToString()
                    , SmtpHost: SmtpDetails["Host"].ToString()
                    , SmtpPort: Convert.ToInt32(SmtpDetails["Port"])
                    , IsSSLEnabled: false
                    , SmptUserId: SmtpDetails["EmailUserName"].ToString()
                    , SmptPassword: SmtpDetails["EmailPassword"].ToString()
                    , strSubtect: AddressDetail["Subject"].ToString()
                    , strBody: "Weekly Count already sent for date " + currDate + ".<br />Thanks & regards,<br />Auction-IT team."
                    , IsSendAttachment: false, path: null);
            }
            else if (ds.Tables.Count > 2 && status == true)
            {
                DataRow SmtpDetails = ds.Tables[ds.Tables.Count - 2].Rows[0];
                DataRow AddressDetail = ds.Tables[ds.Tables.Count - 1].Rows[0];

                string strMsg = "";

                if (ds.Tables[0].Rows.Count > 0)
                {
                    DataTable dt = ds.Tables[0];
                    strMsg = "<html><body><table border='0' style ='font-family:Calibri; font-size:15px;'><tr><td>Dear All,<br /><br />";
                    strMsg = strMsg + "Please find below the weekly count update of Unregistered and Registered Buyers.<br /><br />";
                    strMsg = strMsg + "<table border='1' style ='font-family:Calibri; font-size:15px;text-align:center;'>";
                    strMsg = strMsg + "<tr>";
                    strMsg = strMsg + "<td>Particular</td>";
                    strMsg = strMsg + "<td>Net Unregistered Buyer Count</td>";
                    strMsg = strMsg + "<td>Net Registered Buyer Count</td>";
                    strMsg = strMsg + "</tr>";
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        strMsg = strMsg + "<tr>";
                        strMsg = strMsg + "<td>" + dt.Rows[i]["Particular"].ToString() + "</td>";
                        strMsg = strMsg + "<td style='text-align:center;'>" + dt.Rows[i]["Unregistered"].ToString() + "</td>";
                        strMsg = strMsg + "<td style='text-align:center;'>" + dt.Rows[i]["Registered"].ToString() + "</td>";
                        strMsg = strMsg + "</tr>";
                    }
                    strMsg = strMsg + "</table><br><br>With Best Regards,<br>Auction-it Team<br><br><span style='font:8'>This is an auto generated email. Please do not reply on this.</span></td></tr></table></body></html>";
                }

                status = objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString()
                    , ToEmailId: AddressDetail["ToEmail"].ToString()
                    , CCEmailId: AddressDetail["CCEmail"].ToString()
                    , BCCEmailId: AddressDetail["BCCEmail"].ToString()
                    , SmtpHost: SmtpDetails["Host"].ToString()
                    , SmtpPort: Convert.ToInt32(SmtpDetails["Port"])
                    , IsSSLEnabled: false
                    , SmptUserId: SmtpDetails["EmailUserName"].ToString()
                    , SmptPassword: SmtpDetails["EmailPassword"].ToString()
                    , strSubtect: AddressDetail["Subject"].ToString()
                    , strBody: strMsg
                    , IsSendAttachment: false, path: null);
            }

            return status;
        }

        public bool SendNotification(NotificationType notificationType)
        {
            ErrorEmail = ConfigurationManager.AppSettings["ErrorEmail"] != null ? ConfigurationManager.AppSettings["ErrorEmail"].ToString() : "";
            ErrorSubject = ConfigurationManager.AppSettings["ErrorSubject"] != null ? ConfigurationManager.AppSettings["ErrorSubject"].ToString() : "";
            InfoSubject = ConfigurationManager.AppSettings["InfoSubject"] != null ? ConfigurationManager.AppSettings["InfoSubject"].ToString() : "";
            BCCEmail = ConfigurationManager.AppSettings["BCCEmail"] != null ? ConfigurationManager.AppSettings["BCCEmail"].ToString() : "";
            bool result = false;
            NotificationDatalayer objNotificationDatalayer = new NotificationDatalayer();
            DataSet ds = objNotificationDatalayer.GetAuctionForNotification(notificationType);
            if (ds.Tables.Count > 3)
            {
                DataTable dtAuctionDetials = ds.Tables[0];
                DataTable dtClientNotification = ds.Tables[1];
                DataTable dtSetting = ds.Tables[2];
                DataTable dtSmtpDetails = ds.Tables[3];

                //if (NotificationType.NotificationPublished == notificationType) // 1
                // {
                //   sendPublishedAuctionMail(dtAuctionDetials, dtClientNotification, dtSetting, dtSmtpDetails.Rows[0], NotificationType.NotificationPublished,"Auction Published :");
                //}
                //else if (NotificationType.NotificationPaymentLink == notificationType) // 60
                //{
                //    sendPaymentNotification(dtAuctionDetials, dtClientNotification, dtSetting, dtSmtpDetails.Rows[0], NotificationType.NotificationPaymentLink, true); //Annual Subscription Charges for Auction IT // 2nd Reminder - Annual Subscription Charges for Auction IT    //3rd Reminder - Annual Subscription Charges for Auction IT
                //}

                if (NotificationType.NotificationSubscriptionSMS == notificationType) //18
                {
                    sendSubscriptionPaymentSMSNotification(dtAuctionDetials, dtClientNotification, dtSetting, dtSmtpDetails.Rows[0], notificationType, "SMS NOTIFICATION");
                }
                else if (NotificationType.NotificationSubscriptionEmail == notificationType) //17
                {
                    sendSubscriptionPaymentEmailNotification(dtAuctionDetials, dtClientNotification, dtSetting, dtSmtpDetails.Rows[0], notificationType, "Email NOTIFICATION");
                }
                else if (NotificationType.NotificationMapped == notificationType) //2
                {
                    sendPublishedAuctionMail(dtAuctionDetials, dtClientNotification, dtSetting, dtSmtpDetails.Rows[0], NotificationType.NotificationMapped, "Auction Notification ([[AuctionName]] & [[Date]]) ");
                }
                else if (NotificationType.NotificationAboutToStart == notificationType) // 3
                {
                    sendPublishedAuctionMail(dtAuctionDetials, dtClientNotification, dtSetting, dtSmtpDetails.Rows[0], NotificationType.NotificationAboutToStart, "Auction is about to start ([[AuctionName]] & [[Date]])");
                }
                else if (NotificationType.NotificationWinners == notificationType) // 4
                {
                    sendWinnerAuctionMail(dtAuctionDetials, dtClientNotification, dtSetting, dtSmtpDetails.Rows[0], NotificationType.NotificationWinners, " H1 Approval Status ([[AuctionName]] & [[Date]]) ");
                }
                else if (NotificationType.NotificationConcluded == notificationType) // 5
                {
                    sendConcludedAuctionMail(dtAuctionDetials, dtClientNotification, dtSetting, dtSmtpDetails.Rows[0], NotificationType.NotificationConcluded, " Auction Concluded ([[AuctionName]] & [[Date]]) ");
                }
                else if (NotificationType.NotificationHiBidder == notificationType) // 6
                {
                    sendH1BidderLotMail(dtAuctionDetials, dtClientNotification, dtSetting, dtSmtpDetails.Rows[0], NotificationType.NotificationHiBidder, " H1 BIDDER NOTIFICATION ");
                }

                else if (NotificationType.NotificationEmailForSOISentAfter3days == notificationType) // 10
                {

                    sendSOIEmails(dtAuctionDetials, dtClientNotification, dtSetting, dtSmtpDetails.Rows[0], NotificationType.NotificationEmailForSOISentAfter3days, "SOI SENT NOTIFICATION ");
                }
                else if (NotificationType.NotificationSMSForSOISentAfter7Days == notificationType) // 11
                {
                    //Greetings! Please scan and send back the SOI form to complete registration on www.auctionit.in. For any help call 8130597001.
                    sendSOISMS(dtAuctionDetials, dtClientNotification, dtSetting, dtSmtpDetails.Rows[0], NotificationType.NotificationSMSForSOISentAfter7Days, "SOI SENT NOTIFICATION ");

                }
                else if (NotificationType.NotificationNoParticipationIn3Month == notificationType) // 12 
                {
                    sendNoParticipationSMS(dtAuctionDetials, dtClientNotification, dtSetting, dtSmtpDetails.Rows[0], notificationType, "SMS to be Send");
                }
                else if (NotificationType.NorificationUpcomingAuctionSMSToRegister == notificationType || NotificationType.NorificationUpcomingAuctionSMSToUnRegister == notificationType) // 14, 15
                {
                    sendNoParticipationSMSNew(dtAuctionDetials, dtClientNotification, dtSetting, dtSmtpDetails.Rows[0], notificationType, "SMS to be Send");
                }
                else if (NotificationType.NotificationBuyerPreference == notificationType) // 13
                {

                    sendBuyerPreferenceEmails(dtAuctionDetials, dtClientNotification, dtSetting, dtSmtpDetails.Rows[0], NotificationType.NotificationBuyerPreference, "SENT NOTIFICATION ");
                }
                else if (NotificationType.NotificationClientWiseBuyersReport == notificationType) // 16
                {
                    if (System.DateTime.Now.Day == 6 && System.DateTime.Now.Hour == 2 && System.DateTime.Now.Minute < 10)
                    {
                        GenrateAndSendClientWiseBuyersReport(dtAuctionDetials, dtSmtpDetails.Rows[0],
                            NotificationType.NotificationClientWiseBuyersReport, "CLIENT WISE BUYERS REPORT");
                    }
                }
                else if (NotificationType.NorificationUpcomingAuctionEmail == notificationType) // 19
                {
                    sendUpcomingEmail(dtAuctionDetials, dtClientNotification, dtSetting, dtSmtpDetails.Rows[0], notificationType, "");
                }
                else if (NotificationType.HOTLead == notificationType) // 71
                {
                    sendHotLeadl(dtAuctionDetials, dtClientNotification, dtSetting, dtSmtpDetails.Rows[0], NotificationType.HOTLead, "Hot Lead Notification - Online Registration Form");
                }

                else if (NotificationType.HOTLeadReconnect == notificationType) // 71
                {
                    sendHotLeadlReset(dtAuctionDetials, dtClientNotification, dtSetting, dtSmtpDetails.Rows[0], NotificationType.HOTLeadReconnect, "Reminder: Hot Lead Notification ");
                }
                else if (NotificationType.SubscriptionForUnregisteredBuyerForPayLater == notificationType) // 84
                {
                    sendSubscriptionReminderForUnregisteredBuyerEmail(dtAuctionDetials, dtClientNotification, dtSetting, dtSmtpDetails.Rows[0], notificationType, "");
                }
                else if (NotificationType.SubscriptionReminderForUnregisteredBuyer == notificationType) // 85
                {
                    sendSubscriptionReminderForUnregisteredBuyerEmail(dtAuctionDetials, dtClientNotification, dtSetting, dtSmtpDetails.Rows[0], notificationType, "");
                }
                else if (NotificationType.RevisedSubscriptionAmountNotification == notificationType) // 86--Revised Subscription Amount Notification
                {
                    SendRevisedSubscriptionAmountNotificationEmail(dtAuctionDetials, dtClientNotification, dtSetting, dtSmtpDetails.Rows[0], notificationType, "");
                }
                else if (NotificationType.NewClientNotificationEmail == notificationType) //88
                {
                    SendNewClientNotificationEmail(dtAuctionDetials, dtClientNotification, dtSetting, dtSmtpDetails.Rows[0], notificationType, "");
                }
                else if(NotificationType.EmailSenttoAttendMaterialPrefSurvey == notificationType) //89
                {
                    SendEmailToAttendMaterialPrefSurvey(dtAuctionDetials, dtClientNotification, dtSetting, dtSmtpDetails.Rows[0], notificationType, "");
                }
                else if (NotificationType.ServiceInvoicePaymentReminderBeforeDueDate == notificationType) //90
                {
                    SendEmailForPaymentServiceInvoiceReminder(dtAuctionDetials, dtClientNotification, dtSetting, dtSmtpDetails.Rows[0], notificationType, "");
                }
                else if (NotificationType.ServiceInvoicePaymentReminderAfterDueDate == notificationType) //91
                {
                    SendEmailForPaymentServiceInvoiceReminder(dtAuctionDetials, dtClientNotification, dtSetting, dtSmtpDetails.Rows[0], notificationType, "");
                }
                //else if (NotificationType.NotificationCatalog == notificationType) // 7
                //{
                //    DataTable dtCatalogDetails = ds.Tables[4];
                //    sendCatalogNotification(dtAuctionDetials, dtClientNotification, dtSetting, dtSmtpDetails.Rows[0], NotificationType.NotificationCatalog, " Catalog ", dtCatalogDetails);
                //}
            }
            return result;
        }


        //Added by Anil on 15-10-2022

        private void SendRevisedSubscriptionAmountNotificationEmail(DataTable dtAuctionDetials, DataTable dtClientNotification, DataTable dtSetting, DataRow SmtpDetails, NotificationType notificationType, string p)
        {
            string errorMessage = "";
            Notification objNotification = new Notification();
            try
            {
                bool IsEmailSent = false;
                string StrTemplate = "";
                string Subject = "";
                string strTo = "";
                string ccEmail = "";
                int i = 0;



                foreach (DataRow row in dtAuctionDetials.Rows)
                {
                    IsEmailSent = false;
                    i = i + 1;

                    Console.WriteLine(i);

                    StringBuilder strMessage = new StringBuilder();
                    NotificationDatalayer objNotificationDatalayer = new NotificationDatalayer();
                    try
                    {

                        StrTemplate = "<span style ='font-family:Calibri; font-size:15px;'>" + row["EmailTemplate"].ToString() + "</span>";
                        Subject = row["EmailSubject"].ToString();
                        strTo = row["EmailId"].ToString();
                        ccEmail = row["CCEmail"].ToString();
                        if (row["IsEmailSent"] != null && row["IsEmailSent"].ToString() == "False")
                        {
                            IsEmailSent = false;
                            strMessage.Clear();
                            strMessage.Append(StrTemplate);
                            IsEmailSent = objNotification.SendSubscriptionEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString(), ToEmailId: strTo, CCEmailId: ccEmail, BCCEmailId: BCCEmail, SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(),
                                                   SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: Subject, strBody: strMessage.ToString(), IsSendAttachment: false, path: null);

                            objNotificationDatalayer.AddUpdateNotificationLog(0, Convert.ToInt32(notificationType), row["UserId"].ToString(), IsEmailSent, false, strTo, "", "", false, "0", "0", strMessage.ToString());
                        }
                    }
                    catch (Exception ex)
                    {
                        errorMessage = ex.ToString();
                        objNotification.SendSubscriptionEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString(), ToEmailId: ErrorEmail, CCEmailId: null, BCCEmailId: null,
                                                 SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(), SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: InfoSubject, strBody: errorMessage, IsSendAttachment: false, path: null);
                        objNotificationDatalayer.AddUpdateNotificationLog(0, Convert.ToInt32(notificationType), row["UserId"].ToString(), IsEmailSent, false, strTo, "", "", true, "0", "0", errorMessage);
                    }
                }
            }
            catch (Exception ex)
            {
                errorMessage = ex.ToString();
                objNotification.SendSubscriptionEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString(), ToEmailId: ErrorEmail, CCEmailId: null, BCCEmailId: null,
                                         SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(), SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: InfoSubject, strBody: errorMessage, IsSendAttachment: false, path: null);
            }
        }

        //End Added by Anil on 15-10-2022

        //Added by Anil on 24-04-2024
        private void SendNewClientNotificationEmail(DataTable dtAuctionDetials, DataTable dtClientNotification, DataTable dtSetting, DataRow SmtpDetails, NotificationType notificationType, string p)
        {
            string errorMessage = "";
            Notification objNotification = new Notification();
            try
            {
                bool IsEmailSent = false;
                string StrTemplate = "";
                string Subject = "";
                string strTo = "";
                string ccEmail = "";
                string bccEmail = "";
                int i = 0;

                foreach (DataRow row in dtAuctionDetials.Rows)
                {
                    IsEmailSent = false;
                    i = i + 1;

                    Console.WriteLine(i);

                    StringBuilder strMessage = new StringBuilder();
                    NotificationDatalayer objNotificationDatalayer = new NotificationDatalayer();
                    try
                    {
                        StrTemplate = "<span style ='font-family:Calibri; font-size:15px;'>" + row["EmailTemplate"].ToString() + "</span>";
                        Subject = row["EmailSubject"].ToString();
                        strTo = row["EmailId"].ToString();
                        ccEmail = row["CCEmail"].ToString();
                        bccEmail = row["BCCEmail"].ToString();
                        if (row["IsEmailSent"] != null && Convert.ToBoolean(row["IsEmailSent"].ToString()))
                        {
                            IsEmailSent = false;
                            strMessage.Clear();
                            strMessage.Append(StrTemplate);
                            IsEmailSent = objNotification.SendSubscriptionEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString(), ToEmailId: strTo, CCEmailId: ccEmail, BCCEmailId: bccEmail, SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(),
                                                   SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: Subject, strBody: strMessage.ToString(), IsSendAttachment: false, path: null, "NewClientNotification");

                            objNotificationDatalayer.AddUpdateNotificationLog(0, Convert.ToInt32(notificationType), row["UserId"].ToString(), IsEmailSent, false, strTo, "", "", false, "0", "0", strMessage.ToString());
                        }
                    }
                    catch (Exception ex)
                    {
                        errorMessage = ex.ToString();
                        objNotification.SendSubscriptionEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString(), ToEmailId: ErrorEmail, CCEmailId: null, BCCEmailId: null,
                                                 SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(), SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: InfoSubject, strBody: errorMessage, IsSendAttachment: false, path: null, "NewClientNotification");
                        objNotificationDatalayer.AddUpdateNotificationLog(0, Convert.ToInt32(notificationType), row["UserId"].ToString(), IsEmailSent, false, strTo, "", "", true, "0", "0", errorMessage);
                    }
                }
            }
            catch (Exception ex)
            {
                errorMessage = ex.ToString();
                objNotification.SendSubscriptionEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString(), ToEmailId: ErrorEmail, CCEmailId: null, BCCEmailId: null,
                                         SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(), SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: InfoSubject, strBody: errorMessage, IsSendAttachment: false, path: null, "NewClientNotification");
            }
        }

        //End Added by Anil on 24-04-2024

        private string Base64Encode(string plainText)
        {
            var plainTextBytes = System.Text.Encoding.UTF8.GetBytes(plainText);
            return System.Convert.ToBase64String(plainTextBytes);
        }

        private void sendHotLeadl(DataTable dtAuctionDetials, DataTable dtClientNotification, DataTable dtSetting, DataRow SmtpDetails, NotificationType notificationType, string Subject)
        {
            Notification objNotification = new Notification();
            try
            {
                if (dtAuctionDetials != null && dtAuctionDetials.Rows.Count > 0)
                {
                    StringBuilder strBodytemp = new StringBuilder();
                    string strBodyMessage = "";
                    string strBody =
                        "<div> Hi Team, <br><br> Below mentioned prospective buyer has dropped from online registration form journey.<br><br> Please contact immediately to assist him in completing the form.<br><br> <table border='1'><tr style='background-color:gray; color:#fff; font-weight:bold;'><th style='text-align:left;'>Full Name </th> <th style='text-align:left;'>Email Id</th><th style='text-align:left;'>Contact Number </th><th style='text-align:left;'>Whatsapp No. </th></tr>";
                    foreach (DataRow row in dtAuctionDetials.Rows)
                    {
                        strBodytemp = new StringBuilder();
                        strBodytemp.Append("<tr><td style='text-align:left;'>" + row["FullName"].ToString() +
                                           "</td> <td style='text-align:left;'>" + row["RegisteredEmail"].ToString() +
                                           "</td><td  style='text-align:left;'>" + row["ContactNumber"].ToString() +
                                           "</td><td  style='text-align:left;'> " + row["WhatsappNo"].ToString() + "</td></tr> ");

                        strBodyMessage = strBody + strBodytemp.ToString() +
                                  "</table> <br><br> Thanks & regards,<br>Auction-IT team.</div>";
                        objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString()
                            , ToEmailId: row["Emailid"].ToString(), CCEmailId: row["CCEmail"].ToString(), BCCEmailId: "", SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(),
                            SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: Subject, strBody: strBodyMessage.ToString(), IsSendAttachment: false, path: null);
                    }
                }
            }
            catch (Exception)
            {
                throw;
            }
        }
        private void sendHotLeadlReset(DataTable dtAuctionDetials, DataTable dtClientNotification, DataTable dtSetting, DataRow SmtpDetails, NotificationType notificationType, string Subject)
        {
            Notification objNotification = new Notification();
            try
            {
                if (dtAuctionDetials != null && dtAuctionDetials.Rows.Count > 0)
                {
                    StringBuilder strBodytemp = new StringBuilder();
                    string strBodyMessage = "";
                    string strBody =
                        "<div> Hi Team, <br><br> Assigned Hot lead is still pending, Please contact the same.<br><br> <table border='1'><tr style='background-color:gray; color:#fff; font-weight:bold;'><th style='text-align:left;'>Full Name </th> <th style='text-align:left;'>Email Id</th><th style='text-align:left;'>Contact Number </th><th style='text-align:left;'>Whatsapp No. </th></tr>";




                    foreach (DataRow row in dtAuctionDetials.Rows)
                    {
                        strBodytemp = new StringBuilder();
                        strBodytemp.Append("<tr><td style='text-align:left;'>" + row["FullName"].ToString() +
                                       "</td> <td style='text-align:left;'>" + row["RegisteredEmail"].ToString() +
                                       "</td><td  style='text-align:left;'>" + row["ContactNumber"].ToString() +
                                       "</td><td  style='text-align:left;'> " + row["WhatsappNo"].ToString() + "</td></tr> ");

                        strBodyMessage = strBody + strBodytemp.ToString() +
                                  "</table> <br><br> Thanks & regards,<br>Auction-IT team.</div>";
                        objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString()
                            , ToEmailId: row["Emailid"].ToString(), CCEmailId: row["CCEmail"].ToString(), BCCEmailId: "", SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(),
                            SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: Subject, strBody: strBodyMessage.ToString(), IsSendAttachment: false, path: null);
                    }
                }
            }
            catch (Exception e)
            {
                throw e;
            }
        }

        private void sendBuyerPreferenceEmails(DataTable dtAuctionDetials, DataTable dtClientNotification, DataTable dtSetting, DataRow SmtpDetails, NotificationType notificationType, string p)
        {
            string errorMessage = "";
            Notification objNotification = new Notification();
            try
            {
                bool IsEmailSent = false;
                //bool IsSMSSent = false;

                string StrTemplate = "";
                string Subject = "";
                string surveyURL = "";
                string BidderCompId = "";
                string BidderCompId64 = "";
                string strTo = "";
                int i = 0;
                foreach (DataRow row in dtAuctionDetials.Rows)
                {
                    //IsSMSSent = false;
                    IsEmailSent = false;
                    i = i + 1;

                    StringBuilder strMessage = new StringBuilder();
                    NotificationDatalayer objNotificationDatalayer = new NotificationDatalayer();
                    try
                    {
                        StrTemplate = "<span style ='font-family:Calibri; font-size:15px;'>" + row["EmailTemplate"].ToString() + "</span>";
                        Subject = row["EmailSubject"].ToString();
                        surveyURL = row["surveyURL"].ToString();
                        BidderCompId = row["BidderCompId"].ToString() + "|Auctionit";
                        BidderCompId64 = Base64Encode(BidderCompId);
                        surveyURL = surveyURL.Replace("$BidderCompId$", BidderCompId64);
                        surveyURL = "<a href='" + surveyURL + "'>FILL UP THE FORM</a> ";
                        strTo = row["EmailId"].ToString();

                        //,,,,,,

                        if (surveyURL.ToLower().Contains("auctionit-new-testing.intellicomcenters.com"))
                        {
                            if ((i % 7) == 0)
                            {
                                strTo = "madhav.garg@jindalx.com";
                            }
                            else if ((i % 7) == 1)
                            {
                                strTo = "m.islam@auctionit.in";
                            }
                            else if ((i % 7) == 2)
                            {
                                strTo = "pawan.kumar@jindalx.com";
                            }
                            else if ((i % 7) == 3)
                            {
                                strTo = "manoj.matai@jindalx.com";
                            }
                            else if ((i % 7) == 4)
                            {
                                strTo = "narendra.sharma@jindalx.com";
                            }
                            else if ((i % 7) == 5)
                            {
                                strTo = "devanshu.machan@jindalx.com";
                            }
                            else if ((i % 7) == 6)
                            {
                                strTo = "Ajeet.Singh@auctionit.in";
                            }
                        }
                        if (row["IsEmailSent"] != null && !Convert.ToBoolean(row["IsEmailSent"].ToString()))
                        {
                            IsEmailSent = false;
                            strMessage.Clear();
                            strMessage.Append(StrTemplate);
                            strMessage.Replace("$BidderCompanyName$", row["CompanyName"].ToString());
                            strMessage.Replace("$FILL UP THE FORM$", surveyURL);
                            IsEmailSent = objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString(), ToEmailId: strTo, CCEmailId: "", BCCEmailId: BCCEmail, SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(),
                                                   SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: Subject, strBody: strMessage.ToString(), IsSendAttachment: false, path: null);

                            objNotificationDatalayer.AddUpdateNotificationLog(0, Convert.ToInt32(notificationType), row["UserId"].ToString(), IsEmailSent, false, strTo, "", "", false, "0", "0", strMessage.ToString());
                        }
                    }
                    catch (Exception ex)
                    {
                        errorMessage = ex.ToString();
                        objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString(), ToEmailId: ErrorEmail, CCEmailId: null, BCCEmailId: null,
                                                 SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(), SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: InfoSubject, strBody: errorMessage, IsSendAttachment: false, path: null);
                        objNotificationDatalayer.AddUpdateNotificationLog(0, Convert.ToInt32(notificationType), row["UserId"].ToString(), IsEmailSent, false, strTo, "", "", true, "0", "0", errorMessage);
                    }
                }
            }
            catch (Exception ex)
            {
                errorMessage = ex.ToString();
                objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString(), ToEmailId: ErrorEmail, CCEmailId: null, BCCEmailId: null,
                                         SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(), SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: InfoSubject, strBody: errorMessage, IsSendAttachment: false, path: null);
            }
        }

        private void sendSubscriptionPaymentReminderForUnregisterBuyer(DataTable dtAuctionDetials, DataTable dtClientNotification, DataTable dtSetting, DataRow SmtpDetails, NotificationType notificationType, string p)
        {
            string errorMessage = "";
            Notification objNotification = new Notification();
            try
            {
                bool IsEmailSent = false;
                string StrTemplate = "";
                string Subject = "";
                string strTo = "";
                int i = 0;
                foreach (DataRow row in dtAuctionDetials.Rows)
                {
                    IsEmailSent = false;
                    i = i + 1;

                    Console.WriteLine(i);

                    StringBuilder strMessage = new StringBuilder();
                    NotificationDatalayer objNotificationDatalayer = new NotificationDatalayer();
                    try
                    {
                        StrTemplate = "<span style ='font-family:Calibri; font-size:15px;'>" + row["EmailTemplate"].ToString() + "</span>";
                        Subject = row["EmailSubject"].ToString();
                        strTo = row["EmailId"].ToString();

                        if (row["IsEmailSent"] != null && !Convert.ToBoolean(row["IsEmailSent"].ToString()))
                        {
                            IsEmailSent = false;
                            strMessage.Clear();
                            strMessage.Append(StrTemplate);
                            IsEmailSent = objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString(), ToEmailId: strTo, CCEmailId: "", BCCEmailId: BCCEmail, SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(),
                                                   SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: Subject, strBody: strMessage.ToString(), IsSendAttachment: false, path: null);

                            objNotificationDatalayer.AddUpdateNotificationLog(0, Convert.ToInt32(notificationType), row["UserId"].ToString(), IsEmailSent, false, strTo, "", "", false, "0", "0", strMessage.ToString());
                        }
                    }
                    catch (Exception ex)
                    {
                        errorMessage = ex.ToString();
                        objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString(), ToEmailId: ErrorEmail, CCEmailId: null, BCCEmailId: null,
                                                 SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(), SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: InfoSubject, strBody: errorMessage, IsSendAttachment: false, path: null);
                        objNotificationDatalayer.AddUpdateNotificationLog(0, Convert.ToInt32(notificationType), row["UserId"].ToString(), IsEmailSent, false, strTo, "", "", true, "0", "0", errorMessage);
                    }
                }
            }
            catch (Exception ex)
            {
                errorMessage = ex.ToString();
                objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString(), ToEmailId: ErrorEmail, CCEmailId: null, BCCEmailId: null,
                                         SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(), SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: InfoSubject, strBody: errorMessage, IsSendAttachment: false, path: null);
            }
        }


        private void sendUpcomingEmail(DataTable dtAuctionDetials, DataTable dtClientNotification, DataTable dtSetting, DataRow SmtpDetails, NotificationType notificationType, string p)
        {
            string errorMessage = "";
            string LotId = "0";
            Notification objNotification = new Notification();
            try
            {
                bool IsEmailSent = false;
                string StrTemplate = "";
                string Subject = "";
                string strTo = "";
                int i = 0;
                foreach (DataRow row in dtAuctionDetials.Rows)
                {
                    IsEmailSent = false;
                    i = i + 1;

                    Console.WriteLine(i);

                    StringBuilder strMessage = new StringBuilder();
                    NotificationDatalayer objNotificationDatalayer = new NotificationDatalayer();
                    try
                    {
                        StrTemplate = "<span style ='font-family:Calibri; font-size:15px;'>" + row["EmailTemplate"].ToString() + "</span>";
                        Subject = row["EmailSubject"].ToString();
                        strTo = row["EmailId"].ToString();


                        if (row["EmailSMSConfigId"] != null)
                        {
                            LotId = row["EmailSMSConfigId"].ToString().Trim();

                        }

                        if (row["IsEmailSent"] != null && !Convert.ToBoolean(row["IsEmailSent"].ToString()))
                        {
                            IsEmailSent = false;
                            strMessage.Clear();
                            strMessage.Append(StrTemplate);
                            IsEmailSent = objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString(), ToEmailId: strTo, CCEmailId: "", BCCEmailId: BCCEmail, SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(),
                                                   SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: Subject, strBody: strMessage.ToString(), IsSendAttachment: false, path: null);

                            objNotificationDatalayer.AddUpdateNotificationLog(0, Convert.ToInt32(notificationType), row["UserId"].ToString(), IsEmailSent, false, strTo, "", "", false, LotId, "0", strMessage.ToString());
                        }
                    }
                    catch (Exception ex)
                    {
                        errorMessage = ex.ToString();
                        objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString(), ToEmailId: ErrorEmail, CCEmailId: null, BCCEmailId: null,
                                                 SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(), SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: InfoSubject, strBody: errorMessage, IsSendAttachment: false, path: null);
                        objNotificationDatalayer.AddUpdateNotificationLog(0, Convert.ToInt32(notificationType), row["UserId"].ToString(), IsEmailSent, false, strTo, "", "", true, LotId, "0", errorMessage);
                    }
                }
            }
            catch (Exception ex)
            {
                errorMessage = ex.ToString();
                objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString(), ToEmailId: ErrorEmail, CCEmailId: null, BCCEmailId: null,
                                         SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(), SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: InfoSubject, strBody: errorMessage, IsSendAttachment: false, path: null);
            }
        }

        private void sendSubscriptionPaymentEmailNotification(DataTable dtAuctionDetials, DataTable dtClientNotification, DataTable dtSetting, DataRow SmtpDetails, NotificationType notificationType, string p)
        {
            int auctionid = Convert.ToInt32(DateTime.Today.Year.ToString("0000") + DateTime.Today.Month.ToString("00") + DateTime.Today.Day.ToString("00"));
            string errorMessage = "";
            Notification objNotification = new Notification();
            try
            {
                bool IsEmailSent = false;
                //bool IsSMSSent = false;

                string emailbody = "";
                string Subject = "";
                string strTo = "";
                int i = 0;
                DateTime registrationdate;
                foreach (DataRow row in dtAuctionDetials.Rows)
                {
                    //IsSMSSent = false;
                    IsEmailSent = false;
                    i = i + 1;
                    Console.WriteLine(i);
                    StringBuilder strMessage = new StringBuilder();
                    NotificationDatalayer objNotificationDatalayer = new NotificationDatalayer();
                    try
                    {
                        //emailbody = row["EmailTemplate"].ToString();
                        Subject = row["EmailSubject"].ToString();
                        strTo = row["EmailID"].ToString();
                        registrationdate = Convert.ToDateTime(row["registrationdate"]);

                        emailbody = "<span style ='font-family:Calibri; font-size:15px;'>";
                        emailbody = emailbody + "Dear $BidderCompanyName$,<br /> <br />";

                        emailbody = emailbody + "Greetings from www.auctionit.in, the preferred and trusted portal to buy surplus prime, scrap and rejected material of your choice from premier manufacturing institutions. <br /><br />";

                        //if (registrationdate < Convert.ToDateTime("2020-10-01"))
                        //{

                        //    emailbody = emailbody + "Please refer to our previous communication in this regard. ";
                        //    emailbody = emailbody + "Your subscription fees of Rs. $SubscriptionAmountWithGST$/- towards Auction-it for FY $FY$ was due by $LastDateToPayAmount$.";
                        //    emailbody = emailbody + "Please pay immediately to enjoy uninterrupted use of auction services<br /><br />";
                        //    emailbody = emailbody + "<table border=1 style ='font-family:Calibri; font-size:15px;background-color:#DDEBF7'>";
                        //    emailbody = emailbody + "<tr ><td><span><strong>a. Subscription fees for FY $FY$</strong></span></td><td style='text-align:right'><span><strong>Rs.$SubscriptionAmount$</strong></span></td></tr>";
                        //    emailbody = emailbody + "<tr ><td><span><strong>b. Special Covid Discount</strong></span></td><td style='text-align:right'><span><strong>Rs.$Discount$</strong></span></td></tr>";
                        //    emailbody = emailbody + "<tr ><td><span><strong>c. Credit balance from last payment</strong></span></td><td style='text-align:right'><span><strong>Rs.$Adjustment$</strong></span></td></tr>";
                        //    emailbody = emailbody + "<tr ><td><span><strong>d. Balance due [a-b-c]</strong></span></td><td style='text-align:right'><span><strong>Rs.$SubscriptionAmountWithoutGST$</strong></span></td></tr>";
                        //    emailbody = emailbody + "<tr ><td><span><strong>e. GST [18% of d]</strong></span></td><td style='text-align:right'><span><strong>Rs.$GST$</strong></span></td></tr>";
                        //    emailbody = emailbody + "<tr ><td><span><strong>f. Total [d + e]</strong></span></td><td style='text-align:right'><span><strong>Rs.$SubscriptionAmountWithGST$</strong></span></td></tr></table><br /><br />";
                        //}
                        //else if (registrationdate >= Convert.ToDateTime("2020-10-01"))
                        //{

                        //emailbody = emailbody + "Please refer to our previous communication in this regard. Your subscription fees of Rs. $SubscriptionAmountWithGST$ towards Auction-it for FY $FY$ was due by 15-July-2021. Please pay immediately to enjoy uninterrupted use of auction services. <br /> <br />";



                        //emailbody = emailbody + "<table border=1 style ='font-family:Calibri; font-size:15px;background-color:#DDEBF7'>";
                        //emailbody = emailbody + "<tr ><td><span><strong>a. Subscription fees for FY $FY$</strong></span></td><td style='text-align:right'><span><strong>Rs.$SubscriptionAmount$</strong></span></td></tr>";
                        //emailbody = emailbody + "<tr ><td><span><strong>b. Credit balance from last payment </strong></span></td><td style='text-align:right'><span><strong>Rs.0.00</strong></span></td></tr>";
                        //emailbody = emailbody + "<tr ><td><span><strong>c. Balance due [a-b]</strong></span></td><td style='text-align:right'><span><strong>Rs.$SubscriptionAmount$</strong></span></td></tr>";

                        //emailbody = emailbody + "<tr ><td><span><strong>d. GST [18% of c]</strong></span></td><td style='text-align:right'><span><strong>Rs.$GST$</strong></span></td></tr>";
                        //emailbody = emailbody + "<tr ><td><span><strong>e. Total [c + d]</strong></span></td><td style='text-align:right'><span><strong>Rs.$SubscriptionAmountWithGST$</strong></span></td></tr></table><br /><br />";
                        //  }

                        // email template for FY 2022- 2023
                        emailbody = emailbody + "Please pay your due subscription fees as below by $LastDateToPayAmount$ to enjoy uninterrupted use of auction services.<br /> <br />";

                        emailbody = emailbody + "<table border=1 style ='font-family:Calibri; font-size:15px;background-color:#DDEBF7'>";
                        emailbody = emailbody + "<tr ><td><span><strong>a. Subscription fees for FY $FY$</strong></span></td><td style='text-align:right'><span><strong>Rs.$SubscriptionAmount$</strong></span></td></tr>";
                        emailbody = emailbody + "<tr ><td><span><strong>b. Credit balance from last payment </strong></span></td><td style='text-align:right'><span><strong>Rs.$Adjustment$</strong></span></td></tr>";
                        emailbody = emailbody + "<tr ><td><span><strong>c. Balance due [a-b]</strong></span></td><td style='text-align:right'><span><strong>Rs.$SubscriptionAmountWithoutGST$</strong></span></td></tr>";

                        emailbody = emailbody + "<tr ><td><span><strong>d. GST [18% of c]</strong></span></td><td style='text-align:right'><span><strong>Rs.$GST$</strong></span></td></tr>";
                        emailbody = emailbody + "<tr ><td><span><strong>e. Total [c + d]</strong></span></td><td style='text-align:right'><span><strong>Rs.$SubscriptionAmountWithGST$</strong></span></td></tr></table><br /><br />";


                        emailbody = emailbody + "This amount can be paid by <a href='https://bit.ly/2Zt00xV'> Clicking Here </a> or logging in on your Auction-it portal account or transfer payment in following bank account: <br /><br />";

                        emailbody = emailbody + "<table border=1 style ='font-family:Calibri; font-size:15px;background-color:#DDEBF7'> ";
                        emailbody = emailbody + "<tr ><td><span><strong>Beneficiary Name</strong></span></td><td><span><strong>iCom Analytics Limited</strong></span></td></tr>";
                        emailbody = emailbody + "<tr ><td><span><strong>Bank Name</strong></span></td><td><span><strong>ICICI Bank Limited</strong></span></td></tr>";
                        emailbody = emailbody + "<tr ><td><span><strong>Branch</strong></span></td><td><span><strong>Sector-5 (MLU), Dwarka, New Delhi</strong></span></td></tr>";
                        emailbody = emailbody + "<tr ><td><span><strong>Current Account No.</strong></span></td><td><span><strong>025005500696</strong></span></td></tr>";
                        emailbody = emailbody + "<tr ><td><span><strong>IFSC Code</strong></span></td><td><span><strong>ICIC0000250</strong></span></td></tr></table><br /><br />";
                        emailbody = emailbody + "Please email subscription@auctionit.in or call us at 8130597001 for any assistance or clarification with this fee payment.<br /><br />";
                        emailbody = emailbody + "Best regards,<br />Ajeet Kumar Singh <br />Head – Service Delivery <br><br> $whatsUpFooter$";

                        //if (strTo.ToLower().Contains("@jindalx.com"))
                        //{
                        //    if ((i % 4) == 0)
                        //    {
                        //        strTo = "ashish.kumar@jindalx.com";
                        //    }
                        //    else if ((i % 4) == 1)
                        //    {
                        //        strTo = "m.islam@auctionit.in";
                        //    }
                        //    else if ((i % 4) == 2)
                        //    {
                        //        strTo = "arun.sharma@jindalx.com";
                        //    }
                        //    else if ((i % 4) == 3)
                        //    {
                        //        strTo = "vijay.kumar@jindalx.com";
                        //    }                            
                        //}

                        //if (row["IsEmailSent"] != null && !Convert.ToBoolean(row["IsEmailSent"].ToString()))
                        {
                            IsEmailSent = false;
                            strMessage.Clear();
                            strMessage.Append(emailbody);
                            strMessage.Replace("$BidderCompanyName$", row["BidderCompanyName"].ToString());
                            strMessage.Replace("$FY$", row["FY"].ToString());
                            strMessage.Replace("$SubscriptionAmount$", row["SubscriptionAmount"].ToString());
                            strMessage.Replace("$Discount$", row["Discount"].ToString());
                            strMessage.Replace("$Adjustment$", row["Adjustment"].ToString());
                            strMessage.Replace("$SubscriptionAmountWithoutGST$", row["SubscriptionAmountWithoutGST"].ToString());
                            strMessage.Replace("$GST$", row["GST"].ToString());
                            strMessage.Replace("$SubscriptionAmountWithGST$", row["SubscriptionAmountWithGST"].ToString());
                            strMessage.Replace("$LastDateToPayAmount$", row["LastDateToPayAmount"].ToString());
                            strMessage.Replace("$SubscriptionPeriod$", row["SubscriptionPeriod"].ToString());

                            strimage = objNotificationDatalayer.GetTrakingImage(-auctionid, Convert.ToInt32(row["UserId"]), Convert.ToInt32(row["BidderCompId"]), Convert.ToInt32(NotificationType.NotificationSubscriptionEmail), row["EmailId"].ToString());
                            WhatsUpTest = strMessage.ToString().Replace("$whatsUpFooter$", strimage);

                            IsEmailSent = objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString(), ToEmailId: strTo, CCEmailId: "", BCCEmailId: BCCEmail, SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(),
                                                   SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: Subject, strBody: WhatsUpTest.ToString(), IsSendAttachment: false, path: null);

                            objNotificationDatalayer.AddUpdateNotificationLog(-auctionid, Convert.ToInt32(notificationType), row["UserId"].ToString(), IsEmailSent, false, strTo, "", "", false, "0", "0", strMessage.ToString());
                        }

                    }
                    catch (Exception ex)
                    {
                        errorMessage = ex.ToString();
                        objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString(), ToEmailId: ErrorEmail, CCEmailId: null, BCCEmailId: null,
                                                 SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(), SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: InfoSubject, strBody: errorMessage, IsSendAttachment: false, path: null);
                        objNotificationDatalayer.AddUpdateNotificationLog(-auctionid, Convert.ToInt32(notificationType), row["UserId"].ToString(), IsEmailSent, false, strTo, "", "", true, "0", "0", errorMessage);
                    }
                }
            }
            catch (Exception ex)
            {
                errorMessage = ex.ToString();
                objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString(), ToEmailId: ErrorEmail, CCEmailId: null, BCCEmailId: null,
                                         SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(), SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: InfoSubject, strBody: errorMessage, IsSendAttachment: false, path: null);
            }
        }


        //Added by Anil on 23-08-2022

        private void sendSubscriptionReminderForUnregisteredBuyerEmail(DataTable dtAuctionDetials, DataTable dtClientNotification, DataTable dtSetting, DataRow SmtpDetails, NotificationType notificationType, string p)
        {
            string errorMessage = "";
            Notification objNotification = new Notification();
            try
            {
                bool IsEmailSent = false;
                string StrTemplate = "";
                string Subject = "";
                string strTo = "";
                string ccEmail = "";
                int i = 0;

                //if (dtClientNotification != null)
                //{
                //    if (dtClientNotification.Rows.Count > 0)
                //    {
                //        if ((dtClientNotification.Rows[0]["SendEmail"]).ToString() == "True")
                //        {
                //            StrTemplate = dtClientNotification.Rows[0]["EmailTemplate"].ToString();
                //            Subject = dtClientNotification.Rows[0]["EmailSubject"].ToString();
                //        }
                //    }


                //}

                foreach (DataRow row in dtAuctionDetials.Rows)
                {
                    IsEmailSent = false;
                    i = i + 1;

                    Console.WriteLine(i);

                    StringBuilder strMessage = new StringBuilder();
                    NotificationDatalayer objNotificationDatalayer = new NotificationDatalayer();
                    try
                    {

                        StrTemplate = "<span style ='font-family:Calibri; font-size:15px;'>" + row["EmailTemplate"].ToString() + "</span>";
                        Subject = row["EmailSubject"].ToString();
                        strTo = row["EmailId"].ToString();
                        ccEmail = row["CCEmail"].ToString();
                        if (row["IsEmailSent"] != null && row["IsEmailSent"].ToString() == "0")
                        {
                            IsEmailSent = false;
                            strMessage.Clear();
                            strMessage.Append(StrTemplate);
                            IsEmailSent = objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString(), ToEmailId: strTo, CCEmailId: ccEmail, BCCEmailId: BCCEmail, SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(),
                                                   SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: Subject, strBody: strMessage.ToString(), IsSendAttachment: false, path: null);

                            objNotificationDatalayer.AddUpdateNotificationLog(0, Convert.ToInt32(notificationType), row["UserId"].ToString(), IsEmailSent, false, strTo, "", "", false, "0", "0", strMessage.ToString());
                        }
                    }
                    catch (Exception ex)
                    {
                        errorMessage = ex.ToString();
                        objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString(), ToEmailId: ErrorEmail, CCEmailId: null, BCCEmailId: null,
                                                 SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(), SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: InfoSubject, strBody: errorMessage, IsSendAttachment: false, path: null);
                        objNotificationDatalayer.AddUpdateNotificationLog(0, Convert.ToInt32(notificationType), row["UserId"].ToString(), IsEmailSent, false, strTo, "", "", true, "0", "0", errorMessage);
                    }
                }
            }
            catch (Exception ex)
            {
                errorMessage = ex.ToString();
                objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString(), ToEmailId: ErrorEmail, CCEmailId: null, BCCEmailId: null,
                                         SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(), SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: InfoSubject, strBody: errorMessage, IsSendAttachment: false, path: null);
            }
        }

        //End Added by Anil on 23-08-2022
        private void GenrateAndSendClientWiseBuyersReport(DataTable dtData, DataRow SmtpDetails,
            NotificationType notificationType, string Subject)
        {
            DateTime varDateTime = DateTime.Now.Date.AddMonths(-1);

            int month = varDateTime.Month;
            int year = varDateTime.Year;

            Notification objNotification = new Notification();
            string strFileNameMonth = varDateTime.ToString("MMM-yyyy");
            string FileName = "ClientWiseBuyersReport_" + strFileNameMonth + ".xlsx";
            string strpath = AppDomain.CurrentDomain.BaseDirectory;
            string ToEmailIds = "arun.sharma@jindalx.com";
            string BCCEmailIds = "";
            string CCEmailIds = "Arun.Sharma@jindalx.com";

            ToEmailIds = ConfigurationManager.AppSettings["ClientMonthalyTo"] != null ? ConfigurationManager.AppSettings["ClientMonthalyTo"].ToString() : "";
            BCCEmailIds = ConfigurationManager.AppSettings["ClientMonthalyBCC"] != null ? ConfigurationManager.AppSettings["ClientMonthalyBCC"].ToString() : "";
            CCEmailIds = ConfigurationManager.AppSettings["ClientMonthalyCC"] != null ? ConfigurationManager.AppSettings["ClientMonthalyCC"].ToString() : "";

            string strMsgBody =
                " Dear Sir, Please find attached excel file of client wise buyer report.<br><br><br>Thanks,<br> Auction-IT Team.";
            Notification.GenarateExcelFileOfClientWiseBuyersReport(dtData, strpath, FileName);
            try
            {
                //NonJslCCEmailids = string.Join(",", Emailcontact.Distinct());



                bool IsEmailSent = objNotification.SendEmail
                (FromEmailId: SmtpDetails["EmailUserName"].ToString(),
                    FromDisplayName: SmtpDetails["DisplayName"].ToString(),
                    ToEmailId: ToEmailIds,
                    BCCEmailId: BCCEmailIds,
                    CCEmailId: CCEmailIds,
                    SmtpHost: SmtpDetails["Host"].ToString(),
                    SmtpPort: Convert.ToInt32(SmtpDetails["Port"]),
                    IsSSLEnabled: false,
                    SmptUserId: SmtpDetails["EmailUserName"].ToString(),
                    SmptPassword: SmtpDetails["EmailPassword"].ToString(),
                    strSubtect: Subject,
                    strBody: strMsgBody.ToString(),
                    IsSendAttachment: true,
                    path: strpath + FileName);

                NotificationDatalayer objNotificationDatalayer = new NotificationDatalayer();
                objNotificationDatalayer.AddUpdateNotificationLog(month, Convert.ToInt32(notificationType), year.ToString(),
                    IsEmailSent, false, ToEmailIds, CCEmailIds, BCCEmailIds, false, "", "", strMsgBody.ToString());

            }
            catch (Exception ex)
            {
                NotificationDatalayer objNotificationDatalayer = new NotificationDatalayer();
                if (!objNotificationDatalayer.GetErrorLogRepetitiveStatus(month, Convert.ToInt32(notificationType), year))
                {

                    ErrorMeesage = "Error on sending email to  " + Subject;
                    objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(),
                        FromDisplayName: SmtpDetails["DisplayName"].ToString(), ToEmailId: ErrorEmail, CCEmailId: null,
                        BCCEmailId: null,
                        SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]),
                        IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(),
                        SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: ErrorSubject,
                        strBody: ErrorMeesage + "<br />" + ex.ToString(), IsSendAttachment: false, path: null);
                    objNotificationDatalayer.AddUpdateNotificationLog(month, Convert.ToInt32(notificationType), year.ToString(), false, false, ToEmailIds, "", "", true, "", "", ErrorMeesage + "<br />" + ex.ToString());

                }
            }
        }

        private void sendNoParticipationSMS(DataTable dtAuctionDetials, DataTable dtClientNotification, DataTable dtSetting, DataRow SmtpDetails, NotificationType notificationType, string p1)
        {
            try
            {
                ErrorEmail = ConfigurationManager.AppSettings["ErrorEmail"] != null ? ConfigurationManager.AppSettings["ErrorEmail"].ToString() : "";
                ErrorSubject = ConfigurationManager.AppSettings["ErrorSubject"] != null ? ConfigurationManager.AppSettings["ErrorSubject"].ToString() : "";
                InfoSubject = ConfigurationManager.AppSettings["InfoSubject"] != null ? ConfigurationManager.AppSettings["InfoSubject"].ToString() : "";
                BCCEmail = ConfigurationManager.AppSettings["BCCEmail"] != null ? ConfigurationManager.AppSettings["BCCEmail"].ToString() : "";
                //bool result = false;

                string errorMessage = "";
                Notification objNotification = new Notification();
                try
                {
                    bool IsEmailSent = false;
                    bool IsSMSSent = false;

                    foreach (DataRow row in dtAuctionDetials.Rows)
                    {
                        IsSMSSent = false;

                        StringBuilder strMessage = new StringBuilder();
                        NotificationDatalayer objNotificationDatalayer = new NotificationDatalayer();
                        try
                        {

                            if (row["IsSMSSent"] != null && !Convert.ToBoolean(row["IsSMSSent"].ToString()) && row["NDNCAccepted"] != null && Convert.ToBoolean(row["NDNCAccepted"].ToString()) && row["IsError"] != null && !Convert.ToBoolean(row["IsError"].ToString()))
                            {
                                try
                                {
                                    StringBuilder SMSAPI = new StringBuilder();
                                    SMSAPI.Append(SmtpDetails["SMSGatway_API_URL"] != null ? SmtpDetails["SMSGatway_API_URL"].ToString() : "");
                                    SMSAPI.Replace("!!mobile!!", row["mobile"].ToString()).Replace("!!message!!", row["SMSTemplate"].ToString().Replace("&", "%26"));
                                    string status = Notification.SendSMS(SMSAPI.ToString());
                                    if (status == null || !status.Contains("SUBMIT_SUCCESS"))
                                    {
                                        // objNotification.LogWrite(ex.Message);
                                        ErrorMeesage = "Please  check sms has failed, When sending sms <br /> Notification Id :" + (Convert.ToInt32(notificationType)).ToString() + " Mobile :" + row["mobile"].ToString() + " sms URL With Contant:" + SMSAPI.ToString();
                                        objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString(), ToEmailId: ErrorEmail, CCEmailId: null, BCCEmailId: null, SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(), SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: ErrorSubject, strBody: ErrorMeesage + "<br />" + status, IsSendAttachment: false, path: null);
                                        objNotificationDatalayer.AddUpdateNotificationLog(0, Convert.ToInt32(notificationType), row["UserId"].ToString(), IsEmailSent, IsSMSSent,
                                        row["mobile"].ToString(), "", "", true, "", "", ErrorMeesage + "<br />" + status);
                                    }
                                    else
                                    {
                                        objNotificationDatalayer.AddUpdateNotificationLog(0, Convert.ToInt32(notificationType), row["UserId"].ToString(), false, true,
                                            row["mobile"].ToString(), "", "", false, "0", "0", SMSAPI.ToString());
                                    }
                                }
                                catch (Exception ex)
                                {
                                    errorMessage = ex.ToString();
                                    objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString(), ToEmailId: ErrorEmail, CCEmailId: null, BCCEmailId: null,
                                                             SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(), SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: InfoSubject, strBody: errorMessage, IsSendAttachment: false, path: null);
                                }
                            }
                        }
                        catch (Exception ex)
                        {
                            errorMessage = ex.ToString();
                            objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString(), ToEmailId: ErrorEmail, CCEmailId: null, BCCEmailId: null,
                                                     SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(), SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: InfoSubject, strBody: errorMessage, IsSendAttachment: false, path: null);
                            objNotificationDatalayer.AddUpdateNotificationLog(0, Convert.ToInt32(notificationType), row["UserId"].ToString(), false, false, row["mobile"].ToString(), "", "", true, "0", "0", errorMessage);
                        }
                    }
                }
                catch (Exception ex)
                {
                    errorMessage = ex.ToString();
                    objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString(), ToEmailId: ErrorEmail, CCEmailId: null, BCCEmailId: null,
                                             SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(), SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: InfoSubject, strBody: errorMessage, IsSendAttachment: false, path: null);
                }
            }
            catch (Exception ex)
            {

                Notification objNotification = new Notification();
                NotificationDatalayer objNotificationDatalayer = new NotificationDatalayer();
                if (!objNotificationDatalayer.GetErrorLogRepetitiveStatus(Convert.ToInt32(dtAuctionDetials.Rows[0]["AuctionId"]), Convert.ToInt32(notificationType), 1))
                {
                    // objNotification.LogWrite(ex.Message);                   
                    objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString(), ToEmailId: ErrorEmail, CCEmailId: null, BCCEmailId: null,
                            SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(), SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: InfoSubject, strBody: ErrorMeesage + "<br />" + ex.ToString(), IsSendAttachment: false, path: null);
                    objNotificationDatalayer.AddUpdateNotificationLog(Convert.ToInt32(dtAuctionDetials.Rows[0]["AuctionId"]), Convert.ToInt32(notificationType), "1", false, false, dtAuctionDetials.Rows[0]["EmailId"].ToString(), "", "", true, "", "", ErrorMeesage + "<br />" + ex.ToString());
                }
            }
        }

        private void sendNoParticipationSMSNew(DataTable dtAuctionDetials, DataTable dtClientNotification, DataTable dtSetting, DataRow SmtpDetails, NotificationType notificationType, string p1)
        {
            string LotId = "0";
            try
            {
                ErrorEmail = ConfigurationManager.AppSettings["ErrorEmail"] != null ? ConfigurationManager.AppSettings["ErrorEmail"].ToString() : "";
                ErrorSubject = ConfigurationManager.AppSettings["ErrorSubject"] != null ? ConfigurationManager.AppSettings["ErrorSubject"].ToString() : "";
                InfoSubject = ConfigurationManager.AppSettings["InfoSubject"] != null ? ConfigurationManager.AppSettings["InfoSubject"].ToString() : "";
                BCCEmail = ConfigurationManager.AppSettings["BCCEmail"] != null ? ConfigurationManager.AppSettings["BCCEmail"].ToString() : "";
                //bool result = false;

                string errorMessage = "";
                Notification objNotification = new Notification();
                try
                {
                    bool IsEmailSent = false;
                    bool IsSMSSent = false;

                    foreach (DataRow row in dtAuctionDetials.Rows)
                    {
                        IsSMSSent = false;

                        StringBuilder strMessage = new StringBuilder();
                        NotificationDatalayer objNotificationDatalayer = new NotificationDatalayer();
                        try
                        {

                            if (row["IsSMSSent"] != null && !Convert.ToBoolean(row["IsSMSSent"].ToString()) && row["NDNCAccepted"] != null && Convert.ToBoolean(row["NDNCAccepted"].ToString()) && row["IsError"] != null && !Convert.ToBoolean(row["IsError"].ToString()))
                            {

                                if (row["EmailSMSConfigId"] != null)
                                {
                                    LotId = row["EmailSMSConfigId"].ToString().Trim();

                                }
                                try
                                {
                                    StringBuilder SMSAPI = new StringBuilder();
                                    SMSAPI.Append(SmtpDetails["SMSGatway_API_URL"] != null ? SmtpDetails["SMSGatway_API_URL"].ToString() : "");
                                    SMSAPI.Replace("!!mobile!!", row["mobile"].ToString()).Replace("!!message!!", row["SMSTemplate"].ToString().Replace("&", "%26"));
                                    string status = Notification.SendSMS(SMSAPI.ToString());
                                    if (status == null || !status.Contains("SUBMIT_SUCCESS"))
                                    {
                                        // objNotification.LogWrite(ex.Message);
                                        ErrorMeesage = "Please  check sms has failed, When sending sms <br /> Notification Id :" + (Convert.ToInt32(notificationType)).ToString() + " Mobile :" + row["mobile"].ToString() + " sms URL With Contant:" + SMSAPI.ToString();
                                        objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString(), ToEmailId: ErrorEmail, CCEmailId: null, BCCEmailId: null, SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(), SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: ErrorSubject, strBody: ErrorMeesage + "<br />" + status, IsSendAttachment: false, path: null);
                                        objNotificationDatalayer.AddUpdateNotificationLog(0, Convert.ToInt32(notificationType), row["UserId"].ToString(), IsEmailSent, IsSMSSent,
                                        row["mobile"].ToString(), "", "", true, LotId, "", ErrorMeesage + "<br />" + status);
                                    }
                                    else
                                    {
                                        objNotificationDatalayer.AddUpdateNotificationLog(0, Convert.ToInt32(notificationType), row["UserId"].ToString(), false, true,
                                            row["mobile"].ToString(), "", "", false, LotId, "0", SMSAPI.ToString());
                                    }
                                }
                                catch (Exception ex)
                                {
                                    errorMessage = ex.ToString();
                                    objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString(), ToEmailId: ErrorEmail, CCEmailId: null, BCCEmailId: null,
                                                             SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(), SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: InfoSubject, strBody: errorMessage, IsSendAttachment: false, path: null);
                                }
                            }
                        }
                        catch (Exception ex)
                        {
                            errorMessage = ex.ToString();
                            objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString(), ToEmailId: ErrorEmail, CCEmailId: null, BCCEmailId: null,
                                                     SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(), SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: InfoSubject, strBody: errorMessage, IsSendAttachment: false, path: null);
                            objNotificationDatalayer.AddUpdateNotificationLog(0, Convert.ToInt32(notificationType), row["UserId"].ToString(), false, false, row["mobile"].ToString(), "", "", true, LotId, "0", errorMessage);
                        }
                    }
                }
                catch (Exception ex)
                {
                    errorMessage = ex.ToString();
                    objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString(), ToEmailId: ErrorEmail, CCEmailId: null, BCCEmailId: null,
                                             SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(), SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: InfoSubject, strBody: errorMessage, IsSendAttachment: false, path: null);
                }
            }
            catch (Exception ex)
            {

                Notification objNotification = new Notification();
                NotificationDatalayer objNotificationDatalayer = new NotificationDatalayer();
                if (!objNotificationDatalayer.GetErrorLogRepetitiveStatus(Convert.ToInt32(dtAuctionDetials.Rows[0]["AuctionId"]), Convert.ToInt32(notificationType), 1))
                {
                    // objNotification.LogWrite(ex.Message);                   
                    objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString(), ToEmailId: ErrorEmail, CCEmailId: null, BCCEmailId: null,
                            SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(), SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: InfoSubject, strBody: ErrorMeesage + "<br />" + ex.ToString(), IsSendAttachment: false, path: null);
                    objNotificationDatalayer.AddUpdateNotificationLog(Convert.ToInt32(dtAuctionDetials.Rows[0]["AuctionId"]), Convert.ToInt32(notificationType), "1", false, false, dtAuctionDetials.Rows[0]["EmailId"].ToString(), "", "", true, "", "", ErrorMeesage + "<br />" + ex.ToString());
                }
            }
        }

        private void sendSubscriptionPaymentSMSNotification(DataTable dtAuctionDetials, DataTable dtClientNotification, DataTable dtSetting, DataRow SmtpDetails, NotificationType notificationType, string p1)
        {
            try
            {
                ErrorEmail = ConfigurationManager.AppSettings["ErrorEmail"] != null ? ConfigurationManager.AppSettings["ErrorEmail"].ToString() : "";
                ErrorSubject = ConfigurationManager.AppSettings["ErrorSubject"] != null ? ConfigurationManager.AppSettings["ErrorSubject"].ToString() : "";
                InfoSubject = ConfigurationManager.AppSettings["InfoSubject"] != null ? ConfigurationManager.AppSettings["InfoSubject"].ToString() : "";
                BCCEmail = ConfigurationManager.AppSettings["BCCEmail"] != null ? ConfigurationManager.AppSettings["BCCEmail"].ToString() : "";
                //bool result = false;

                string errorMessage = "";
                Notification objNotification = new Notification();
                try
                {
                    bool IsEmailSent = false;
                    bool IsSMSSent = false;

                    foreach (DataRow row in dtAuctionDetials.Rows)
                    {
                        IsSMSSent = false;

                        NotificationDatalayer objNotificationDatalayer = new NotificationDatalayer();
                        try
                        {

                            //if (row["IsSMSSent"] != null && !Convert.ToBoolean(row["IsSMSSent"].ToString()) && row["NDNCAccepted"] != null && Convert.ToBoolean(row["NDNCAccepted"].ToString()) && row["IsError"] != null && !Convert.ToBoolean(row["IsError"].ToString()))
                            {
                                try
                                {
                                    StringBuilder SMSAPI = new StringBuilder();
                                    SMSAPI.Append(SmtpDetails["SMSGatway_API_URL"] != null ? SmtpDetails["SMSGatway_API_URL"].ToString() : "");
                                    SMSAPI.Replace("!!mobile!!", row["mobile"].ToString());
                                    SMSAPI.Replace("!!message!!", row["SMSTemplate"].ToString().Replace("&", "%26"));

                                    //SMSAPI.Replace("$BidderCompanyName$", row["BidderCompanyName"].ToString());
                                    //SMSAPI.Replace("$BidderCompanyName$", row["BidderCompanyName"].ToString());
                                    //SMSAPI.Replace("$FY$", row["FY"].ToString());
                                    //SMSAPI.Replace("$SubscriptionAmount$", row["SubscriptionAmount"].ToString());
                                    //SMSAPI.Replace("$Discount$", row["Discount"].ToString());
                                    //SMSAPI.Replace("$Adjustment$", row["Adjustment"].ToString());
                                    //SMSAPI.Replace("$SubscriptionAmountWithoutGST$", row["SubscriptionAmountWithoutGST"].ToString());
                                    //SMSAPI.Replace("$GST$", row["GST"].ToString());
                                    //SMSAPI.Replace("$SubscriptionAmountWithGST$", row["SubscriptionAmountWithGST"].ToString());
                                    //SMSAPI.Replace("$LastDateToPayAmount$", row["LastDateToPayAmount"].ToString());
                                    //SMSAPI.Replace("$SubscriptionPeriod$", row["SubscriptionPeriod"].ToString());

                                    string status = Notification.SendSMS(SMSAPI.ToString());
                                    if (status == null || !status.Contains("SUBMIT_SUCCESS"))
                                    {
                                        // objNotification.LogWrite(ex.Message);
                                        ErrorMeesage = "Please  check sms has failed, When sending sms <br /> Notification Id :" + (Convert.ToInt32(notificationType)).ToString() + " Mobile :" + row["mobile"].ToString() + " sms URL With Contant:" + SMSAPI.ToString();
                                        objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString(), ToEmailId: ErrorEmail, CCEmailId: null, BCCEmailId: null, SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(), SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: ErrorSubject, strBody: ErrorMeesage + "<br />" + status, IsSendAttachment: false, path: null);
                                        objNotificationDatalayer.AddUpdateNotificationLog(0, Convert.ToInt32(notificationType), row["UserId"].ToString(), IsEmailSent, IsSMSSent,
                                        row["mobile"].ToString(), "", "", true, "", "", ErrorMeesage + "<br />" + status);
                                    }
                                    else
                                    {
                                        objNotificationDatalayer.AddUpdateNotificationLog(0, Convert.ToInt32(notificationType), row["UserId"].ToString(), false, true,
                                            row["mobile"].ToString(), "", "", false, "0", "0", SMSAPI.ToString());
                                    }
                                }
                                catch (Exception ex)
                                {
                                    errorMessage = ex.ToString();
                                    objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString(), ToEmailId: ErrorEmail, CCEmailId: null, BCCEmailId: null,
                                                             SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(), SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: InfoSubject, strBody: errorMessage, IsSendAttachment: false, path: null);
                                }
                            }
                        }
                        catch (Exception ex)
                        {
                            errorMessage = ex.ToString();
                            objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString(), ToEmailId: ErrorEmail, CCEmailId: null, BCCEmailId: null,
                                                     SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(), SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: InfoSubject, strBody: errorMessage, IsSendAttachment: false, path: null);
                            objNotificationDatalayer.AddUpdateNotificationLog(0, Convert.ToInt32(notificationType), row["UserId"].ToString(), false, false, row["mobile"].ToString(), "", "", true, "0", "0", errorMessage);
                        }
                    }
                }
                catch (Exception ex)
                {
                    errorMessage = ex.ToString();
                    objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString(), ToEmailId: ErrorEmail, CCEmailId: null, BCCEmailId: null,
                                             SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(), SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: InfoSubject, strBody: errorMessage, IsSendAttachment: false, path: null);
                }
            }
            catch (Exception ex)
            {

                Notification objNotification = new Notification();
                NotificationDatalayer objNotificationDatalayer = new NotificationDatalayer();
                if (!objNotificationDatalayer.GetErrorLogRepetitiveStatus(Convert.ToInt32(dtAuctionDetials.Rows[0]["AuctionId"]), Convert.ToInt32(notificationType), 1))
                {
                    // objNotification.LogWrite(ex.Message);                   
                    objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString(), ToEmailId: ErrorEmail, CCEmailId: null, BCCEmailId: null,
                            SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(), SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: InfoSubject, strBody: ErrorMeesage + "<br />" + ex.ToString(), IsSendAttachment: false, path: null);
                    objNotificationDatalayer.AddUpdateNotificationLog(Convert.ToInt32(dtAuctionDetials.Rows[0]["AuctionId"]), Convert.ToInt32(notificationType), "1", false, false, dtAuctionDetials.Rows[0]["EmailId"].ToString(), "", "", true, "", "", ErrorMeesage + "<br />" + ex.ToString());
                }
            }
        }


        private void sendSOISMS(DataTable dtAuctionDetials, DataTable dtClientNotification, DataTable dtSetting, DataRow SmtpDetails, NotificationType notificationType, string p)
        {
            try
            {
                ErrorEmail = ConfigurationManager.AppSettings["ErrorEmail"] != null ? ConfigurationManager.AppSettings["ErrorEmail"].ToString() : "";
                ErrorSubject = ConfigurationManager.AppSettings["ErrorSubject"] != null ? ConfigurationManager.AppSettings["ErrorSubject"].ToString() : "";
                InfoSubject = ConfigurationManager.AppSettings["InfoSubject"] != null ? ConfigurationManager.AppSettings["InfoSubject"].ToString() : "";
                BCCEmail = ConfigurationManager.AppSettings["BCCEmail"] != null ? ConfigurationManager.AppSettings["BCCEmail"].ToString() : "";
                //bool result = false;

                string errorMessage = "";
                Notification objNotification = new Notification();
                try
                {
                    bool IsEmailSent = false;
                    bool IsSMSSent = false;

                    foreach (DataRow row in dtAuctionDetials.Rows)
                    {
                        IsSMSSent = false;

                        StringBuilder strMessage = new StringBuilder();
                        NotificationDatalayer objNotificationDatalayer = new NotificationDatalayer();
                        try
                        {

                            if (row["IsSMSSent"] != null && !Convert.ToBoolean(row["IsSMSSent"].ToString()) && row["NDNCAccepted"] != null && Convert.ToBoolean(row["NDNCAccepted"].ToString()))
                            {
                                try
                                {
                                    StringBuilder SMSAPI = new StringBuilder();
                                    SMSAPI.Append(SmtpDetails["SMSGatway_API_URL"] != null ? SmtpDetails["SMSGatway_API_URL"].ToString() : "");
                                    SMSAPI.Replace("!!mobile!!", row["mobile"].ToString()).Replace("!!message!!", row["SMSTemplate"].ToString());
                                    string status = Notification.SendSMS(SMSAPI.ToString());
                                    if (status == null || !status.Contains("SUBMIT_SUCCESS"))
                                    {
                                        // objNotification.LogWrite(ex.Message);
                                        ErrorMeesage = "Please  check sms has failed, When sending sms <br /> Notification Id :" + (Convert.ToInt32(notificationType)).ToString() + " Mobile :" + row["mobile"].ToString() + " sms URL With Contant:" + SMSAPI.ToString();
                                        objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString(), ToEmailId: ErrorEmail, CCEmailId: null, BCCEmailId: null, SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(), SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: ErrorSubject, strBody: ErrorMeesage + "<br />" + status, IsSendAttachment: false, path: null);
                                        objNotificationDatalayer.AddUpdateNotificationLog(0, Convert.ToInt32(notificationType), row["UserId"].ToString(), IsEmailSent, IsSMSSent,
                                        row["mobile"].ToString(), "", "", true, "", "", ErrorMeesage + "<br />" + status);
                                    }
                                    else
                                    {
                                        objNotificationDatalayer.AddUpdateNotificationLog(0, Convert.ToInt32(notificationType), row["UserId"].ToString(), false, true,
                                            row["mobile"].ToString(), "", "", false, "0", "0", SMSAPI.ToString());
                                    }
                                }
                                catch (Exception ex)
                                {
                                    errorMessage = ex.ToString();
                                    objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString(), ToEmailId: ErrorEmail, CCEmailId: null, BCCEmailId: null,
                                                             SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(), SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: InfoSubject, strBody: errorMessage, IsSendAttachment: false, path: null);
                                }
                            }
                        }
                        catch (Exception ex)
                        {
                            errorMessage = ex.ToString();
                            objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString(), ToEmailId: ErrorEmail, CCEmailId: null, BCCEmailId: null,
                                                     SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(), SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: InfoSubject, strBody: errorMessage, IsSendAttachment: false, path: null);
                            objNotificationDatalayer.AddUpdateNotificationLog(0, Convert.ToInt32(notificationType), row["UserId"].ToString(), false, false, row["mobile"].ToString(), "", "", true, "0", "0", errorMessage);
                        }
                    }
                }
                catch (Exception ex)
                {
                    errorMessage = ex.ToString();
                    objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString(), ToEmailId: ErrorEmail, CCEmailId: null, BCCEmailId: null,
                                             SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(), SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: InfoSubject, strBody: errorMessage, IsSendAttachment: false, path: null);
                }
            }
            catch (Exception ex)
            {

                Notification objNotification = new Notification();
                NotificationDatalayer objNotificationDatalayer = new NotificationDatalayer();
                if (!objNotificationDatalayer.GetErrorLogRepetitiveStatus(Convert.ToInt32(dtAuctionDetials.Rows[0]["AuctionId"]), Convert.ToInt32(notificationType), 1))
                {
                    // objNotification.LogWrite(ex.Message);                   
                    objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString(), ToEmailId: ErrorEmail, CCEmailId: null, BCCEmailId: null,
                            SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(), SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: InfoSubject, strBody: ErrorMeesage + "<br />" + ex.ToString(), IsSendAttachment: false, path: null);
                    objNotificationDatalayer.AddUpdateNotificationLog(Convert.ToInt32(dtAuctionDetials.Rows[0]["AuctionId"]), Convert.ToInt32(notificationType), "1", false, false, dtAuctionDetials.Rows[0]["EmailId"].ToString(), "", "", true, "", "", ErrorMeesage + "<br />" + ex.ToString());
                }

            }
        }

        private void sendSOIEmails(DataTable dtAuctionDetials, DataTable dtClientNotification, DataTable dtSetting, DataRow SmtpDetails, NotificationType notificationType, string p)
        {
            string errorMessage = "";
            Notification objNotification = new Notification();
            try
            {
                bool IsEmailSent = false;
                //bool IsSMSSent = false;

                string StrTemplate = "";
                string Subject = "";

                foreach (DataRow row in dtAuctionDetials.Rows)
                {
                    //IsSMSSent = false;
                    IsEmailSent = false;

                    StringBuilder strMessage = new StringBuilder();
                    NotificationDatalayer objNotificationDatalayer = new NotificationDatalayer();
                    try
                    {
                        StrTemplate = "<span style ='font-family:Calibri; font-size:15px;'>" + row["EmailTemplate"].ToString() + "</span>";
                        Subject = row["EmailSubject"].ToString();
                        if (row["IsEmailSent"] != null && !Convert.ToBoolean(row["IsEmailSent"].ToString()))
                        {
                            IsEmailSent = false;
                            strMessage.Clear();
                            strMessage.Append(StrTemplate);
                            strMessage.Replace("$BidderCompanyName$", row["CompanyName"].ToString());
                            IsEmailSent = objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString(), ToEmailId: row["EmailId"].ToString(), CCEmailId: "", BCCEmailId: BCCEmail, SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(),
                                                   SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: Subject, strBody: strMessage.ToString(), IsSendAttachment: false, path: null);

                            objNotificationDatalayer.AddUpdateNotificationLog(0, Convert.ToInt32(notificationType), row["UserId"].ToString(), IsEmailSent, false, row["EmailId"].ToString(), "", "", false, "0", "0", strMessage.ToString());
                        }
                    }
                    catch (Exception ex)
                    {
                        errorMessage = ex.ToString();
                        objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString(), ToEmailId: ErrorEmail, CCEmailId: null, BCCEmailId: null,
                                                 SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(), SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: InfoSubject, strBody: errorMessage, IsSendAttachment: false, path: null);
                        objNotificationDatalayer.AddUpdateNotificationLog(0, Convert.ToInt32(notificationType), row["UserId"].ToString(), IsEmailSent, false, row["EmailId"].ToString(), "", "", true, "0", "0", errorMessage);
                    }
                }
            }
            catch (Exception ex)
            {
                errorMessage = ex.ToString();
                objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString(), ToEmailId: ErrorEmail, CCEmailId: null, BCCEmailId: null,
                                         SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(), SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: InfoSubject, strBody: errorMessage, IsSendAttachment: false, path: null);
            }
        }

        public bool SendPaymentLinkNotification(NotificationType notificationType, bool isforNewBuyer)
        {
            ErrorEmail = ConfigurationManager.AppSettings["ErrorEmail"] != null ? ConfigurationManager.AppSettings["ErrorEmail"].ToString() : "";
            ErrorSubject = ConfigurationManager.AppSettings["ErrorSubject"] != null ? ConfigurationManager.AppSettings["ErrorSubject"].ToString() : "";
            InfoSubject = ConfigurationManager.AppSettings["InfoSubject"] != null ? ConfigurationManager.AppSettings["InfoSubject"].ToString() : "";
            BCCEmail = ConfigurationManager.AppSettings["BCCEmail"] != null ? ConfigurationManager.AppSettings["BCCEmail"].ToString() : "";
            bool result = false;
            NotificationDatalayer objNotificationDatalayer = new NotificationDatalayer();
            DataSet ds = objNotificationDatalayer.GetPaymentNotificationData(isforNewBuyer);
            if (ds.Tables.Count > 3)
            {
                DataTable dtAuctionDetials = ds.Tables[0];
                DataTable dtClientNotification = ds.Tables[1];
                DataTable dtSetting = ds.Tables[2];
                DataTable dtSmtpDetails = ds.Tables[3];
                sendPaymentNotification(dtAuctionDetials, dtClientNotification, dtSetting, dtSmtpDetails.Rows[0], NotificationType.NotificationPaymentLink, isforNewBuyer);
            }
            return result;
        }

        /// <summary>
        /// Send emails
        /// </summary>
        /// <param name="dtAuctionDetials"></param>
        /// <param name="dtClientNotification"></param>
        /// <param name="dtSetting"></param>
        /// <param name="SmtpDetails"></param>
        /// <param name="notification"></param>
        private void sendPublishedAuctionMail(DataTable dtAuctionDetials, DataTable dtClientNotification, DataTable dtSetting, DataRow SmtpDetails, NotificationType notification, string Subject)
        {
            try
            {


                DataView dvAuctionDetials = new DataView(dtAuctionDetials);
                string[] columnNames = { "AuctionId", "ClientId" };
                DataTable DistinctAuction = dvAuctionDetials.ToTable(true, columnNames);
                string tempsubject = Subject;
                if (DistinctAuction != null && DistinctAuction.Rows.Count > 0)
                {
                    foreach (DataRow row in DistinctAuction.Rows)
                    {
                        DataRow[] notificationRow = dtClientNotification.Select("NotificationId=" + ((int)notification).ToString() + " and ClientId=" + row["ClientId"].ToString());
                        DataRow[] rowSettings = dtSetting.Select("NotificationId=" + ((int)notification).ToString() + " and ClientId=" + row["ClientId"].ToString());
                        bool IsEmailSent = false;
                        Notification objNotification = new Notification();

                        if (notificationRow.Length > 0)
                        {
                            StringBuilder str = new StringBuilder();
                            StringBuilder strUserId = new StringBuilder();
                            StringBuilder strMsgBody = new StringBuilder();
                            DataRow[] AuctionDetailsAuctionWise = dtAuctionDetials.Select("AuctionId=" + row["AuctionId"].ToString());
                            foreach (DataRow auctionRow in AuctionDetailsAuctionWise)
                            {
                                string emailSubject = notificationRow[0]["EmailSubject"].ToString();

                                //strMsgBody.Append(notificationRow[0]["EmailTemplate"].ToString());
                                strMsgBody.Clear();
                                strMsgBody.Append(notificationRow[0]["EmailTemplate"].ToString());
                                strMsgBody.Replace("\n", "<br />");
                                IsEmailSent = false;

                                //Subject = "Auction " + auctionRow["AuctionNumber"].ToString() + " " + tempsubject;
                                Subject = emailSubject.Replace("[[AuctionName]]", auctionRow["AuctionNumber"].ToString()).Replace("[[Date]]", auctionRow["AuctionDate"].ToString());

                                strMsgBody.Replace("[[companyname]]", auctionRow["CompanyName"].ToString()).Replace("[[AuctionNumber]]", auctionRow["AuctionNumber"].ToString()).Replace("[[AuctionStartTime]]", auctionRow["StartTime"].ToString()).Replace("[[AuctionDate]]", auctionRow["AuctionDate"].ToString());

                                //if (rowSettings != null && rowSettings.Length > 0)
                                //{
                                if (rowSettings != null && rowSettings.Length > 0 && !(bool)rowSettings[0]["SendSeprate"]) //// for all mail by BCC
                                {
                                    if (!(bool)auctionRow["IsSentEmail"])
                                    {
                                        if (str == null || str.Length == 0)
                                        {
                                            str.Append(auctionRow["EmailId"].ToString());
                                            strUserId.Append(auctionRow["UserId"].ToString());
                                        }
                                        else
                                        {
                                            str.Append("," + auctionRow["EmailId"].ToString());
                                            strUserId.Append("," + auctionRow["UserId"].ToString());
                                        }
                                    }

                                    if (!(bool)auctionRow["IsSentSms"] && (bool)auctionRow["NDNCAccepted"])
                                        this.SendSMS(auctionRow, notificationRow[0], SmtpDetails, notification);

                                }
                                else // Seprate email
                                {
                                    if (!(bool)auctionRow["IsSentSms"] && (bool)auctionRow["NDNCAccepted"])
                                        this.SendSMS(auctionRow, notificationRow[0], SmtpDetails, notification);

                                    try
                                    {
                                        if (!(bool)auctionRow["IsSentEmail"])
                                        {
                                            NotificationDatalayer objNotificationDatalayer = new NotificationDatalayer();
                                            strimage = objNotificationDatalayer.GetTrakingImage(Convert.ToInt32(AuctionDetailsAuctionWise[0]["AuctionId"]), Convert.ToInt32(auctionRow["UserId"]), Convert.ToInt32(auctionRow["BidderCompId"]), Convert.ToInt32(notification), auctionRow["EmailId"].ToString());
                                            WhatsUpTest = strMsgBody.ToString().Replace("$whatsUpFooter$", GetWhatupFooter() + strimage);


                                            IsEmailSent = objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString(), ToEmailId: auctionRow["EmailId"].ToString(), CCEmailId: "", BCCEmailId: BCCEmail, SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(),
                                            SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: Subject, strBody: WhatsUpTest, IsSendAttachment: false, path: null);

                                            objNotificationDatalayer.AddUpdateNotificationLog(Convert.ToInt32(AuctionDetailsAuctionWise[0]["AuctionId"]), Convert.ToInt32(notification), auctionRow["UserId"].ToString(), IsEmailSent, false, auctionRow["EmailId"].ToString(), "", "", false, "", "", strMsgBody.ToString());
                                        }
                                    }
                                    catch (Exception ex)
                                    {
                                        NotificationDatalayer objNotificationDatalayer = new NotificationDatalayer();
                                        if (!objNotificationDatalayer.GetErrorLogRepetitiveStatus(Convert.ToInt32(AuctionDetailsAuctionWise[0]["AuctionId"]), Convert.ToInt32(notification), Convert.ToInt32(auctionRow["UserId"])))
                                        {
                                            // objNotification.LogWrite(ex.Message);
                                            ErrorMeesage = "Please check below error details, When sending <br /> Notification Id :" + (Convert.ToInt32(notification)).ToString() + " <br /> AuctionId :" + AuctionDetailsAuctionWise[0]["AuctionId"].ToString() + " <br /> Email Id :" + AuctionDetailsAuctionWise[0]["EmailId"].ToString() + " <br /> Email Contant:" + strMsgBody;
                                            objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString(), ToEmailId: ErrorEmail, CCEmailId: null, BCCEmailId: null,
                                                    SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(), SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: ErrorSubject, strBody: ErrorMeesage + "<br />" + ex.ToString(), IsSendAttachment: false, path: null);
                                            objNotificationDatalayer.AddUpdateNotificationLog(Convert.ToInt32(AuctionDetailsAuctionWise[0]["AuctionId"]), Convert.ToInt32(notification), auctionRow["UserId"].ToString(), IsEmailSent, false, auctionRow["EmailId"].ToString(), "", "", true, "", "", ErrorMeesage + "<br />" + ex.ToString());
                                        }
                                    }
                                }
                                //}
                                //else // setting not available
                                //{
                                //    try
                                //    {
                                //        IsEmailSent = objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString(), ToEmailId: auctionRow["EmailId"].ToString(), CCEmailId: null, BCCEmailId: BCCEmail,
                                //                 SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(), SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: Subject, strBody: strMsgBody.ToString(), IsSendAttachment: false, path: null);
                                //        NotificationDatalayer objNotificationDatalayer = new NotificationDatalayer();
                                //        objNotificationDatalayer.AddUpdateNotificationLog(Convert.ToInt32(AuctionDetailsAuctionWise[0]["AuctionId"]), Convert.ToInt32(notification),auctionRow["UserId"].ToString(), IsEmailSent, auctionRow["EmailId"].ToString(), "","");
                                //    }
                                //    catch (Exception ex)
                                //    {
                                //        NotificationDatalayer objNotificationDatalayer = new NotificationDatalayer();
                                //        if (!objNotificationDatalayer.GetErrorLogRepetitiveStatus())
                                //        {
                                //            // objNotification.LogWrite(ex.Message);
                                //            ErrorMeesage = "Please check below error details, When sending <br /> Notification Id :" + (Convert.ToInt32(notification)).ToString() + " <br /> AuctionId :" + AuctionDetailsAuctionWise[0]["AuctionId"].ToString() + " <br /> Email Id :" + AuctionDetailsAuctionWise[0]["EmailId"].ToString() + " <br /> Email Contant:" + strMsgBody;
                                //            objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString(), ToEmailId: ErrorEmail, CCEmailId: null, BCCEmailId: null,
                                //                    SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(), SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: ErrorSubject, strBody: ErrorMeesage + "<br />" + ex.ToString(), IsSendAttachment: false, path: null);
                                //            objNotificationDatalayer.AddUpdateNotificationLog(Convert.ToInt32(AuctionDetailsAuctionWise[0]["AuctionId"]), Convert.ToInt32(notification), auctionRow["UserId"].ToString(), IsEmailSent, auctionRow["EmailId"].ToString(), "",  "",true);
                                //        }

                                //        //objNotification.LogWrite(ex.Message);
                                //        //objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), ToEmailId: ErrorEmail, CCEmailId: null, BCCEmailId: null,
                                //        //       SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(), SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: ErrorSubject, strBody: ex.Message, IsSendAttachment: false, path: null);
                                //    }
                                //}
                            }

                            // for all mail by BCC
                            if (rowSettings != null && rowSettings.Length > 0 && !(bool)rowSettings[0]["SendSeprate"])
                            {
                                try
                                {
                                    IsEmailSent = objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString(), ToEmailId: null, CCEmailId: null, BCCEmailId: str.Length > 0 ? (str.Append("," + BCCEmail)).ToString() : BCCEmail,
                                                 SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(), SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: Subject, strBody: strMsgBody.ToString(), IsSendAttachment: false, path: null);
                                    NotificationDatalayer objNotificationDatalayer = new NotificationDatalayer();
                                    objNotificationDatalayer.AddUpdateNotificationLog(Convert.ToInt32(AuctionDetailsAuctionWise[0]["AuctionId"]), Convert.ToInt32(notification), strUserId.ToString(), IsEmailSent, false, "", "", str.ToString(), false, "", "", strMsgBody.ToString());
                                }
                                catch (Exception ex)
                                {
                                    //objNotification.LogWrite(ex.Message);

                                    NotificationDatalayer objNotificationDatalayer = new NotificationDatalayer();
                                    if (!objNotificationDatalayer.GetErrorLogRepetitiveStatus(Convert.ToInt32(AuctionDetailsAuctionWise[0]["AuctionId"]), Convert.ToInt32(notification), Convert.ToInt32(AuctionDetailsAuctionWise[0]["UserId"])))
                                    {
                                        // objNotification.LogWrite(ex.Message);
                                        ErrorMeesage = "Please check below error details, When sending <br /> Notification Id :" + (Convert.ToInt32(notification)).ToString() + " <br /> AuctionId :" + AuctionDetailsAuctionWise[0]["AuctionId"].ToString() + " <br /> Email Id :" + AuctionDetailsAuctionWise[0]["EmailId"].ToString() + " <br /> Email Contant:" + strMsgBody;
                                        objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString(), ToEmailId: ErrorEmail, CCEmailId: null, BCCEmailId: null,
                                                SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(), SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: ErrorSubject, strBody: ErrorMeesage + "<br />" + ex.ToString(), IsSendAttachment: false, path: null);
                                        objNotificationDatalayer.AddUpdateNotificationLog(Convert.ToInt32(AuctionDetailsAuctionWise[0]["AuctionId"]), Convert.ToInt32(notification), strUserId.ToString(), IsEmailSent, false, AuctionDetailsAuctionWise[0]["EmailId"].ToString(), "", str.ToString(), true, "", "", ErrorMeesage + "<br />" + ex.ToString());
                                    }


                                    //  objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), ToEmailId: ErrorEmail, CCEmailId: null, BCCEmailId:null,
                                    //           SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(), SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: ErrorSubject, strBody: ex.Message, IsSendAttachment: false, path: null);
                                }
                            }
                        }
                        else
                        {
                            NotificationDatalayer objNotificationDatalayer = new NotificationDatalayer();
                            if (!objNotificationDatalayer.GetErrorLogRepetitiveStatus(Convert.ToInt32(row["AuctionId"]), Convert.ToInt32(notification), Convert.ToInt32(row["UserId"])))
                            {
                                string errorMessage = "Email template not available for clientId:" + row["ClientId"].ToString() + " NotificationId : " + ((int)notification).ToString();
                                // objNotification.LogWrite(ex.Message);                   
                                objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString(), ToEmailId: ErrorEmail, CCEmailId: null, BCCEmailId: null,
                                        SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(), SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: InfoSubject, strBody: errorMessage, IsSendAttachment: false, path: null);
                                objNotificationDatalayer.AddUpdateNotificationLog(Convert.ToInt32(row["AuctionId"]), Convert.ToInt32(notification), Convert.ToInt32(row["UserId"]).ToString(), false, false, row["EmailId"].ToString(), "", "", true, "", "", errorMessage);
                            }

                            //Notification obj = new Notification();
                            //string errorMessage = "Email template not available for clientId:" + row["ClientId"].ToString() + " NotificationId : " + ((int)notification).ToString();
                            //obj.LogWrite(errorMessage);
                            //obj.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), ToEmailId: ErrorEmail, CCEmailId: null, BCCEmailId: null,
                            //                   SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(), SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: ErrorSubject, strBody: errorMessage, IsSendAttachment: false, path: null);

                        }

                    }
                }
            }
            catch (Exception ex)
            {
                Notification objNotification = new Notification();
                NotificationDatalayer objNotificationDatalayer = new NotificationDatalayer();
                if (!objNotificationDatalayer.GetErrorLogRepetitiveStatus(Convert.ToInt32(dtAuctionDetials.Rows[0]["AuctionId"]), Convert.ToInt32(notification), 1))
                {
                    // objNotification.LogWrite(ex.Message);                   
                    objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString(), ToEmailId: ErrorEmail, CCEmailId: null, BCCEmailId: null,
                            SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(), SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: InfoSubject, strBody: ErrorMeesage + "<br />" + ex.ToString(), IsSendAttachment: false, path: null);
                    objNotificationDatalayer.AddUpdateNotificationLog(Convert.ToInt32(dtAuctionDetials.Rows[0]["AuctionId"]), Convert.ToInt32(notification), "1", false, false, dtAuctionDetials.Rows[0]["EmailId"].ToString(), "", "", true, "", "", ErrorMeesage + "<br />" + ex.ToString());
                }
                //objNotification.LogWrite(ex.Message);
            }
        }

        private void sendConcludedAuctionMail(DataTable dtAuctionDetials, DataTable dtClientNotification, DataTable dtSetting, DataRow SmtpDetails, NotificationType notification, string Subject)
        {
            try
            {


                DataView dvAuctionDetials = new DataView(dtAuctionDetials);
                string[] columnNames = { "AuctionId", "ClientId" };
                DataTable DistinctAuction = dvAuctionDetials.ToTable(true, columnNames);
                string tempsubject = Subject;
                if (DistinctAuction != null && DistinctAuction.Rows.Count > 0)
                {
                    foreach (DataRow row in DistinctAuction.Rows)
                    {
                        DataRow[] notificationRow = dtClientNotification.Select("NotificationId=" + ((int)notification).ToString() + " and ClientId=" + row["ClientId"].ToString());
                        DataRow[] rowSettings = dtSetting.Select("NotificationId=" + ((int)notification).ToString() + " and ClientId=" + row["ClientId"].ToString());
                        bool IsEmailSent = false;
                        Notification objNotification = new Notification();
                        if (notificationRow.Length > 0)
                        {
                            StringBuilder str = new StringBuilder();
                            StringBuilder strUserId = new StringBuilder();
                            StringBuilder strMsgBody = new StringBuilder();



                            //string emailSubject = notificationRow[0]["EmailSubject"].ToString();
                            //StringBuilder strMsgBody = new StringBuilder();
                            //strMsgBody.Append(notificationRow[0]["EmailTemplate"].ToString());
                            //strMsgBody.Replace("\n", "<br />");
                            //IsEmailSent = false;
                            //StringBuilder str = new StringBuilder();
                            //StringBuilder strUserId = new StringBuilder();
                            DataRow[] AuctionDetailsAuctionWise = dtAuctionDetials.Select("AuctionId=" + row["AuctionId"].ToString());
                            foreach (DataRow auctionRow in AuctionDetailsAuctionWise)
                            {
                                string emailSubject = notificationRow[0]["EmailSubject"].ToString();
                                strMsgBody.Clear();
                                strMsgBody.Append(notificationRow[0]["EmailTemplate"].ToString());
                                strMsgBody.Replace("\n", "<br />");
                                IsEmailSent = false;
                                Subject = emailSubject.Replace("[[AuctionName]]", auctionRow["AuctionNumber"].ToString()).Replace("[[Date]]", auctionRow["AuctionDate"].ToString());
                                strMsgBody.Replace("[[companyname]]", auctionRow["CompanyName"].ToString()).Replace("[[AuctionNumber]]", auctionRow["AuctionNumber"].ToString()).Replace("[[AuctionDate]]", auctionRow["AuctionDate"].ToString());

                                //if (rowSettings != null && rowSettings.Length > 0)
                                //{
                                if (rowSettings != null && rowSettings.Length > 0 && !(bool)rowSettings[0]["SendSeprate"])
                                {
                                    if (!(bool)auctionRow["IsSentEmail"])
                                    {
                                        if (str == null || str.Length == 0)
                                        {
                                            str.Append(auctionRow["EmailId"].ToString());
                                            strUserId.Append(auctionRow["UserId"].ToString());
                                        }
                                        else
                                        {
                                            str.Append("," + auctionRow["EmailId"].ToString());
                                            strUserId.Append("," + auctionRow["UserId"].ToString());
                                        }
                                    }
                                    if (!(bool)auctionRow["IsSentSms"] && (bool)auctionRow["NDNCAccepted"])
                                        this.SendSMS(auctionRow, notificationRow[0], SmtpDetails, notification);
                                }
                                else // Seprate email
                                {

                                    if (!(bool)auctionRow["IsSentSms"] && (bool)auctionRow["NDNCAccepted"])
                                        this.SendSMS(auctionRow, notificationRow[0], SmtpDetails, notification);
                                    try
                                    {
                                        if (!(bool)auctionRow["IsSentEmail"])
                                        {
                                            NotificationDatalayer objNotificationDatalayer = new NotificationDatalayer();
                                            strimage = objNotificationDatalayer.GetTrakingImage(Convert.ToInt32(AuctionDetailsAuctionWise[0]["AuctionId"]), Convert.ToInt32(auctionRow["UserId"]), Convert.ToInt32(auctionRow["BidderCompId"]), Convert.ToInt32(notification), auctionRow["EmailId"].ToString());
                                            WhatsUpTest = strMsgBody.ToString().Replace("$whatsUpFooter$", GetWhatupFooter() + strimage);


                                            IsEmailSent = objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString(), ToEmailId: auctionRow["EmailId"].ToString(), CCEmailId: "", BCCEmailId: BCCEmail, SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(),
                                                 SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: Subject, strBody: WhatsUpTest, IsSendAttachment: false, path: null);

                                            objNotificationDatalayer.AddUpdateNotificationLog(Convert.ToInt32(AuctionDetailsAuctionWise[0]["AuctionId"]), Convert.ToInt32(notification), auctionRow["UserId"].ToString(), IsEmailSent, false, auctionRow["EmailId"].ToString(), "", "", false, "", "", strMsgBody.ToString());
                                        }
                                    }
                                    catch (Exception ex)
                                    {
                                        NotificationDatalayer objNotificationDatalayer = new NotificationDatalayer();
                                        if (!objNotificationDatalayer.GetErrorLogRepetitiveStatus(Convert.ToInt32(AuctionDetailsAuctionWise[0]["AuctionId"]), Convert.ToInt32(notification), Convert.ToInt32(auctionRow["UserId"])))
                                        {
                                            // objNotification.LogWrite(ex.Message);
                                            ErrorMeesage = "Please check below error details, When sending <br /> Notification Id :" + (Convert.ToInt32(notification)).ToString() + " <br /> AuctionId :" + AuctionDetailsAuctionWise[0]["AuctionId"].ToString() + " <br /> Email Id :" + AuctionDetailsAuctionWise[0]["EmailId"].ToString() + " <br /> Email Contant:" + strMsgBody;
                                            objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString(), ToEmailId: ErrorEmail, CCEmailId: null, BCCEmailId: null,
                                                    SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(), SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: ErrorSubject, strBody: ErrorMeesage + "<br />" + ex.ToString(), IsSendAttachment: false, path: null);
                                            objNotificationDatalayer.AddUpdateNotificationLog(Convert.ToInt32(AuctionDetailsAuctionWise[0]["AuctionId"]), Convert.ToInt32(notification), auctionRow["UserId"].ToString(), IsEmailSent, false, auctionRow["EmailId"].ToString(), "", "", true, "", "", ErrorMeesage + "<br />" + ex.ToString());
                                        }
                                    }
                                }
                                //}
                                //else // setting not available
                                //{
                                //    try
                                //    {
                                //        IsEmailSent = objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString(), ToEmailId: auctionRow["EmailId"].ToString(), CCEmailId: null, BCCEmailId: BCCEmail,
                                //                 SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(), SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: Subject, strBody: strMsgBody.ToString(), IsSendAttachment: false, path: null);
                                //        NotificationDatalayer objNotificationDatalayer = new NotificationDatalayer();
                                //        objNotificationDatalayer.AddUpdateNotificationLog(Convert.ToInt32(AuctionDetailsAuctionWise[0]["AuctionId"]), Convert.ToInt32(notification), auctionRow["UserId"].ToString(), IsEmailSent, auctionRow["EmailId"].ToString(), "", "",false);
                                //    }
                                //    catch (Exception ex)
                                //    {
                                //        NotificationDatalayer objNotificationDatalayer = new NotificationDatalayer();
                                //        if (!objNotificationDatalayer.GetErrorLogRepetitiveStatus())
                                //        {
                                //            // objNotification.LogWrite(ex.Message);
                                //            ErrorMeesage = "Please check below error details, When sending <br /> Notification Id :" + (Convert.ToInt32(notification)).ToString() + " <br /> AuctionId :" + AuctionDetailsAuctionWise[0]["AuctionId"].ToString() + " <br /> Email Id :" + AuctionDetailsAuctionWise[0]["EmailId"].ToString() + " <br /> Email Contant:" + strMsgBody;
                                //            objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString(), ToEmailId: ErrorEmail, CCEmailId: null, BCCEmailId: null,
                                //                    SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(), SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: ErrorSubject, strBody: ErrorMeesage + "<br />" + ex.ToString(), IsSendAttachment: false, path: null);
                                //            objNotificationDatalayer.AddUpdateNotificationLog(Convert.ToInt32(AuctionDetailsAuctionWise[0]["AuctionId"]), Convert.ToInt32(notification), auctionRow["UserId"].ToString(), IsEmailSent, auctionRow["EmailId"].ToString(), "", "", true);
                                //        }

                                //        //objNotification.LogWrite(ex.Message);
                                //        //objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), ToEmailId: ErrorEmail, CCEmailId: null, BCCEmailId: null,
                                //        //       SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(), SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: ErrorSubject, strBody: ex.Message, IsSendAttachment: false, path: null);
                                //    }
                                //}
                            }

                            // for all mail by BCC
                            if (rowSettings != null && rowSettings.Length > 0 && !(bool)rowSettings[0]["SendSeprate"])
                            {
                                try
                                {
                                    IsEmailSent = objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString(), ToEmailId: null, CCEmailId: null, BCCEmailId: str.Length > 0 ? (str.Append("," + BCCEmail)).ToString() : BCCEmail,
                                                 SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(), SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: Subject, strBody: strMsgBody.ToString(), IsSendAttachment: false, path: null);
                                    NotificationDatalayer objNotificationDatalayer = new NotificationDatalayer();
                                    objNotificationDatalayer.AddUpdateNotificationLog(Convert.ToInt32(AuctionDetailsAuctionWise[0]["AuctionId"]), Convert.ToInt32(notification), strUserId.ToString(), IsEmailSent, false, "", "", str.ToString(), false, "", "", strMsgBody.ToString());
                                }
                                catch (Exception ex)
                                {
                                    //objNotification.LogWrite(ex.Message);

                                    NotificationDatalayer objNotificationDatalayer = new NotificationDatalayer();
                                    if (!objNotificationDatalayer.GetErrorLogRepetitiveStatus(Convert.ToInt32(dtAuctionDetials.Rows[0]["AuctionId"]), Convert.ToInt32(notification), 1))
                                    {
                                        // objNotification.LogWrite(ex.Message);
                                        ErrorMeesage = "Please check below error details, When sending <br /> Notification Id :" + (Convert.ToInt32(notification)).ToString() + " <br /> AuctionId :" + AuctionDetailsAuctionWise[0]["AuctionId"].ToString() + " <br /> Email Id :" + AuctionDetailsAuctionWise[0]["EmailId"].ToString() + " <br /> Email Contant:" + strMsgBody;
                                        objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString(), ToEmailId: ErrorEmail, CCEmailId: null, BCCEmailId: null,
                                                SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(), SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: ErrorSubject, strBody: ErrorMeesage + "<br />" + ex.ToString(), IsSendAttachment: false, path: null);
                                        objNotificationDatalayer.AddUpdateNotificationLog(Convert.ToInt32(AuctionDetailsAuctionWise[0]["AuctionId"]), Convert.ToInt32(notification), strUserId.ToString(), IsEmailSent, false, AuctionDetailsAuctionWise[0]["EmailId"].ToString(), "", str.ToString(), true, "", "", ErrorMeesage + "<br />" + ex.ToString());
                                    }


                                    //  objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), ToEmailId: ErrorEmail, CCEmailId: null, BCCEmailId:null,
                                    //           SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(), SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: ErrorSubject, strBody: ex.Message, IsSendAttachment: false, path: null);
                                }
                            }
                        }
                        else
                        {

                            NotificationDatalayer objNotificationDatalayer = new NotificationDatalayer();
                            if (!objNotificationDatalayer.GetErrorLogRepetitiveStatus(Convert.ToInt32(row["AuctionId"]), Convert.ToInt32(notification), Convert.ToInt32(row["UserId"])))
                            {
                                string errorMessage = "Email template not available for clientId:" + row["ClientId"].ToString() + " NotificationId : " + ((int)notification).ToString();
                                // objNotification.LogWrite(ex.Message);                   
                                objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString(), ToEmailId: ErrorEmail, CCEmailId: null, BCCEmailId: null,
                                        SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(), SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: InfoSubject, strBody: errorMessage, IsSendAttachment: false, path: null);
                                objNotificationDatalayer.AddUpdateNotificationLog(Convert.ToInt32(row["AuctionId"]), Convert.ToInt32(notification), Convert.ToInt32(row["UserId"]).ToString(), false, false, row["EmailId"].ToString(), "", "", true, "", "", errorMessage);
                            }
                        }

                    }
                }
            }
            catch (Exception ex)
            {
                Notification objNotification = new Notification();
                NotificationDatalayer objNotificationDatalayer = new NotificationDatalayer();
                if (!objNotificationDatalayer.GetErrorLogRepetitiveStatus(Convert.ToInt32(dtAuctionDetials.Rows[0]["AuctionId"]), Convert.ToInt32(notification), 1))
                {
                    // objNotification.LogWrite(ex.Message);                   
                    objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString(), ToEmailId: ErrorEmail, CCEmailId: null, BCCEmailId: null,
                            SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(), SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: ErrorSubject, strBody: ErrorMeesage + "<br />" + ex.ToString(), IsSendAttachment: false, path: null);
                    objNotificationDatalayer.AddUpdateNotificationLog(Convert.ToInt32(dtAuctionDetials.Rows[0]["AuctionId"]), Convert.ToInt32(notification), "1", false, false, dtAuctionDetials.Rows[0]["EmailId"].ToString(), "", "", true, "", "", ErrorMeesage + "<br />" + ex.ToString());
                }
                //objNotification.LogWrite(ex.Message);
            }
        }

        private void sendWinnerAuctionMail(DataTable dtAuctionDetials, DataTable dtClientNotification, DataTable dtSetting, DataRow SmtpDetails, NotificationType notification, string Subject)
        {
            DataView dvClientDetials = new DataView(dtAuctionDetials);
            string[] columnNames = { "ClientId" };

            DataTable DistinctClient = dvClientDetials.ToTable(true, columnNames);
            foreach (DataRow row in DistinctClient.Rows)
            {
                if (Convert.ToInt16(row["ClientId"]) == 3)
                {
                    DataView dvjsl = new DataView(dtAuctionDetials, "ClientId = 3", "AuctionId,LotID,ItemId,UserId", DataViewRowState.CurrentRows);
                    JSLWinnerAuctionMail(dvjsl.ToTable(), dtClientNotification, dtSetting, SmtpDetails, notification, Subject);
                }
                else
                {
                    DataView dvNonJsl = new DataView(dtAuctionDetials, "ClientId <> 3", "AuctionId,LotID,ItemId,UserId", DataViewRowState.CurrentRows);
                    NonJSLWinnerAuctionMail(dvNonJsl.ToTable(), dtClientNotification, dtSetting, SmtpDetails, notification, Subject);
                }
            }
        }

        private void NonJSLWinnerAuctionMail(DataTable dtAuctionDetials, DataTable dtClientNotification, DataTable dtSetting, DataRow SmtpDetails, NotificationType notification, string Subject)
        {
            try
            {

                string NonJslCCEmailids = "";
                string LotIds = "";
                string ItemIds = "";
                string Country = "";

                //<tr><td style='padding: 2px 5px; font-size: 20px;'>[[biddername]]</td></tr>

                string stringStrEmailBodyTemplate = "<div style='width: 100%; margin-top: 2px;'><h2 style='color: #000; font-size: 20px;'>Dear [[biddercomp]],</h2><div style='margin-top:10px'><span style='font-size: 15px;'>This is with reference to your offer given to us for the attached lot with respect to above subject.</span></div> <div style='margin-top:10px'><span style='font-size: 15px;'>Your bid has been accepted by [[clientname]] for the lot as mentioned in the Letter, and we congratulate you for the same.</span></div><div style='margin-top:10px'><span style='font-size: 15px;'>Please find enclosed Lot Confirmation Letter.</span></div><div style='margin-top:10px'><span style='font-size: 15px;'>Material is sold on “as is where basis is”.</span></div>  <div style='width: 100%; margin-top: 20px;'>  Sincerely <br>iCom Analytics Limited <br><br> Visit us on the web at: www.auctionit.in </div>  </div>";
                string strToContant = "<div style='width: 100%; text-align: center; margin-top: 10px;'><h1 style='font-weight: bold; color: #424856;'>Lot Confirmation Letter</h1></div><div style='width: 100%; text-align: center; margin-top: 15px;'><table style='text-align:left; width:100%;' cellspacing='0'><tr><td style='font-weight: bold; padding: 5px; font-size:24px;'>[[biddername]]</td></tr><tr><td style='padding: 2px 5px; font-size: 20px; '>[[address]]</td></tr><tr><td style='padding: 2px 5px; font-size: 20px; '>[[statepin]]</td></tr><tr><td style='padding: 2px 5px; font-size: 20px; '><strong>Email:</strong> [[email]]</td></tr><tr><td style='padding: 2px 5px; font-size: 20px; '><strong>Number:</strong> [[mobile]]</td></tr><tr><td style='padding: 2px 5px; font-size: 20px; '><strong>PAN:</strong> [[pan]]</td></tr><tr><td style='padding: 2px 5px; font-size: 20px; '><strong>@GST@:</strong> [[gst]]</td></tr><tr><td style='padding: 2px 5px; font-size: 20px; '><strong>Ref:</strong> Auction ID: [[auctionnumber]] for [[clientname]] Auction conducted on [[auctiondate]].</td></tr></table></div>";
                string strEmailRegard = "<div style='width: 100%; margin-top: 20px;'><h2 style='color: #000; font-size: 20px;'>Dear Sir,</h2><div style='margin-top:10px'><span style='font-size: 20px;'>This is with reference to your offer given for the following lot. Your bid has been accepted by [[clientname]] for the lots as mentioned below:</span></div></div>";
                string strFooterDetails = "<div style='width: 100%; margin-top: 20px;'><h2 style='color: #000; font-size: 20px; font-weight:bold;'>Also note following:</h2><div style='margin-top:10px'><ol style='font-size: 20px;'><li>Please deploy the vehicle for lifting of material as per the requirement of company.</li><li>Please make the payment of security deposits / payments for the above mentioned lot/lots to <strong>[[clientname]]</strong> as per payment terms mentioned in our auction catalogue.</li><li>Please deposit payment before deployment of vehicle in plant.</li> <li>All payments to be made through RTGS / NEFT / DD to the account of <strong>[[clientname]].</strong> Cash / Cheque will not be accepted.</li>  <li>All Buyers are required to intimate the concerned official one day advance to place vehicle for material lifting. </li> <li>All other terms & conditions are as mentioned in our auction catalogue stands valid.</li> [[ClientSpecifcCOndition]]  </ol></div></div>      <div style='width: 100%; margin-top: 20px; font-size: 20px;'><strong style='background-color:yellow;'>For Payment:</strong> Please contact <strong> [[paymentcontact]] </strong></div> <div style='width: 100%; margin-top: 20px;'><h2 style='color: #000; font-size: 20px; font-weight:bold;'>Thanks & Regards,</h2><div style='margin-top: 10px; font-size: 20px;'>Ajeet Kumar Singh<br />+919935889777<br /><strong>Email:</strong>Ajeet.Singh@auctionit.in <br> Dated : " + DateTime.Now.Date.ToString("dd/MMM/yyyy") + " </div></div>";

                //<li>Validity – Lifting of the approval material within [[liftingdays]] days.</li>

                string ClientName = "", biddername = "", address = "", statepin = "", email = "", mobile = "", auctiondate = "", auctionnumber = "", gst = "", pan = "", liftingdays = "";

                List<string> paymentcontact = new List<string>();
                List<string> Emailcontact = new List<string>();
                List<string> LocationPlant = new List<string>();
                string TempPaymentcontact = "", TempLocationPlant = "";
                DataView dvAuctionDetials = new DataView(dtAuctionDetials);
                string[] columnNames = { "ClientId", "WinnerUserId" };
                DataTable DistinctWinner = dvAuctionDetials.ToTable(true, columnNames);


                string[] columnNamesAuction = { "AuctionId" };
                DataTable DistinctAuction = dvAuctionDetials.ToTable(true, columnNamesAuction);

                if (DistinctWinner != null && DistinctWinner.Rows.Count > 0 && DistinctAuction != null && DistinctAuction.Rows.Count > 0)
                {
                    foreach (DataRow row in DistinctWinner.Rows)
                    {
                        ItemIds = "";
                        LotIds = "";
                        DataRow[] notificationRow = dtClientNotification.Select("NotificationId=" + ((int)notification).ToString() + " and ClientId=" + row["ClientId"].ToString());
                        DataRow[] rowSettings = dtSetting.Select("NotificationId=" + ((int)notification).ToString() + " and ClientId=" + row["ClientId"].ToString());
                        bool IsEmailSent = false;
                        if (notificationRow.Length > 0)
                        {
                            Notification objNotification = new Notification();
                            StringBuilder strMsgBodyTemplate = new StringBuilder();
                            StringBuilder strMsgBody = new StringBuilder();
                            //strMsgBodyTemplate.Append(notificationRow[0]["EmailTemplate"].ToString());
                            //strMsgBodyTemplate.Replace("\n", "<br />");
                            //string emailSubject = notificationRow[0]["EmailSubject"].ToString();
                            //IsEmailSent = false;

                            StringBuilder str = new StringBuilder();

                            foreach (DataRow acutinrow in DistinctAuction.Rows)
                            {
                                strMsgBodyTemplate.Clear();
                                strMsgBodyTemplate.Append(notificationRow[0]["EmailTemplate"].ToString());
                                strMsgBodyTemplate.Replace("\n", "<br />");
                                string emailSubject = notificationRow[0]["EmailSubject"].ToString();
                                IsEmailSent = false;
                                strMsgBody.Clear();
                                strMsgBody.Append(strMsgBodyTemplate);
                                DataRow[] AuctionDetailsAuctionWise = dtAuctionDetials.Select("ClientId=" + row["ClientId"].ToString() + " and " + "WinnerUserId=" + row["WinnerUserId"].ToString() + " and " + "AuctionId=" + acutinrow["AuctionId"].ToString());

                                string ClientWiseNotification = "";
                                if (AuctionDetailsAuctionWise.Count() > 0)
                                {

                                    ClientWiseNotification = "";
                                    ClientName = AuctionDetailsAuctionWise[0]["ClientName"].ToString();
                                    statepin = AuctionDetailsAuctionWise[0]["statepin"].ToString();
                                    email = AuctionDetailsAuctionWise[0]["EmailId"].ToString();
                                    mobile = AuctionDetailsAuctionWise[0]["mobile"].ToString();
                                    auctiondate = AuctionDetailsAuctionWise[0]["AuctionDate"].ToString();
                                    auctionnumber = AuctionDetailsAuctionWise[0]["AuctionNumber"].ToString();
                                    gst = AuctionDetailsAuctionWise[0]["GST"].ToString();
                                    pan = AuctionDetailsAuctionWise[0]["PAN"].ToString();
                                    biddername = AuctionDetailsAuctionWise[0]["CompanyName"].ToString();
                                    address = AuctionDetailsAuctionWise[0]["RegisteredAddress"].ToString();
                                    liftingdays = AuctionDetailsAuctionWise[0]["MaterialLiftingDays"].ToString();
                                    Country = AuctionDetailsAuctionWise[0]["Country"].ToString();

                                    if (AuctionDetailsAuctionWise[0]["ClientId"].ToString() == "9")
                                    {
                                        ClientWiseNotification = " <li>Material Qty Variation could be +/- 10% </li> ";
                                    }

                                    paymentcontact.Clear();
                                    LocationPlant.Clear();
                                    Emailcontact.Clear();
                                    TempPaymentcontact = AuctionDetailsAuctionWise[0]["PersonResponsibleName"].ToString() + (AuctionDetailsAuctionWise[0]["PersonResponsiblePhone"] != null && AuctionDetailsAuctionWise[0]["PersonResponsiblePhone"].ToString().Trim().Length > 0 ? " (" + AuctionDetailsAuctionWise[0]["PersonResponsiblePhone"].ToString() + ")" : "") + " For " + AuctionDetailsAuctionWise[0]["PlantLocationName"].ToString();
                                    paymentcontact.Add(TempPaymentcontact);
                                    TempLocationPlant = AuctionDetailsAuctionWise[0]["PlantLocationName"].ToString();
                                    LocationPlant.Add(TempLocationPlant);

                                    Emailcontact.Add(AuctionDetailsAuctionWise[0]["PersonResponsibleEmail"].ToString());

                                    //TempPaymentcontact = paymentcontact = AuctionDetailsAuctionWise[0]["PersonResponsibleName"].ToString() + (AuctionDetailsAuctionWise[0]["PersonResponsiblePhone"] != null && AuctionDetailsAuctionWise[0]["PersonResponsiblePhone"].ToString().Trim().Length > 0 ? " (" + AuctionDetailsAuctionWise[0]["PersonResponsiblePhone"].ToString() + ")" : "");

                                    System.Globalization.CultureInfo india = new System.Globalization.CultureInfo("hi-IN");




                                    StringBuilder strBody = new StringBuilder("");
                                    Int64 lotid = 0;
                                    int Round = 2;
                                    decimal GrandTotal = 0;
                                    strBody.Append("<tbody>");
                                    bool IsOtherCharge = false;
                                    int ColSpan = 11;
                                    decimal tcsP = 0;
                                    decimal OtherCharge = 0;
                                    int OtherChargeType = 0;


                                    foreach (DataRow auctionRow in AuctionDetailsAuctionWise)
                                    {
                                        TempLocationPlant = auctionRow["PlantLocationName"].ToString();
                                        if (LocationPlant.FirstOrDefault(l => l == TempLocationPlant) == null)
                                        {
                                            LocationPlant.Add(TempLocationPlant);
                                            Emailcontact.Add(auctionRow["PersonResponsibleEmail"].ToString());
                                            TempPaymentcontact = auctionRow["PersonResponsibleName"].ToString() + ((auctionRow["PersonResponsiblePhone"] != null && auctionRow["PersonResponsiblePhone"].ToString().Trim().Length > 0) ? " (" + auctionRow["PersonResponsiblePhone"].ToString() + ")" : "") + " For " + auctionRow["PlantLocationName"].ToString();
                                            if (TempPaymentcontact.Length > 0)
                                            {
                                                if (paymentcontact.FirstOrDefault(l => l == TempPaymentcontact) == null)
                                                {
                                                    paymentcontact.Add(TempPaymentcontact);
                                                }
                                            }
                                        }

                                        if (lotid == 0)
                                        {
                                            lotid = (int)auctionRow["LotID"];
                                            LotIds = LotIds.Length > 0 ? LotIds + "," + auctionRow["LotID"].ToString() : auctionRow["LotID"].ToString();
                                            ItemIds = ItemIds.Length > 0 ? ItemIds + "," + auctionRow["ItemId"].ToString() : auctionRow["ItemId"].ToString();
                                        }
                                        else
                                        {
                                            if (lotid != (int)auctionRow["LotID"])
                                            {
                                                lotid = (int)auctionRow["LotID"];
                                                ItemIds = ItemIds.Length > 0 ? ItemIds + "|" + auctionRow["ItemId"].ToString() : auctionRow["ItemId"].ToString();
                                                LotIds = LotIds.Length > 0 ? LotIds + "," + auctionRow["LotID"].ToString() : auctionRow["LotID"].ToString();
                                            }
                                            else
                                                ItemIds = ItemIds.Length > 0 ? ItemIds + "," + auctionRow["ItemId"].ToString() : auctionRow["ItemId"].ToString();
                                        }

                                        strBody.Append("<tr>");
                                        strBody.Append("<td style='padding: 5px; font-size: 15px; width: 230px;  '>" + auctionRow["LotNumber"] + "</td>"); //word-break:break-all;
                                        //strBody.Append("<td style='padding: 5px; font-size: 15px; '>" + auctionRow["AuctionDate"].ToString() + "</td>");
                                        //strBody.Append("<td style='padding: 5px; font-size: 15px; '>" + auctionRow["ClientName"] + "</td>");
                                        strBody.Append("<td style='padding: 5px; font-size: 15px; '>" + auctionRow["PlantLocationName"] + "</td>");
                                        //strBody.Append("<td style='padding: 5px; font-size: 15px;  width: 230px;' >" + auctionRow["Product"] + "</td>"); //word-break:break-all;
                                        strBody.Append("<td style='padding: 5px; font-size: 15px; text-align:center; '>" + auctionRow["MaterialLiftingDays"].ToString() + "</td>");
                                        strBody.Append("<td style='padding: 5px; font-size: 15px; text-align:right;'>" + auctionRow["Quantity"].ToString() + "</td>");
                                        strBody.Append("<td style='padding: 5px; font-size: 15px; text-align:right;'>" + auctionRow["UOM"] + "</td>");
                                        strBody.Append("<td style='padding: 5px; font-size: 15px; text-align:right;'>" + String.Format(india, "{0:c}", Math.Round(Convert.ToDecimal(auctionRow["WiningAmount"]), Round)).Replace("₹", "").Trim() + "</td>");

                                        decimal H1Price = Convert.ToDecimal(auctionRow["WiningAmount"]);

                                        OtherChargeType = Convert.ToInt32(auctionRow["OtherChargeIsPersentage"]);
                                        OtherCharge = Convert.ToDecimal(auctionRow["OtherChargeAmount"]);
                                        decimal OtherChargeAmount = 0;

                                        if (OtherCharge > 0)
                                        {
                                            IsOtherCharge = true;
                                            ColSpan = 13;
                                        }
                                        else
                                        {
                                            IsOtherCharge = false;
                                            ColSpan = 11;
                                        }
                                        if (OtherChargeType == 1 && OtherCharge <= 100 && OtherCharge > 0)
                                        {
                                            OtherChargeAmount = (H1Price * OtherCharge) / 100;
                                        }
                                        else
                                        {
                                            OtherChargeAmount = OtherCharge;
                                        }
                                        decimal OtherChargeH1 = H1Price + OtherChargeAmount;
                                        if (IsOtherCharge)
                                        {
                                            strBody.Append("<td style='padding: 5px; font-size: 15px; text-align:right;'>" + String.Format(india, "{0:c}", Math.Round(OtherChargeAmount, Round)).Replace("₹", "").Trim() + "</td>");
                                            strBody.Append("<td style='padding: 5px; font-size: 15px; text-align:right;'>" + String.Format(india, "{0:c}", Math.Round(OtherChargeH1, Round)).Replace("₹", "").Trim() + "</td>");
                                        }

                                        Decimal Gst = (OtherChargeH1 * Convert.ToDecimal(auctionRow["TaxPercentage"])) / 100;
                                        //auctionRow["TaxPercentage"].ToString()
                                        strBody.Append("<td style='padding: 5px; font-size: 15px; text-align:right;'>" + String.Format(india, "{0:c}", Math.Round(Convert.ToDecimal(auctionRow["TaxPercentage"]), Round)).Replace("₹", "").Trim() + "</td>");
                                        strBody.Append("<td style='padding: 5px; font-size: 15px; text-align:right;'>" + String.Format(india, "{0:c}", Math.Round(Gst, Round)).Replace("₹", "").Trim() + "</td>");

                                        decimal H1AndGST = (OtherChargeH1 + Gst);

                                        strBody.Append("<td style='padding: 5px; font-size: 15px; text-align:right;'>" + String.Format(india, "{0:c}", Math.Round(H1AndGST, Round)).Replace("₹", "").Trim() + "</td>");
                                        //auctionRow["TCSPercentage"] 
                                        strBody.Append("<td style='padding: 5px; font-size: 15px; text-align:right;'>" + (Convert.ToDecimal(auctionRow["TCSPercentage"]) > 0 ? String.Format(india, "{0:c}", Math.Round(H1AndGST * (Convert.ToDecimal(auctionRow["TCSPercentage"]) / 100), Round)).Replace("₹", "").Trim() : "0") + "</td>");
                                        decimal H1AndGSTANDTCS = Convert.ToDecimal(auctionRow["TCSPercentage"]) > 0 ? (H1AndGST + (H1AndGST * (Convert.ToDecimal(auctionRow["TCSPercentage"]) / 100))) : H1AndGST;
                                        if (Convert.ToDecimal(auctionRow["TCSPercentage"]) > 0)
                                            tcsP = Convert.ToDecimal(auctionRow["TCSPercentage"]);

                                        strBody.Append("<td style='padding: 5px; font-size: 15px; text-align:right;'>" + String.Format(india, "{0:c}", Math.Round(H1AndGSTANDTCS, Round)).Replace("₹", "").Trim() + "</td>");
                                        strBody.Append("<td style='padding: 5px; font-size: 15px; text-align:right;'>" + String.Format(india, "{0:c}", Math.Round(H1AndGSTANDTCS * Convert.ToDecimal(auctionRow["Quantity"]), Round)).Replace("₹", "").Trim() + "</td>");
                                        strBody.Append("</tr>");

                                        GrandTotal = GrandTotal + (H1AndGSTANDTCS * Convert.ToDecimal(auctionRow["Quantity"]));
                                    }



                                    StringBuilder strHeader = new StringBuilder("");
                                    strHeader.Append("<tr>");
                                    strHeader.Append("<th class='hisDetails1' style='font-weight: bold; background-color: #F9B266; padding: 5px; font-size: 15px;word-break:break-all; width: 230px;'>LOT No.</th>");
                                    //strHeader.Append("<th class='hisDetails3' style='font-weight: bold; background-color: #F9B266; padding: 5px; font-size: 15px; '>Start Date</th>");
                                    //strHeader.Append("<th class='hisDetails1' style='font-weight: bold; background-color: #F9B266; padding: 5px; font-size: 15px; '>Company Name</th>");
                                    strHeader.Append("<th class='hisDetails3' style='font-weight: bold; background-color: #F9B266; padding: 5px; font-size: 15px; '>Plant Location</th>");
                                    //strHeader.Append("<th class='hisDetails3' style='font-weight: bold; background-color: #F9B266; padding: 5px; font-size: 15px; word-break:break-all; width: 230px;'>Product</th>");
                                    strHeader.Append("<th class='hisDetails3' style='font-weight: bold; background-color: #F9B266; padding: 5px; font-size: 15px; '>Lifting Period (Days)</th>");
                                    strHeader.Append("<th class='hisDetails3' style='font-weight: bold; background-color: #F9B266; padding: 5px; font-size: 15px; '>Qty</th>");
                                    strHeader.Append("<th class='hisDetails2' style='font-weight: bold; background-color: #F9B266; padding: 5px; font-size: 15px; '>Unit</th>");
                                    strHeader.Append("<th class='hisDetails2' style='font-weight: bold; background-color: #F9B266; padding: 5px; font-size: 15px; '>Highest Price</th>");

                                    if (IsOtherCharge)
                                    {
                                        if (OtherChargeType == 1)
                                            strHeader.Append("<th class='hisDetails2' style='font-weight: bold; background-color: #F9B266; padding: 5px; font-size: 15px; '>Other/ Loding Charges (OC-" + OtherCharge.ToString() + "%) </th>");
                                        else
                                            strHeader.Append("<th class='hisDetails2' style='font-weight: bold; background-color: #F9B266; padding: 5px; font-size: 15px; '>Other/ Loding Charges (OC) </th>");


                                        strHeader.Append("<th class='hisDetails2' style='font-weight: bold; background-color: #F9B266; padding: 5px; font-size: 15px; '>H1 + OC</th>");
                                        strHeader.Append("<th class='hisDetails3' style='font-weight: bold; background-color: #F9B266; padding: 5px; font-size: 15px; '>@GST@ (%)</th>");
                                        strHeader.Append("<th class='hisDetails3' style='font-weight: bold; background-color: #F9B266; padding: 5px; font-size: 15px; '>@GST@ Amount (H1 + OC)</th>");
                                        strHeader.Append("<th class='hisDetails3' style='font-weight: bold; background-color: #F9B266; padding: 5px; font-size: 15px; '>H1 + OC + @GST@</th>");
                                        strHeader.Append("<th class='hisDetails3' style='font-weight: bold; background-color: #F9B266; padding: 5px; font-size: 15px; '>TCS (" + tcsP.ToString("0.000") + "%)</th>");
                                        strHeader.Append("<th class='hisDetails3' style='font-weight: bold; background-color: #F9B266; padding: 5px; font-size: 15px; '>(H1 + OC + @GST@) + TCS</th>");
                                        strHeader.Append("<th class='hisDetails3' style='font-weight: bold; background-color: #F9B266; padding: 5px; font-size: 15px; '>Total Amount </th>");

                                    }
                                    else
                                    {
                                        strHeader.Append("<th class='hisDetails3' style='font-weight: bold; background-color: #F9B266; padding: 5px; font-size: 15px; '>@GST@ (%)</th>");
                                        strHeader.Append("<th class='hisDetails3' style='font-weight: bold; background-color: #F9B266; padding: 5px; font-size: 15px; '>@GST@ Amount </th>");
                                        strHeader.Append("<th class='hisDetails3' style='font-weight: bold; background-color: #F9B266; padding: 5px; font-size: 15px; '>H1 + @GST@</th>");
                                        strHeader.Append("<th class='hisDetails3' style='font-weight: bold; background-color: #F9B266; padding: 5px; font-size: 15px; '>TCS (" + tcsP.ToString("0.000") + "%)</th>");
                                        strHeader.Append("<th class='hisDetails3' style='font-weight: bold; background-color: #F9B266; padding: 5px; font-size: 15px; '>(H1 + @GST@) + TCS</th>");
                                        strHeader.Append("<th class='hisDetails3' style='font-weight: bold; background-color: #F9B266; padding: 5px; font-size: 15px; '>Total Amount </th>");

                                    }
                                    strHeader.Append("</tr>");




                                    StringBuilder strTotalFooter = new StringBuilder("");
                                    strTotalFooter.Append("<tr>");
                                    strTotalFooter.Append("<td style='padding: 5px; font-size: 20px; text-align:right; ' colspan='" + ColSpan + "'>Total (Round off)</td>");
                                    strTotalFooter.Append("<td style='padding: 5px; font-size: 15px; text-align:right;'><b>" + (String.Format(india, "{0:c}", Math.Round(GrandTotal, 0))).Replace("₹", "").Trim() + "</b></td>");
                                    strTotalFooter.Append("</tr>");
                                    strBody.Append(strTotalFooter.ToString());
                                    strBody.Append("</tbody>");

                                    StringBuilder strFinal = new StringBuilder();

                                    strFinal.Append("<div style='width:1000px; margin: auto; margin-top: 20px'> <div style='width: 100%; text-align: left;'><img src='http://auctionit.in/Assets/img/Icom.jpg' id='imgLogo' style='width:140px;' /></div>");

                                    strFinal.Append(strToContant.Replace("[[biddername]]", biddername).Replace("[[address]]", address).Replace("[[statepin]]", statepin).Replace("[[email]]", email).Replace("[[mobile]]", mobile).Replace("[[auctiondate]]", auctiondate).Replace("[[clientname]]", ClientName).Replace("[[auctionnumber]]", auctionnumber).Replace("[[gst]]", gst).Replace("[[pan]]", pan));
                                    strFinal.Append(strEmailRegard.Replace("[[clientname]]", ClientName));
                                    strFinal.Append("<div style='width: 100%; margin-top: 15px;'><table style='width:100%;' cellspacing='0' border='1' bordercolor='#999'>");
                                    strFinal.Append(strHeader);
                                    strFinal.Append(strBody.ToString());
                                    strFinal.Append("</table></div>");



                                    //.Replace("[[liftingdays]]", liftingdays)
                                    strFinal.Append(strFooterDetails.Replace("[[clientname]]", ClientName).Replace("[[clientname]]", ClientName).Replace("[[paymentcontact]]", string.Join(", ", paymentcontact)).Replace("[[ClientSpecifcCOndition]]", ClientWiseNotification));


                                    strFinal.Append("</div>");

                                    if (Country == "India")
                                    {
                                        strFinal = strFinal.Replace("@GST@", "GST");
                                    }
                                    else
                                    {
                                        strFinal = strFinal.Replace("@GST@", "VAT");
                                    }

                                    strMsgBody.Clear();
                                    strMsgBody.Append(stringStrEmailBodyTemplate.Replace("[[clientname]]", ClientName).Replace("[[biddercomp]]", biddername));
                                    emailSubject = "Lot Confirmation Letter - [[biddername]] For [[acutionnumber]]";
                                    Subject = emailSubject.Replace("[[biddername]]", biddername).Replace("[[acutionnumber]]", auctionnumber);
                                    string strpath = AppDomain.CurrentDomain.BaseDirectory;
                                    Notification.GeneratePDF(strFinal.ToString(), strpath, Convert.ToInt32(AuctionDetailsAuctionWise[0]["AuctionId"]), Convert.ToInt32(AuctionDetailsAuctionWise[0]["BidderCompId"]), AuctionDetailsAuctionWise[0]["Whatsapp_Number"].ToString());
                                    try
                                    {
                                        NonJslCCEmailids = string.Join(",", Emailcontact.Distinct());
                                        // this.SendSMS(AuctionDetailsAuctionWise[0], notificationRow[0], SmtpDetails, notification);
                                        if (NonJslCCEmailids.Trim().Length > 0)
                                            NonJslCCEmailids = NonJslCCEmailids + (ConfigurationManager.AppSettings["NonJSLLotConformationCCEmail"] != null ? "," + ConfigurationManager.AppSettings["NonJSLLotConformationCCEmail"].ToString() : "");
                                        else
                                            NonJslCCEmailids = ConfigurationManager.AppSettings["NonJSLLotConformationCCEmail"] != null ? ConfigurationManager.AppSettings["NonJSLLotConformationCCEmail"].ToString() : "";

                                        NotificationDatalayer objNotificationDatalayer = new NotificationDatalayer();
                                        strimage = objNotificationDatalayer.GetTrakingImage(Convert.ToInt32(AuctionDetailsAuctionWise[0]["AuctionId"]), Convert.ToInt32(AuctionDetailsAuctionWise[0]["WinnerUserId"]), Convert.ToInt32(AuctionDetailsAuctionWise[0]["BidderCompId"]), Convert.ToInt32(notification), AuctionDetailsAuctionWise[0]["EmailId"].ToString());
                                        WhatsUpTest = strMsgBody.ToString().Replace("$whatsUpFooter$", GetWhatupFooter() + strimage);

                                        IsEmailSent = objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString(), ToEmailId: AuctionDetailsAuctionWise[0]["EmailId"].ToString(), CCEmailId: NonJslCCEmailids, BCCEmailId: BCCEmail, SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(),
                                             SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: Subject, strBody: WhatsUpTest, IsSendAttachment: true, path: strpath + "Lot_Confirmation_Letter.pdf");


                                        objNotificationDatalayer.AddUpdateNotificationLog(Convert.ToInt32(AuctionDetailsAuctionWise[0]["AuctionId"]), Convert.ToInt32(notification), AuctionDetailsAuctionWise[0]["WinnerUserId"].ToString(), IsEmailSent, false, AuctionDetailsAuctionWise[0]["EmailId"].ToString(), "", "", false, LotIds, ItemIds, strMsgBody.ToString());
                                    }
                                    catch (Exception ex)
                                    {
                                        NotificationDatalayer objNotificationDatalayer = new NotificationDatalayer();
                                        if (!objNotificationDatalayer.GetErrorLogRepetitiveStatus(Convert.ToInt32(AuctionDetailsAuctionWise[0]["AuctionId"]), Convert.ToInt32(notification), Convert.ToInt32(AuctionDetailsAuctionWise[0]["WinnerUserId"]), "approval"))
                                        {
                                            // objNotification.LogWrite(ex.Message);
                                            ErrorMeesage = "Please check below error details, When sending <br /> Notification Id :" + (Convert.ToInt32(notification)).ToString() + " <br /> AuctionId :" + AuctionDetailsAuctionWise[0]["AuctionId"].ToString() + " <br /> Winner Email Id :" + AuctionDetailsAuctionWise[0]["EmailId"].ToString() + " <br /> Email Contant:" + strMsgBody;
                                            objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString(), ToEmailId: ErrorEmail, CCEmailId: null, BCCEmailId: null,
                                                    SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(), SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: ErrorSubject, strBody: ErrorMeesage + "<br />" + ex.ToString(), IsSendAttachment: false, path: null);
                                            objNotificationDatalayer.AddUpdateNotificationLog(Convert.ToInt32(AuctionDetailsAuctionWise[0]["AuctionId"]), Convert.ToInt32(notification), AuctionDetailsAuctionWise[0]["WinnerUserId"].ToString(), false, false, AuctionDetailsAuctionWise[0]["EmailId"].ToString(), "", "", true, LotIds, ItemIds, ErrorMeesage + "<br />" + ex.ToString());
                                        }
                                    }
                                }
                            }
                        }
                        else
                        {
                            Notification objNotification = new Notification();
                            NotificationDatalayer objNotificationDatalayer = new NotificationDatalayer();
                            if (!objNotificationDatalayer.GetErrorLogRepetitiveStatus(Convert.ToInt32(dtAuctionDetials.Rows[0]["AuctionId"]), Convert.ToInt32(notification), Convert.ToInt32(dtAuctionDetials.Rows[0]["WinnerUserId"]), "approval"))
                            {
                                // objNotification.LogWrite(ex.Message);
                                string errorMessage = "Notification Not available ClientId:" + row["ClientId"].ToString() + " NotificationId : " + ((int)notification).ToString();

                                objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString(), ToEmailId: ErrorEmail, CCEmailId: null, BCCEmailId: null,
                                                  SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(), SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: InfoSubject, strBody: errorMessage, IsSendAttachment: false, path: null);
                                objNotificationDatalayer.AddUpdateNotificationLog(Convert.ToInt32(dtAuctionDetials.Rows[0]["AuctionId"]), Convert.ToInt32(notification), dtAuctionDetials.Rows[0]["WinnerUserId"].ToString(), false, false, dtAuctionDetials.Rows[0]["EmailId"].ToString(), "", "", true, "", "", errorMessage);
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                Notification objNotification = new Notification();
                NotificationDatalayer objNotificationDatalayer = new NotificationDatalayer();
                if (!objNotificationDatalayer.GetErrorLogRepetitiveStatus(Convert.ToInt32(dtAuctionDetials.Rows[0]["AuctionId"]), Convert.ToInt32(notification), Convert.ToInt32(dtAuctionDetials.Rows[0]["WinnerUserId"]), "approval"))
                {
                    // objNotification.LogWrite(ex.Message);
                    ErrorMeesage = "Please check below error details, When sending <br /> Notification Id :" + (Convert.ToInt32(notification)).ToString() + " <br /> AuctionId :" + dtAuctionDetials.Rows[0]["AuctionId"].ToString() + " <br /> Winner Email Id :" + dtAuctionDetials.Rows[0]["EmailId"].ToString();
                    objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString(), ToEmailId: ErrorEmail, CCEmailId: null, BCCEmailId: null,
                            SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(), SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: ErrorSubject, strBody: ErrorMeesage + "<br />" + ex.ToString(), IsSendAttachment: false, path: null);
                    objNotificationDatalayer.AddUpdateNotificationLog(Convert.ToInt32(dtAuctionDetials.Rows[0]["AuctionId"]), Convert.ToInt32(notification), dtAuctionDetials.Rows[0]["WinnerUserId"].ToString(), false, false, dtAuctionDetials.Rows[0]["EmailId"].ToString(), "", "", true, "", "", ErrorMeesage + "<br />" + ex.ToString());
                }
            }
        }

        private void JSLWinnerAuctionMail(DataTable dtAuctionDetials, DataTable dtClientNotification, DataTable dtSetting, DataRow SmtpDetails, NotificationType notification, string Subject)
        {
            try
            {
                string LotIds = "";
                string ItemIds = "";
                DataView dvAuctionDetials = new DataView(dtAuctionDetials);
                string[] columnNames = { "ClientId", "WinnerUserId" };
                DataTable DistinctWinner = dvAuctionDetials.ToTable(true, columnNames);


                string[] columnNamesAuction = { "AuctionId" };
                DataTable DistinctAuction = dvAuctionDetials.ToTable(true, columnNamesAuction);

                if (DistinctWinner != null && DistinctWinner.Rows.Count > 0 && DistinctAuction != null && DistinctAuction.Rows.Count > 0)
                {
                    foreach (DataRow row in DistinctWinner.Rows)
                    {
                        DataRow[] notificationRow = dtClientNotification.Select("NotificationId=" + ((int)notification).ToString() + " and ClientId=" + row["ClientId"].ToString());
                        DataRow[] rowSettings = dtSetting.Select("NotificationId=" + ((int)notification).ToString() + " and ClientId=" + row["ClientId"].ToString());
                        bool IsEmailSent = false;
                        if (notificationRow.Length > 0)
                        {
                            Notification objNotification = new Notification();
                            StringBuilder strMsgBodyTemplate = new StringBuilder();
                            StringBuilder strMsgBody = new StringBuilder();
                            //strMsgBodyTemplate.Append(notificationRow[0]["EmailTemplate"].ToString());
                            //strMsgBodyTemplate.Replace("\n", "<br />");
                            //string emailSubject = notificationRow[0]["EmailSubject"].ToString();
                            //IsEmailSent = false;

                            StringBuilder str = new StringBuilder();

                            foreach (DataRow acutinrow in DistinctAuction.Rows)
                            {
                                strMsgBodyTemplate.Clear();
                                strMsgBodyTemplate.Append(notificationRow[0]["EmailTemplate"].ToString());
                                strMsgBodyTemplate.Replace("\n", "<br />");
                                string emailSubject = notificationRow[0]["EmailSubject"].ToString();
                                IsEmailSent = false;
                                ItemIds = LotIds = "";
                                strMsgBody.Clear();
                                strMsgBody.Append(strMsgBodyTemplate);
                                DataRow[] AuctionDetailsAuctionWise = dtAuctionDetials.Select("ClientId=" + row["ClientId"].ToString() + " and " + "WinnerUserId=" + row["WinnerUserId"].ToString() + " and " + "AuctionId=" + acutinrow["AuctionId"].ToString());

                                string strLotHeader = "<tr><td>AUCTION TIME</td> <td>LOT NO</td><td>GRADE</td> <td>BID BASIS</td><td>QTY</td><td>H1 BIDDER </td><td>WINNING PRICE</td><td>BID TIME</td><td>STATUS</td>";
                                string strLotBodyTemplate = "<tr><td>[[AUCTION-TIME]]</td> <td>[[LOT_NO]]</td> <td>[[Grade]]</td><td>[[BID_BASIS]]</td><td>[[QTY]]</td><td>[[H1_BIDDER]]</td><td>[[WINNING_PRICE]]</td><td>[[BID_TIME]]</td><td>[[STATUS]]</td>";
                                string strFooter = "<table border='0' cellpadding='0' cellspacing='0'><tr><td ><b><i>Note:  Subject to material availability at the time of dispatch.<br> You are request to pay the full material value after you receive the approval </b></i> <br><br>Thanks <br>Auction-it Team</td></tr></table>";

                                // StringBuilder strLotBody = new StringBuilder();
                                StringBuilder strTempLotBody = new StringBuilder();
                                StringBuilder strTempTr = new StringBuilder();
                                if (AuctionDetailsAuctionWise.Count() > 0)
                                {
                                    int lotid = 0;
                                    strMsgBody.Replace("[[CompaniesName]]", AuctionDetailsAuctionWise[0]["CompanyName"].ToString()).Replace("[[AuctionNumber]]", AuctionDetailsAuctionWise[0]["AuctionNumber"].ToString()).Replace("[[AuctionDate]]", AuctionDetailsAuctionWise[0]["AuctionDate"].ToString());
                                    strTempTr.Append(strLotHeader);
                                    Subject = emailSubject.Replace("[[AuctionName]]", AuctionDetailsAuctionWise[0]["AuctionNumber"].ToString()).Replace("[[Date]]", AuctionDetailsAuctionWise[0]["AuctionDate"].ToString());

                                    foreach (DataRow auctionRow in AuctionDetailsAuctionWise)
                                    {
                                        if (lotid == 0)
                                        {
                                            lotid = (int)auctionRow["LotID"];
                                            LotIds = LotIds.Length > 0 ? LotIds + "," + auctionRow["LotID"].ToString() : auctionRow["LotID"].ToString();
                                            ItemIds = ItemIds.Length > 0 ? ItemIds + "," + auctionRow["ItemId"].ToString() : auctionRow["ItemId"].ToString();
                                        }
                                        else
                                        {
                                            if (lotid != (int)auctionRow["LotID"])
                                            {

                                                strTempLotBody.Append("<table border='1' cellpadding='1' cellspacing='5' align=''>" + strTempTr.ToString() + " </table> <br><br>");

                                                lotid = (int)auctionRow["LotID"];
                                                strTempTr.Clear();
                                                strTempTr.Append(strLotHeader);

                                                ItemIds = ItemIds.Length > 0 ? ItemIds + "|" + auctionRow["ItemId"].ToString() : auctionRow["ItemId"].ToString();
                                                LotIds = LotIds.Length > 0 ? LotIds + "," + auctionRow["LotID"].ToString() : auctionRow["LotID"].ToString();
                                            }
                                            else
                                                ItemIds = ItemIds.Length > 0 ? ItemIds + "," + auctionRow["ItemId"].ToString() : auctionRow["ItemId"].ToString();
                                        }



                                        strTempTr.Append(strLotBodyTemplate.ToString());
                                        strTempTr.Replace("[[AUCTION-TIME]]", auctionRow["LotStartTime"].ToString()).Replace("[[LOT_NO]]", auctionRow["LotNumber"].ToString()).Replace("[[BID_BASIS]]", auctionRow["UOM"].ToString())
                                            .Replace("[[QTY]]", auctionRow["Quantity"].ToString()).Replace("[[H1_BIDDER]]", auctionRow["CompanyName"].ToString()).Replace("[[WINNING_PRICE]]", auctionRow["WiningAmount"].ToString()).Replace("[[BID_TIME]]", auctionRow["LastBidTime"].ToString())
                                            .Replace("[[STATUS]]", auctionRow["STATUS"].ToString()).Replace("[[Grade]]", auctionRow["Grade"].ToString());


                                    }

                                    //strTempLotBody.Append("<table border='1' cellpadding='5' cellspacing='5' align='center'>" + strTempTr.ToString() + "</table> <br><br>").Append(strFooter);
                                    strTempLotBody.Append("<table border='1' cellpadding='1' cellspacing='5' align=''>" + strTempTr.ToString() + "</table> <br><br>");

                                    strMsgBody.Replace("[[LotDetails]]", "<table border='0' align='left'><tr><td>" + strTempLotBody.ToString() + "<br>" + strFooter + "</td></tr></table>");



                                    try
                                    {
                                        // this.SendSMS(AuctionDetailsAuctionWise[0], notificationRow[0], SmtpDetails, notification);

                                        IsEmailSent = objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString(), ToEmailId: AuctionDetailsAuctionWise[0]["EmailId"].ToString(), CCEmailId: AuctionDetailsAuctionWise[0]["Acct_Mgr_EmailId"].ToString(), BCCEmailId: BCCEmail, SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(),
                                             SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: Subject, strBody: strMsgBody.ToString(), IsSendAttachment: false, path: null);


                                        //IsEmailSent = objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString(), ToEmailId: "vijay.Kumar@zimbra2.intellicomcenters.com", CCEmailId: "", BCCEmailId: "", SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(),
                                        //     SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: Subject, strBody: strMsgBody.ToString(), IsSendAttachment: false, path: null);

                                        NotificationDatalayer objNotificationDatalayer = new NotificationDatalayer();

                                        objNotificationDatalayer.AddUpdateNotificationLog(Convert.ToInt32(AuctionDetailsAuctionWise[0]["AuctionId"]), Convert.ToInt32(notification), AuctionDetailsAuctionWise[0]["WinnerUserId"].ToString(), IsEmailSent, false, AuctionDetailsAuctionWise[0]["EmailId"].ToString(), "", "", false, LotIds, ItemIds, strMsgBody.ToString());
                                    }
                                    catch (Exception ex)
                                    {
                                        NotificationDatalayer objNotificationDatalayer = new NotificationDatalayer();
                                        if (!objNotificationDatalayer.GetErrorLogRepetitiveStatus(Convert.ToInt32(AuctionDetailsAuctionWise[0]["AuctionId"]), Convert.ToInt32(notification), Convert.ToInt32(AuctionDetailsAuctionWise[0]["WinnerUserId"]), "approval"))
                                        {
                                            // objNotification.LogWrite(ex.Message);
                                            ErrorMeesage = "Please check below error details, When sending <br /> Notification Id :" + (Convert.ToInt32(notification)).ToString() + " <br /> AuctionId :" + AuctionDetailsAuctionWise[0]["AuctionId"].ToString() + " <br /> Winner Email Id :" + AuctionDetailsAuctionWise[0]["EmailId"].ToString() + " <br /> Email Contant:" + strMsgBody;
                                            objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString(), ToEmailId: ErrorEmail, CCEmailId: null, BCCEmailId: null,
                                                    SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(), SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: ErrorSubject, strBody: ErrorMeesage + "<br />" + ex.ToString(), IsSendAttachment: false, path: null);
                                            objNotificationDatalayer.AddUpdateNotificationLog(Convert.ToInt32(AuctionDetailsAuctionWise[0]["AuctionId"]), Convert.ToInt32(notification), AuctionDetailsAuctionWise[0]["WinnerUserId"].ToString(), false, false, AuctionDetailsAuctionWise[0]["EmailId"].ToString(), "", "", true, LotIds, ItemIds, ErrorMeesage + "<br />" + ex.ToString());
                                        }
                                    }

                                }


                            }
                        }
                        else
                        {
                            Notification objNotification = new Notification();
                            NotificationDatalayer objNotificationDatalayer = new NotificationDatalayer();
                            if (!objNotificationDatalayer.GetErrorLogRepetitiveStatus(Convert.ToInt32(dtAuctionDetials.Rows[0]["AuctionId"]), Convert.ToInt32(notification), Convert.ToInt32(dtAuctionDetials.Rows[0]["WinnerUserId"]), "approval"))
                            {
                                // objNotification.LogWrite(ex.Message);
                                string errorMessage = "Notification Not available ClientId:" + row["ClientId"].ToString() + " NotificationId : " + ((int)notification).ToString();

                                objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString(), ToEmailId: ErrorEmail, CCEmailId: null, BCCEmailId: null,
                                                  SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(), SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: InfoSubject, strBody: errorMessage, IsSendAttachment: false, path: null);
                                objNotificationDatalayer.AddUpdateNotificationLog(Convert.ToInt32(dtAuctionDetials.Rows[0]["AuctionId"]), Convert.ToInt32(notification), dtAuctionDetials.Rows[0]["WinnerUserId"].ToString(), false, false, dtAuctionDetials.Rows[0]["EmailId"].ToString(), "", "", true, "", "", errorMessage);
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                Notification objNotification = new Notification();
                NotificationDatalayer objNotificationDatalayer = new NotificationDatalayer();
                if (!objNotificationDatalayer.GetErrorLogRepetitiveStatus(Convert.ToInt32(dtAuctionDetials.Rows[0]["AuctionId"]), Convert.ToInt32(notification), Convert.ToInt32(dtAuctionDetials.Rows[0]["WinnerUserId"]), "approval"))
                {
                    // objNotification.LogWrite(ex.Message);
                    ErrorMeesage = "Please check below error details, When sending <br /> Notification Id :" + (Convert.ToInt32(notification)).ToString() + " <br /> AuctionId :" + dtAuctionDetials.Rows[0]["AuctionId"].ToString() + " <br /> Winner Email Id :" + dtAuctionDetials.Rows[0]["EmailId"].ToString();
                    objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString(), ToEmailId: ErrorEmail, CCEmailId: null, BCCEmailId: null,
                            SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(), SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: ErrorSubject, strBody: ErrorMeesage + "<br />" + ex.ToString(), IsSendAttachment: false, path: null);
                    objNotificationDatalayer.AddUpdateNotificationLog(Convert.ToInt32(dtAuctionDetials.Rows[0]["AuctionId"]), Convert.ToInt32(notification), dtAuctionDetials.Rows[0]["WinnerUserId"].ToString(), false, false, dtAuctionDetials.Rows[0]["EmailId"].ToString(), "", "", true, "", "", ErrorMeesage + "<br />" + ex.ToString());
                }
            }
        }

        private void sendH1BidderLotMail(DataTable dtAuctionDetials, DataTable dtClientNotification, DataTable dtSetting, DataRow SmtpDetails, NotificationType notification, string Subject)
        {
            try
            {
                string LotIds = "";
                string ItemIds = "";
                DataView dvAuctionDetials = new DataView(dtAuctionDetials);
                string[] columnNames = { "WinnerUserId" };
                DataTable DistinctWinner = dvAuctionDetials.ToTable(true, columnNames);

                string[] columnNamesAuction = { "AuctionId" };
                DataTable DistinctAuction = dvAuctionDetials.ToTable(true, columnNamesAuction);



                if (DistinctWinner != null && DistinctWinner.Rows.Count > 0 && DistinctAuction != null && DistinctAuction.Rows.Count > 0)
                {
                    foreach (DataRow row in DistinctWinner.Rows)
                    {
                        DataRow[] notificationRow = dtClientNotification.Select("NotificationId=" + ((int)notification).ToString());
                        DataRow[] rowSettings = dtSetting.Select("NotificationId=" + ((int)notification).ToString());
                        bool IsEmailSent = false;
                        if (notificationRow.Length > 0)
                        {
                            Notification objNotification = new Notification();

                            StringBuilder strMsgBodyTemplate = new StringBuilder();
                            StringBuilder strMsgBody = new StringBuilder();
                            StringBuilder str = new StringBuilder();

                            foreach (DataRow acutinrow in DistinctAuction.Rows)
                            {
                                strMsgBodyTemplate.Clear();
                                strMsgBodyTemplate.Append(notificationRow[0]["EmailTemplate"].ToString());
                                strMsgBodyTemplate.Replace("\n", "<br />");
                                if (!string.IsNullOrEmpty(notificationRow[0]["EmailSubject"].ToString().Trim()))
                                    Subject = notificationRow[0]["EmailSubject"].ToString();
                                IsEmailSent = false;

                                strMsgBody.Clear();
                                strMsgBody.Append(strMsgBodyTemplate);

                                DataRow[] AuctionDetailsAuctionWise = dtAuctionDetials.Select("WinnerUserId=" + row["WinnerUserId"].ToString() + " and " + "AuctionId=" + acutinrow["AuctionId"].ToString());

                                string strHeader = "<tr> <th>Date of Auction</th> <th>Sub Organization</th> <th>Catalog Name</th> <th>Lot No.</th><th>H1 Price **</th></tr>";
                                string strLotBodyTemplate = "<tr><td>[[DateofAuction]]</td><td>[[SubOrganization]]</td><td>[[CatalogName]]</td><td>[[LotNo]]</td><td>[[H1Price]]</td></tr>";

                                string strFooter = "<table border='0' cellpadding='0' cellspacing='0'><tr><td >**The above prices are subject to the approval from client. <br><br>Sincerely <br>iCom Analytics Limited <br><br> Visit us on the web at: www.auctionit.in <br><br> *** This is an automatically generated email, please do not reply to this email.***  </td></tr></table>";


                                // StringBuilder strLotBody = new StringBuilder();
                                StringBuilder strTempLotBody = new StringBuilder();
                                StringBuilder strTempTr = new StringBuilder();
                                if (AuctionDetailsAuctionWise.Count() > 0)
                                {

                                    strMsgBody.Replace("[[BidderCompaniesName]]", AuctionDetailsAuctionWise[0]["CompanyName"].ToString()).Replace("[[BidderAddress]]", AuctionDetailsAuctionWise[0]["RegisteredAddress"].ToString()).Replace("[[Date]]", DateTime.Now.Date.ToString("yyyy-MM-dd")).Replace("[[BidderName]]", AuctionDetailsAuctionWise[0]["BidderName"].ToString());
                                    strTempTr.Append(strHeader);
                                    //Subject = emailSubject.Replace("[[AuctionName]]", AuctionDetailsAuctionWise[0]["AuctionNumber"].ToString()).Replace("[[Date]]", AuctionDetailsAuctionWise[0]["AuctionDate"].ToString());

                                    foreach (DataRow auctionRow in AuctionDetailsAuctionWise)
                                    {
                                        strTempTr.Append(strLotBodyTemplate.ToString());
                                        strTempTr.Replace("[[DateofAuction]]", Convert.ToDateTime(auctionRow["DateofAuction"]).ToString("yyyy-MM-dd hh:mm:ss")).Replace("[[SubOrganization]]", auctionRow["SubOrganization"].ToString()).Replace("[[CatalogName]]", auctionRow["CatalogName"].ToString())
                                            .Replace("[[LotNo]]", auctionRow["LotNo"].ToString()).Replace("[[H1Price]]", auctionRow["H1Price"].ToString());
                                    }
                                    strTempLotBody.Append("<table width='100%' border='1' cellspacing='0' cellpadding='0' style='border: 1px solid #ddd;'>" + strTempTr.ToString() + "</table> <br><br>");
                                    strMsgBody.Replace("[[LotDetails]]", " <style> table th, table td { font-weight: normal; padding: 5px; font-size: 14px;} </style> <table  width='100%' border='0' cellspacing='0' cellpadding='0' align='left'><tr><td>" + strTempLotBody.ToString() + "<br>" + strFooter + "</td></tr></table>");


                                    try
                                    {
                                        NotificationDatalayer objNotificationDatalayer = new NotificationDatalayer();
                                        strimage = objNotificationDatalayer.GetTrakingImage(Convert.ToInt32(AuctionDetailsAuctionWise[0]["AuctionId"]), Convert.ToInt32(AuctionDetailsAuctionWise[0]["WinnerUserId"]), Convert.ToInt32(AuctionDetailsAuctionWise[0]["BidderCompId"]), Convert.ToInt32(notification), AuctionDetailsAuctionWise[0]["EmailId"].ToString());
                                        WhatsUpTest = strMsgBody.ToString().Replace("$whatsUpFooter$", GetWhatupFooter() + strimage);


                                        IsEmailSent = objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString(), ToEmailId: AuctionDetailsAuctionWise[0]["EmailId"].ToString(), CCEmailId: "", BCCEmailId: BCCEmail, SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(),
                                             SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: Subject, strBody: strMsgBody.ToString(), IsSendAttachment: false, path: null);


                                        objNotificationDatalayer.AddUpdateNotificationLog(Convert.ToInt32(AuctionDetailsAuctionWise[0]["AuctionId"]), Convert.ToInt32(notification), AuctionDetailsAuctionWise[0]["WinnerUserId"].ToString(), IsEmailSent, false, AuctionDetailsAuctionWise[0]["EmailId"].ToString(), "", "", false, LotIds, ItemIds, WhatsUpTest);
                                    }
                                    catch (Exception ex)
                                    {
                                        NotificationDatalayer objNotificationDatalayer = new NotificationDatalayer();
                                        if (!objNotificationDatalayer.GetErrorLogRepetitiveStatus(Convert.ToInt32(AuctionDetailsAuctionWise[0]["AuctionId"]), Convert.ToInt32(notification), Convert.ToInt32(AuctionDetailsAuctionWise[0]["WinnerUserId"])))
                                        {
                                            // objNotification.LogWrite(ex.Message);
                                            ErrorMeesage = "Please check below error details, When sending <br /> Notification Id :" + (Convert.ToInt32(notification)).ToString() + " <br /> AuctionId :" + AuctionDetailsAuctionWise[0]["AuctionId"].ToString() + " <br /> Winner Email Id :" + AuctionDetailsAuctionWise[0]["EmailId"].ToString() + " <br /> Email Contant:" + strMsgBody;
                                            objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString(), ToEmailId: ErrorEmail, CCEmailId: null, BCCEmailId: null,
                                                    SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(), SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: ErrorSubject, strBody: ErrorMeesage + "<br />" + ex.ToString(), IsSendAttachment: false, path: null);
                                            objNotificationDatalayer.AddUpdateNotificationLog(Convert.ToInt32(AuctionDetailsAuctionWise[0]["AuctionId"]), Convert.ToInt32(notification), AuctionDetailsAuctionWise[0]["WinnerUserId"].ToString(), false, false, AuctionDetailsAuctionWise[0]["EmailId"].ToString(), "", "", true, LotIds, ItemIds, ErrorMeesage + "<br />" + ex.ToString());
                                        }
                                    }
                                }
                            }
                        }
                        else
                        {
                            Notification objNotification = new Notification();
                            NotificationDatalayer objNotificationDatalayer = new NotificationDatalayer();
                            if (!objNotificationDatalayer.GetErrorLogRepetitiveStatus(Convert.ToInt32(dtAuctionDetials.Rows[0]["AuctionId"]), Convert.ToInt32(notification), Convert.ToInt32(dtAuctionDetials.Rows[0]["WinnerUserId"])))
                            {
                                // objNotification.LogWrite(ex.Message);
                                string errorMessage = "H1 Bidder Notification Not available NotificationId : " + ((int)notification).ToString();

                                objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString(), ToEmailId: ErrorEmail, CCEmailId: null, BCCEmailId: null,
                                                  SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(), SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: InfoSubject, strBody: errorMessage, IsSendAttachment: false, path: null);
                                objNotificationDatalayer.AddUpdateNotificationLog(Convert.ToInt32(dtAuctionDetials.Rows[0]["AuctionId"]), Convert.ToInt32(notification), dtAuctionDetials.Rows[0]["WinnerUserId"].ToString(), false, false, dtAuctionDetials.Rows[0]["EmailId"].ToString(), "", "", true, "", "", errorMessage);
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                Notification objNotification = new Notification();
                NotificationDatalayer objNotificationDatalayer = new NotificationDatalayer();
                if (!objNotificationDatalayer.GetErrorLogRepetitiveStatus(Convert.ToInt32(dtAuctionDetials.Rows[0]["AuctionId"]), Convert.ToInt32(notification), Convert.ToInt32(dtAuctionDetials.Rows[0]["WinnerUserId"])))
                {
                    // objNotification.LogWrite(ex.Message);
                    ErrorMeesage = "Please check below error details, When sending <br /> Notification Id :" + (Convert.ToInt32(notification)).ToString() + " <br /> AuctionId :" + dtAuctionDetials.Rows[0]["AuctionId"].ToString() + " <br /> Winner Email Id :" + dtAuctionDetials.Rows[0]["EmailId"].ToString();
                    objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString(), ToEmailId: ErrorEmail, CCEmailId: null, BCCEmailId: null,
                            SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(), SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: ErrorSubject, strBody: ErrorMeesage + "<br />" + ex.ToString(), IsSendAttachment: false, path: null);
                    objNotificationDatalayer.AddUpdateNotificationLog(Convert.ToInt32(dtAuctionDetials.Rows[0]["AuctionId"]), Convert.ToInt32(notification), dtAuctionDetials.Rows[0]["WinnerUserId"].ToString(), false, false, dtAuctionDetials.Rows[0]["EmailId"].ToString(), "", "", true, "", "", ErrorMeesage + "<br />" + ex.ToString());
                }
            }
        }

        private void sendCatalogNotification(DataTable dtAuctionDetials, DataTable dtClientNotification, DataTable dtSetting, DataRow SmtpDetails, NotificationType notification, string Subject, DataTable dtCatalog)
        {
            if (dtAuctionDetials.Rows.Count > 0)
            {
                Notification objNotification = new Notification();
                bool IsEmailSent = false;
                int AuctionId = 0;
                string strpath = AppDomain.CurrentDomain.BaseDirectory;
                string Filename = "";
                string NotificationCatelogueIdS = "";
                string NotificationCatelogueId = "";
                NotificationDatalayer objNotificationDatalayer = new NotificationDatalayer();
                foreach (DataRow row in dtAuctionDetials.Rows)
                {
                    IsEmailSent = false;
                    StringBuilder strMessage = new StringBuilder();
                    if (row["IsEmailSent"] != null && Convert.ToBoolean(row["IsEmailSent"]))
                    {
                        string catSubject = row["Subject"].ToString();
                        strMessage.Clear();
                        strMessage.Append(row["MessageBoday"].ToString());
                        if (AuctionId.ToString() != row["AuctionId"].ToString())
                        {
                            int.TryParse(row["AuctionId"].ToString(), out AuctionId);
                            DataRow[] catalog = dtCatalog.Select("AuctionId=" + AuctionId.ToString());
                            byte[] pdfBinary = (byte[])catalog[0]["Catalog"];
                            Filename = row["ClientCompanyName"].ToString().Replace(" ", "_") + "_" + AuctionId.ToString() + ".pdf";
                            Notification.GenerateCatalogFile(pdfBinary, strpath, Filename);
                        }
                        if (NotificationCatelogueId != row["NotificationCatelogueId"].ToString())
                        {
                            NotificationCatelogueId = row["NotificationCatelogueId"].ToString();
                            if (NotificationCatelogueIdS.Length > 0)
                                NotificationCatelogueIdS = NotificationCatelogueIdS + ',' + NotificationCatelogueId;
                            else
                                NotificationCatelogueIdS = NotificationCatelogueId;
                        }

                        try
                        {
                            IsEmailSent = objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString(), ToEmailId: row["EmailId"].ToString(), CCEmailId: "", BCCEmailId: "", SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(),
                                                   SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: catSubject, strBody: strMessage.ToString(), IsSendAttachment: true, path: strpath + Filename);
                            objNotificationDatalayer.AddUpdateNotificationLog(AuctionId, Convert.ToInt32(notification), row["BidderId"].ToString(), IsEmailSent, false, row["EmailId"].ToString(), "", "", false, NotificationCatelogueId, "0", strMessage.ToString());
                        }
                        catch (Exception ex)
                        {

                            if (!objNotificationDatalayer.GetErrorLogRepetitiveStatus(AuctionId, Convert.ToInt32(notification), Convert.ToInt32(row["BidderId"]), "notification"))
                            {
                                // objNotification.LogWrite(ex.Message);
                                ErrorMeesage = "Please check below error details, When sending <br /> Notification Id :" + (Convert.ToInt32(notification)).ToString() + " <br /> Notification Catalog Id :" + row["NotificationCatelogueId"].ToString() + " <br /> Bidder Email Id :" + dtAuctionDetials.Rows[0]["EmailId"].ToString();
                                objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString(), ToEmailId: ErrorEmail, CCEmailId: null, BCCEmailId: null,
                                        SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(), SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: ErrorSubject, strBody: ErrorMeesage + "<br />" + ex.ToString(), IsSendAttachment: false, path: null);
                                objNotificationDatalayer.AddUpdateNotificationLog(AuctionId, Convert.ToInt32(notification), row["BidderId"].ToString(), false, false, row["EmailId"].ToString(), "", "", true, "", "", ErrorMeesage + "<br />" + ex.ToString());
                            }

                        }
                    }
                }
                objNotificationDatalayer.UpdateCatalogNotification(NotificationCatelogueIdS);
            }

        }

        private void sendPaymentNotification(DataTable dtAuctionDetials, DataTable dtClientNotification, DataTable dtSetting, DataRow SmtpDetails, NotificationType notification, bool isNotificationForNewBuyer)
        {
            string errorMessage = "";
            Notification objNotification = new Notification();
            try
            {
                bool IsEmailSent = false;
                bool IsSMSSent = false;

                // For Notification Filter
                Int32 AuctionId = 6;
                string StrSMSTemplate = "";
                string StrTemplate = "";
                string Subject = "";

                string Year = System.DateTime.Now.Month < 4 ? (System.DateTime.Now.Year - 1).ToString() : System.DateTime.Now.Year.ToString();
                string FY = (System.DateTime.Now.Month < 4 ? (System.DateTime.Now.Year - 1).ToString() : System.DateTime.Now.Year.ToString()) + "-";
                FY = FY + (System.DateTime.Now.Month < 4 ? System.DateTime.Now.Year.ToString() : (System.DateTime.Now.Year + 1).ToString()).Substring(2, 2);

                if (isNotificationForNewBuyer)
                {
                    Subject = "Annual Subscription Charges for Auction-it";
                    StrSMSTemplate = "Dear Bidder, Your annual auctionit.com subscription fee of Rs 3,000/- plus GST is due. Please pay the same by clicking on https://imjo.in/DPWj27 to enjoy uninterrupted auction services.";
                    StrTemplate = "Dear <b>[[BidderCompaniesName]],</b><br><br>Greetings from www.auctionit.in, the preferred and trusted portal to buy scrap and rejected material of your choice from premier manufacturing institutions.<br><br>We have grown with your help & support and are always striving to add more products, auction features and world class customer service to our platform. In order to achieve this, we have decided to levy a nominal annual charge of Rs. 3,000 + GST, totaling to Rs. 3,540/- with effect from April 1st, " + Year + " for all bidders. The same can be paid online at the link provided below.<br><br>" + " https://imjo.in/DPWj27 " + "<br><br>Please feel free to email subscription@auctionit.in or call us at 011-66290050 for any assistance or clarification with this fee payment.<br><br><br>Best regards,<br><br>Ajeet Kumar Singh<br>Head – Service Delivery";
                }
                else
                {
                    Subject = "Reminder - Annual Subscription Charges for Auction-it";
                    StrSMSTemplate = "Dear Bidder, This is a reminder message that your annual auctionit.com subscription fee of Rs. 3,000/- plus GST is due. Please pay the same by clicking on https://imjo.in/DPWj27 to enjoy uninterrupted auction services.";
                    StrTemplate = "Dear <b>[[BidderCompaniesName]],</b><br><br>Greetings from www.auctionit.in, the preferred and trusted portal to buy scrap and rejected material of your choice from premier manufacturing institutions. Please note that your Annual Subscription for FY " + FY + " of Rs. 3,000 + 18% GST, totaling to Rs. 3,540/- is due and pending.<br><br>Please pay the same immediately to continue to use www.auctionit.in.<br><br>This fee needs to be paid online at the link provided below:<br><br>" + " https://imjo.in/DPWj27 " + "<br><br>Please ignore this mail, in case you have made the payment. Please feel free to email subscription@auctionit.in or call us at 011-66290050 for any assistance or clarification with this fee payment.<br><br>Best regards,<br><br>Ajeet Kumar Singh<br>Head – Service Delivery";
                }

                //second reminder
                //string StrTemplate = "Dear <b>[[BidderCompaniesName]],</b><br><br>  Greetings from www.auctionit.in , the preferred and trusted portal to buy scrap and rejected material of your choice from premier manufacturing institutions. This is our second reminder that your Annual Subscription for FY 2018-19 of Rs.3,000 + 18% GST, totalling to Rs.3,540/- is due and pending.<br><br> Please pay the same immediately to continue to use www.auctionit.in . <br><br>This fee needs to be paid online at the link provided below:<br><br>" + " https://imjo.in/DPWj27 " + "<br><br>Please ignore this mail, in case you have made the payment. Please feel free to email subscription@auctionit.in or call us at 011-66290050 for any assistance or clarification with this fee payment.<br><br>Best regards,<br><br>Ved Prakash<br>Head – Service Delivery";

                //Third reminder                
                //string StrTemplate = "Dear <b>[[BidderCompaniesName]],</b><br><br>  Greetings from www.auctionit.in , the preferred and trusted portal to buy scrap and rejected material of your choice from premier manufacturing institutions. This is our Third  Reminder that your Annual Subscription for FY 2018-19 of Rs.3,000 + 18% GST, totalling to Rs.3,540/- is due and pending.<br><br>  Please pay the same immediately to continue to use www.auctionit.in .<br><br>This fee needs to be paid online at the link provided below:<br><br>" + " https://imjo.in/DPWj27 " + "<br><br>Please ignore this mail, in case you have made the payment. Please feel free to email subscription@auctionit.in or call us at 011-66290050 for any assistance or clarification with this fee payment.<br><br>Best regards,<br><br>Ved Prakash<br>Head – Service Delivery";

                foreach (DataRow row in dtAuctionDetials.Rows)
                {
                    IsSMSSent = false;

                    StringBuilder strMessage = new StringBuilder();
                    NotificationDatalayer objNotificationDatalayer = new NotificationDatalayer();
                    try
                    {

                        if (row["IsSMSSent"] != null && Convert.ToBoolean(row["IsSMSSent"].ToString()) && row["NDNCAccepted"] != null && Convert.ToBoolean(row["NDNCAccepted"].ToString()))
                        {
                            try
                            {
                                StringBuilder SMSAPI = new StringBuilder();
                                SMSAPI.Append(SmtpDetails["SMSGatway_API_URL"] != null ? SmtpDetails["SMSGatway_API_URL"].ToString() : "");
                                SMSAPI.Replace("!!mobile!!", row["mobile"].ToString()).Replace("!!message!!", StrSMSTemplate.ToString());
                                string status = Notification.SendSMS(SMSAPI.ToString());
                                if (status == null || !status.Contains("SUBMIT_SUCCESS"))
                                {
                                    // objNotification.LogWrite(ex.Message);
                                    ErrorMeesage = "Please  check sms has failed, When sending sms <br /> Notification Id :" + (Convert.ToInt32(notification)).ToString() + " <br /> AuctionId :" + AuctionId.ToString() + "<br /> Mobile :" + row["mobile"].ToString() + " <br /> Email Id :" + row["EmailId"].ToString() + " <br /> sms URL With Contant:" + SMSAPI.ToString();
                                    objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString(), ToEmailId: ErrorEmail, CCEmailId: null, BCCEmailId: null, SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(), SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: ErrorSubject, strBody: ErrorMeesage + "<br />" + status, IsSendAttachment: false, path: null);
                                    objNotificationDatalayer.AddUpdateNotificationLog(AuctionId, Convert.ToInt32(notification), row["UserId"].ToString(), false, IsSMSSent, row["EmailId"].ToString(), "", "", true, "", "", ErrorMeesage + "<br />" + status);


                                }
                                else
                                {
                                    IsSMSSent = true;
                                    objNotificationDatalayer.AddUpdateNotificationLog(AuctionId, Convert.ToInt32(notification), row["UserId"].ToString(), false, IsSMSSent, row["mobile"].ToString(), "", "", false, "0", "0", SMSAPI.ToString());
                                }
                            }
                            catch (Exception ex)
                            {
                                errorMessage = ex.ToString();
                                objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString(), ToEmailId: ErrorEmail, CCEmailId: null, BCCEmailId: null,
                                                         SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(), SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: InfoSubject, strBody: errorMessage, IsSendAttachment: false, path: null);
                            }
                        }


                        if (row["IsEmailSent"] != null && Convert.ToBoolean(row["IsEmailSent"].ToString()))
                        {
                            IsEmailSent = false;
                            strMessage.Clear();
                            strMessage.Append(StrTemplate);
                            strMessage.Replace("[[BidderCompaniesName]]", row["CompanyName"].ToString());
                            IsEmailSent = objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString(), ToEmailId: row["EmailId"].ToString(), CCEmailId: "", BCCEmailId: BCCEmail, SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(),
                                                   SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: Subject, strBody: strMessage.ToString(), IsSendAttachment: false, path: null);

                            objNotificationDatalayer.AddUpdateNotificationLog(AuctionId, Convert.ToInt32(notification), row["UserId"].ToString(), IsEmailSent, false, row["EmailId"].ToString(), "", "", false, "0", "0", strMessage.ToString());
                        }
                    }
                    catch (Exception ex)
                    {
                        errorMessage = ex.ToString();
                        objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString(), ToEmailId: ErrorEmail, CCEmailId: null, BCCEmailId: null,
                                                 SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(), SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: InfoSubject, strBody: errorMessage, IsSendAttachment: false, path: null);
                        objNotificationDatalayer.AddUpdateNotificationLog(0, Convert.ToInt32(notification), row["UserId"].ToString(), IsEmailSent, false, row["EmailId"].ToString(), "", "", true, "0", "0", errorMessage);
                    }
                }
            }
            catch (Exception ex)
            {
                errorMessage = ex.ToString();
                objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString(), ToEmailId: ErrorEmail, CCEmailId: null, BCCEmailId: null,
                                         SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(), SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: InfoSubject, strBody: errorMessage, IsSendAttachment: false, path: null);
            }

        }

        private void sendSubscriptionPaymentEmailNotification(DataTable dtAuctionDetials, DataTable dtClientNotification, DataTable dtSetting, DataRow SmtpDetails, NotificationType notification, bool isNotificationForNewBuyer)
        {


        }

        private void sendNotificationDashboardGuidelineNotification(DataTable dtAuctionDetials, DataTable dtClientNotification, DataTable dtSetting, DataRow SmtpDetails, NotificationType notification, string Subject)
        {
            string errorMessage = "";
            Notification objNotification = new Notification();
            try
            {
                bool IsEmailSent = false;
                Int32 AuctionId = 1;

                string StrTemplate = "Dear <b>[[BidderCompaniesName]],</b><br><br>  Greetings from www.auctionit.in , the preferred and trusted portal to buy scrap and rejected material of your choice from premier manufacturing institutions.<br><br> As you may know, we have recently added a functionality called 'Dashboard' to our portal. This is an online business intelligence tool that assists you to view H1, Approved, Lifted & Balance quantities and values of your bid orders, and is updated on a daily basis. Please find attached a self-explanatory guide to help you understand & use this feature.<br><br>Please email or call us at 011-66290050 for any assistance or clarification. <br><br>Best regards,<br><br>Ajeet Kumar Singh<br>Head – Service Delivery";
                //string StrTemplate = "Dear <b>[[BidderCompaniesName]],</b><br><br>  Greetings from www.auctionit.in , the preferred and trusted portal to buy scrap and rejected material of your choice from premier manufacturing institutions.<br><br> As you may know, we have recently added a functionality called 'Dashboard' to our portal. This is an online business intelligence tool that assists you to view H1, Approved, Lifted & Balance quantities and values of your bid orders, and is updated on a daily basis. Please find attached a self-explanatory guide to help you understand & use this feature. <br><br>We would also like to take this opportunity to remind you to pay the Annual Subscription of Rs.3,000 + 18% GST, totalling to Rs.3,540/-for FY 2018-19,if not paid so far. Please pay the same at https://imjo.in/DPWj27 . This will help us to continue providing and maintaining such best in class product features.<br><br>Please email subscription@auctionit.in or call us at 011-66290050 for any assistance or clarification.   <br><br>Best regards,<br><br>Ved Prakash<br>Head – Service Delivery";

                foreach (DataRow row in dtAuctionDetials.Rows)
                {
                    StringBuilder strMessage = new StringBuilder();
                    NotificationDatalayer objNotificationDatalayer = new NotificationDatalayer();
                    try
                    {
                        if (row["IsEmailSent"] != null && Convert.ToBoolean(row["IsEmailSent"].ToString()))
                        {
                            IsEmailSent = false;
                            strMessage.Clear();
                            strMessage.Append(StrTemplate);
                            strMessage.Replace("[[BidderCompaniesName]]", row["CompanyName"].ToString());

                            string strpath = AppDomain.CurrentDomain.BaseDirectory;
                            strpath = strpath + "Bidder_Dashboard_Guide.pdf";
                            IsEmailSent = objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString(), ToEmailId: row["EmailId"].ToString(), CCEmailId: "", BCCEmailId: BCCEmail, SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(),
                                SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: Subject, strBody: strMessage.ToString(), IsSendAttachment: true, path: strpath);

                            objNotificationDatalayer.AddUpdateNotificationLog(AuctionId, Convert.ToInt32(notification), row["UserId"].ToString(), IsEmailSent, false, row["EmailId"].ToString(), "", "", false, "0", "0", strMessage.ToString());
                        }
                    }
                    catch (Exception ex)
                    {
                        errorMessage = ex.ToString();
                        objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString(), ToEmailId: ErrorEmail, CCEmailId: null, BCCEmailId: null,
                            SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(), SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: InfoSubject, strBody: errorMessage, IsSendAttachment: false, path: null);
                        objNotificationDatalayer.AddUpdateNotificationLog(0, Convert.ToInt32(notification), row["UserId"].ToString(), IsEmailSent, false, row["EmailId"].ToString(), "", "", true, "0", "0", errorMessage);
                    }
                }
            }
            catch (Exception ex)
            {
                errorMessage = ex.ToString();
                objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString(), ToEmailId: ErrorEmail, CCEmailId: null, BCCEmailId: null,
                    SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(), SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: InfoSubject, strBody: errorMessage, IsSendAttachment: false, path: null);
            }

        }

        private void SendSMS(DataRow auctionRow, DataRow notificationRow, DataRow SmtpDetails, NotificationType notification)
        {
            string SendSMSBody = "";
            bool IsSMSSent = false;
            try
            {
                if (notificationRow != null && (bool)notificationRow["SendSMS"] && notificationRow["SendSMS"] != null && notificationRow["SMSTemplate"] != null && notificationRow["SMSTemplate"].ToString().Length > 0)
                {
                    StringBuilder SMSBody = new StringBuilder();
                    SMSBody.Append(notificationRow["SMSTemplate"] != null ? notificationRow["SMSTemplate"].ToString() : "");
                    SMSBody.Replace("[[AuctionNumber]]", auctionRow["AuctionNumber"].ToString());
                    SMSBody.Replace("[[AuctionDate]]", auctionRow["AuctionDate"].ToString());
                    bool containsStartTimeColumn = auctionRow.Table.Columns.Contains("StartTime");
                    if (containsStartTimeColumn)
                        SMSBody.Replace("[[AuctionStartTime]]", auctionRow["StartTime"].ToString());

                    SMSBody.Replace("&", "%26");

                    StringBuilder SMSAPI = new StringBuilder();
                    SMSAPI.Append(SmtpDetails["SMSGatway_API_URL"] != null ? SmtpDetails["SMSGatway_API_URL"].ToString() : "");

                    SMSAPI.Replace("!!mobile!!", auctionRow["mobile"].ToString()).Replace("!!message!!", SMSBody.ToString());
                    string status = Notification.SendSMS(SMSAPI.ToString());

                    NotificationDatalayer objNotificationDatalayer = new NotificationDatalayer();
                    if (status == null || !status.Contains("SUBMIT_SUCCESS"))
                    {

                        Notification objNotification = new Notification();
                        if (!objNotificationDatalayer.GetErrorLogRepetitiveStatus(Convert.ToInt32(auctionRow["AuctionId"]), Convert.ToInt32(notification), Convert.ToInt32(auctionRow["UserId"])))
                        {
                            // objNotification.LogWrite(ex.Message);
                            ErrorMeesage = "Please  check sms has failed, When sending sms <br /> Notification Id :" + (Convert.ToInt32(notification)).ToString() + " <br /> AuctionId :" + auctionRow["AuctionId"].ToString() + "<br /> Mobile :" + auctionRow["mobile"].ToString() + " <br /> Email Id :" + auctionRow["EmailId"].ToString() + " <br /> sms URL With Contant:" + SMSAPI.ToString();
                            objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString(), ToEmailId: ErrorEmail, CCEmailId: null, BCCEmailId: null,
                                SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(), SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: ErrorSubject, strBody: ErrorMeesage + "<br />" + status, IsSendAttachment: false, path: null);

                            objNotificationDatalayer.AddUpdateNotificationLog(Convert.ToInt32(auctionRow["AuctionId"]), Convert.ToInt32(notification), auctionRow["UserId"].ToString(), false, IsSMSSent, auctionRow["EmailId"].ToString(), "", "", true, "", "", ErrorMeesage + "<br />" + status);
                        }
                    }
                    else
                    {
                        IsSMSSent = true;
                        objNotificationDatalayer.AddUpdateNotificationLog(Convert.ToInt32(auctionRow["AuctionId"]), Convert.ToInt32(notification), auctionRow["UserId"].ToString(), false, IsSMSSent, auctionRow["mobile"].ToString(), "", "", true);
                    }
                }

            }
            catch (Exception ex)
            {
                NotificationDatalayer objNotificationDatalayer = new NotificationDatalayer();
                Notification objNotification = new Notification();
                if (!objNotificationDatalayer.GetErrorLogRepetitiveStatus(Convert.ToInt32(auctionRow["AuctionId"]), Convert.ToInt32(notification), Convert.ToInt32(auctionRow["UserId"])))
                {
                    // objNotification.LogWrite(ex.Message);
                    ErrorMeesage = "Please check below error , When sending sms <br /> Notification Id :" + (Convert.ToInt32(notification)).ToString() + " <br /> AuctionId :" + auctionRow["AuctionId"].ToString() + "<br /> Mobile :" + auctionRow["mobile"].ToString() + " <br /> Email Id :" + auctionRow["EmailId"].ToString() + " <br /> Email Contant:" + SendSMSBody;
                    objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString(), ToEmailId: ErrorEmail, CCEmailId: null, BCCEmailId: null,
                        SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(), SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: ErrorSubject, strBody: ErrorMeesage + "<br />" + ex.ToString(), IsSendAttachment: false, path: null);

                    objNotificationDatalayer.AddUpdateNotificationLog(Convert.ToInt32(auctionRow["AuctionId"]), Convert.ToInt32(notification), auctionRow["UserId"].ToString(), false, IsSMSSent, auctionRow["EmailId"].ToString(), "", "", true, "", "", ErrorMeesage + "<br />" + ex.ToString());
                }
            }
        }

        public bool SMSAlert()
        {
            bool status = true;
            DataSet ds = new DataSet();

            NotificationDatalayer objNotificationDatalayer = new NotificationDatalayer();
            string smsstatus = objNotificationDatalayer.SMSCount(ref ds);
            int SMSCount = 0;

            try
            {
                SMSCount = Convert.ToInt32(Convert.ToDecimal(smsstatus));
            }
            catch (Exception ex)
            {
                status = false;
                smsstatus = "SMS Status: " + smsstatus + ". Error Message: " + ex.Message;
            }


            Notification objNotification = new Notification();

            if (!status)
            {
                status = objNotification.SendEmail(FromEmailId: strFromEmailId, FromDisplayName: strFromDisplayName
                    , ToEmailId: strToEmailId
                    , CCEmailId: strCCEmailId
                    , BCCEmailId: strBCCEmailId
                    , SmtpHost: strSmtpHost
                    , SmtpPort: intSmtpPort
                    , IsSSLEnabled: boolIsSSLEnabled
                    , SmptUserId: strSmptUserId
                    , SmptPassword: strSmptPassword
                    , strSubtect: "**Error Checking SMS Balance"
                    , strBody: "Error Checking SMS Balance. <br /> <br /> Error message is " + smsstatus
                    , IsSendAttachment: false, path: null);
            }
            else if (status == true)
            {
                //if (SMSCount > 2500) return status;

                DataRow SmtpDetails = ds.Tables[0].Rows[0];
                DataRow AddressDetail = ds.Tables[1].Rows[0];

                string ToEmail = "", CCEmail = "", mailSubject = "", mailBody = "";

                if (SMSCount > 2500)
                {
                    ToEmail = "arun.sharma@jindalx.com";
                    CCEmail = "";
                    mailSubject = AddressDetail["Subject"].ToString() + " is " + SMSCount.ToString();
                    mailBody = "";
                }
                else if (SMSCount >= 1001 && SMSCount <= 2500)
                {
                    ToEmail = AddressDetail["CCEmail"].ToString();
                    CCEmail = AddressDetail["CCEmail"].ToString();
                    mailSubject = "**SEMI CRITICAL || " + AddressDetail["Subject"].ToString() + " is " + SMSCount.ToString();
                    mailBody = "Hi All, <br /> <br /> Greetings. <br /><br /> SMS balance is about to reach to threshold mark of 1000. <br/> <br />Current SMS Count is " + SMSCount.ToString() + ".<br /><br />Thanks & regards,<br />Auction-IT team.";
                }
                else if (SMSCount < 1001)
                {
                    ToEmail = AddressDetail["ToEmail"].ToString();
                    CCEmail = AddressDetail["CCEmail"].ToString();
                    mailSubject = "**CRITICAL || " + AddressDetail["Subject"].ToString() + " is " + SMSCount.ToString();
                    mailBody = "Hi All, <br /> <br /> Greetings. <br /><br /> SMS balance is reached to threshold of 1000. <br/> <br />Current SMS Count is " + SMSCount.ToString() + ".<br /><br />Thanks & regards,<br />Auction-IT team.";
                }

                status = objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString()
                    , ToEmailId: ToEmail
                    , CCEmailId: CCEmail
                    , BCCEmailId: AddressDetail["BCCEmail"].ToString()
                    , SmtpHost: SmtpDetails["Host"].ToString()
                    , SmtpPort: Convert.ToInt32(SmtpDetails["Port"])
                    , IsSSLEnabled: false
                    , SmptUserId: SmtpDetails["EmailUserName"].ToString()
                    , SmptPassword: SmtpDetails["EmailPassword"].ToString()
                    , strSubtect: mailSubject
                    , strBody: mailBody
                    , IsSendAttachment: false, path: null);
            }

            return status;
        }

        public bool SendInActiveBuyer()
        {
            bool status = true;
            string strpath = AppDomain.CurrentDomain.BaseDirectory;
            string filename = strpath + "InActiveBuyerReport.xlsx";

            string EmailBody = "";

            DataSet ds = new DataSet();
            string msg = "";
            NotificationDatalayer objNotificationDatalayer = new NotificationDatalayer();
            status = objNotificationDatalayer.GenerateExcelFileforInactiveBidder(filename, ref ds, ref msg);

            Notification objNotification = new Notification();

            if (!status)
            {
                status = objNotification.SendEmail(FromEmailId: strFromEmailId, FromDisplayName: strFromDisplayName
                    , ToEmailId: strToEmailId
                    , CCEmailId: strCCEmailId
                    , BCCEmailId: strBCCEmailId
                    , SmtpHost: strSmtpHost
                    , SmtpPort: intSmtpPort
                    , IsSSLEnabled: boolIsSSLEnabled
                    , SmptUserId: strSmptUserId
                    , SmptPassword: strSmptPassword
                    , strSubtect: "**Error while generating InAtive Bidder report"
                    , strBody: "Error while generating report is " + msg
                    , IsSendAttachment: false, path: null);
            }
            else if (ds.Tables.Count == 2 && status == true)
            {
                DataRow SmtpDetails = ds.Tables[ds.Tables.Count - 2].Rows[0];
                DataRow AddressDetail = ds.Tables[ds.Tables.Count - 1].Rows[0];

                status = objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString()
                    , ToEmailId: AddressDetail["ToEmail"].ToString()
                    , CCEmailId: AddressDetail["CCEmail"].ToString()
                    , BCCEmailId: AddressDetail["BCCEmail"].ToString()
                    , SmtpHost: SmtpDetails["Host"].ToString()
                    , SmtpPort: Convert.ToInt32(SmtpDetails["Port"])
                    , IsSSLEnabled: false
                    , SmptUserId: SmtpDetails["EmailUserName"].ToString()
                    , SmptPassword: SmtpDetails["EmailPassword"].ToString()
                    , strSubtect: AddressDetail["Subject"].ToString()
                    , strBody: "Inactive Bidder Report already generated for day.<br />Thanks & regards,<br />Auction-IT team."
                    , IsSendAttachment: false, path: null);
            }
            else if (ds.Tables.Count > 4 && status == true)
            {
                DataRow SmtpDetails = ds.Tables[ds.Tables.Count - 2].Rows[0];
                DataRow AddressDetail = ds.Tables[ds.Tables.Count - 1].Rows[0];
                DataTable tblSummary = ds.Tables[ds.Tables.Count - 3];

                EmailBody = "<tr style='background-color:gray; color:#fff; font-weight:bold;'><th style='width:150px;text-align:center;'>Date</th><th style='text-align:center;'> Count Of Bidders who have not participated in last 90 days </th><th style='text-align:center;'> Count Bidders who never participated</th> <th style='text-align:right;'> Count Of Bidder who have not Attached in last 90 days </th></tr>";
                foreach (DataRow row in tblSummary.Rows)
                {
                    EmailBody = EmailBody + "<tr><td style='text-align:center;'> " + Convert.ToDateTime(row["EmailDate"].ToString()).ToString("dd-MMM-yyyy") + "</td><td style='text-align:center;'> " + row["WhoNotpaticipatedIn90Days"].ToString() + " </td><td style='text-align:center;'> " + row["WhoNeverPaticipated"].ToString() + "</td><td style='text-align:center;'> " + row["WhoNotAttachedIn90Days"].ToString() + "</td></tr>";
                }

                EmailBody = "<table  border='1' >" + EmailBody + "</table>";

                status = objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString()
                    , ToEmailId: AddressDetail["ToEmail"].ToString()
                    , CCEmailId: AddressDetail["CCEmail"].ToString()
                    , BCCEmailId: AddressDetail["BCCEmail"].ToString()
                    , SmtpHost: SmtpDetails["Host"].ToString()
                    , SmtpPort: Convert.ToInt32(SmtpDetails["Port"])
                    , IsSSLEnabled: false
                    , SmptUserId: SmtpDetails["EmailUserName"].ToString()
                    , SmptPassword: SmtpDetails["EmailPassword"].ToString()
                    , strSubtect: AddressDetail["Subject"].ToString()
                    , strBody: "Hi All, <br /><br /> Greetings.<br /><br />Please find attached excel file containing following: <br>1)	Bidder who have not participated in last 90 days.<br>2)	Bidder who never participated <br>3)Bidder who have not attached in last 90 days<br><br>Also, below is the summary for your reference<br>  " + EmailBody + " <br /><br /> <br />Thanks & regards,<br />Auction-IT team."
                    , IsSendAttachment: true, path: filename);

            }

            return status;
        }

        public bool SendWeeklyCallingReport()
        {

            bool status = true;
            string strpath = AppDomain.CurrentDomain.BaseDirectory;
            string filename = strpath + "WeeklyCallingReport_" + DateTime.Now.Year.ToString() + "_" + DateTime.Now.Month.ToString() + "_" + DateTime.Now.Day.ToString() + ".xlsx";

            DataSet ds = new DataSet();
            //string msg = "";
            NotificationDatalayer objNotificationDatalayer = new NotificationDatalayer();
            ds = objNotificationDatalayer.GenerateWeeklyCallingReport_ExcelFile(filename);

            if (ds.Tables.Count > 2)
            {
                DataTable summary = ds.Tables[1];
                DataTable SummryData = ds.Tables[2];
                DataRow AddressDetail = ds.Tables[0].Rows[0];
                DataRow SmtpDetails = ds.Tables[4].Rows[0];

                string strBody =
                    "<div> Hi All, <br><br> Greetings. <br><br>Please find below weekly status of auction calling from " +
                    AddressDetail["FromDate"].ToString() + " onwards..<br><br> <table border='1'>" +
                    "<tr style='background-color:gray; color:#fff; font-weight:bold;'><th colspan='2' rowspan ='2' style='text-align:left;'> </th> <th colspan='2' style='text-align:center;'>Last Week </th><th colspan='2' style='text-align:center;'>" +
                    AddressDetail["LastWeekh_1"].ToString() + "</th><th colspan='2' style='text-align:center;'>" +
                    AddressDetail["LastWeekh_2"].ToString() + "</th><th colspan='2' style='text-align:center;'>" +
                    AddressDetail["LastWeekh_3"].ToString() + "</th> </tr>" +
                    "<tr style='background-color:gray; color:#fff; font-weight:bold;'> <th style='text-align:center;'># Suggested</th> <th style='text-align:center;'># Called</th> <th style='text-align:center;'># Suggested</th> <th style='text-align:center;'># Called</th> <th style='text-align:center;'># Suggested</th> <th style='text-align:center;'># Called</th> <th style='text-align:center;'># Suggested</th> <th style='text-align:center;'># Called</th> </tr>";

                foreach (DataRow row in summary.Rows)
                {
                    strBody = strBody + "<tr> <td colspan='2'  style='text-align:left;font-weight:bold;'>" +
                              row["Data type"].ToString() +
                              "</td> <th style='text-align:right;font-weight:normal;'>" +
                              row["lastweek_suggested"].ToString() +
                              "</th> <td style='text-align:right;'>" + row["lastweek_called"].ToString() +
                              "</td> <td style='text-align:right;'>" + row["lastweek1_suggested"].ToString() +
                              "</td> <td style='text-align:right;'>" + row["lastweek1_called"].ToString() +
                              "</td> <td style='text-align:right;'>" + row["lastweek2_suggested"].ToString() +
                              "</td> <td style='text-align:right;'>" + row["lastweek2_called"].ToString() +
                              "</td> <td style='text-align:right;'>" + row["lastweek3_suggested"].ToString() +
                              "</td> <td style='text-align:right;'>" + row["lastweek3_called"].ToString() +
                              "</td> </tr>";
                }

                strBody = strBody + "</table>";

                StringBuilder strSummary = new StringBuilder();
                strSummary.Append(
                    " <br><br>Below is the auction wise calling status summary for auctions conducted between " +
                    AddressDetail["FromDate"].ToString() + " to  " + AddressDetail["ToDate"].ToString() +
                    " <br><br> <table border='1'><tr style='background-color:gray; color:#fff; font-weight:bold;'>");

                foreach (DataColumn col in SummryData.Columns)
                {
                    strSummary.Append("<th style='text-align:center;'> " + col.Caption + " </th>");
                }

                strSummary.Append("</tr>");

                foreach (DataRow row in SummryData.Rows)
                {
                    strSummary.Append("<tr>");
                    foreach (DataColumn col in SummryData.Columns)
                    {
                        if (col.ColumnName == "Auction Number")
                        {
                            strSummary.Append("<td style='text-align:left;'> " + row[col.ColumnName].ToString() +
                                              " </th>");
                        }
                        else
                        {
                            strSummary.Append("<td style='text-align:center;'> " + row[col.ColumnName].ToString() +
                                              " </th>");
                        }


                    }

                    strSummary.Append("</tr>");
                }

                strSummary.Append("</table>");

                strBody = strBody + strSummary.ToString() + " <br><br> Thanks & regards,<br>Auction-IT team.</div>";

                Notification objNotification = new Notification();
                status = objNotification.SendEmail(
                    FromEmailId: SmtpDetails["EmailUserName"].ToString(),
                    FromDisplayName: SmtpDetails["DisplayName"].ToString()
                    , ToEmailId: AddressDetail["ToEmail"].ToString()
                    , CCEmailId: AddressDetail["CCEmail"].ToString()
                    , BCCEmailId: AddressDetail["BCCEmail"].ToString()
                    , SmtpHost: SmtpDetails["Host"].ToString()
                    , SmtpPort: Convert.ToInt32(SmtpDetails["Port"])
                    , IsSSLEnabled: false
                    , SmptUserId: SmtpDetails["EmailUserName"].ToString()
                    , SmptPassword: SmtpDetails["EmailPassword"].ToString()
                    , strSubtect: AddressDetail["Subject"].ToString()
                    , strBody: strBody
                    , IsSendAttachment: true, path: filename);
                if (status)
                {
                    objNotificationDatalayer.AddUpdateNotificationLog(0, 82, "0", true, false, AddressDetail["ToEmail"].ToString(), AddressDetail["CCEmail"].ToString(), AddressDetail["BCCEmail"].ToString(), false, "", "", strBody);
                }
            }

            return status;
        }

        public bool SendBidderMonthlyReport(string Month, string Year)
        {
            bool status = true;
            string strpath = AppDomain.CurrentDomain.BaseDirectory;
            string filename = strpath + "BidderMonthlyReport_" + Month + "_" + Year + ".xlsx";
            DeletePreviousFiles(strpath, "BidderMonthlyReport_", ".xlsx", Month + "_" + Year);
            DataSet ds = new DataSet();
            string msg = "";
            NotificationDatalayer objNotificationDatalayer = new NotificationDatalayer();
            status = objNotificationDatalayer.GenerateExcelFileforBidderMonthlyReport(filename, Month, Year, ref ds, ref msg);

            Notification objNotification = new Notification();

            if (!status)
            {
                status = objNotification.SendEmail(FromEmailId: strFromEmailId, FromDisplayName: strFromDisplayName
                    , ToEmailId: strToEmailId
                    , CCEmailId: strCCEmailId
                    , BCCEmailId: strBCCEmailId
                    , SmtpHost: strSmtpHost
                    , SmtpPort: intSmtpPort
                    , IsSSLEnabled: boolIsSSLEnabled
                    , SmptUserId: strSmptUserId
                    , SmptPassword: strSmptPassword
                    , strSubtect: "**Error while generating Bidder monthly report"
                    , strBody: "Error while generating Bidder monthly report is " + msg
                    , IsSendAttachment: false, path: null);
            }
            else if (ds.Tables.Count == 2 && status == true)
            {
                DataRow SmtpDetails = ds.Tables[ds.Tables.Count - 2].Rows[0];
                DataRow AddressDetail = ds.Tables[ds.Tables.Count - 1].Rows[0];

                status = objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString()
                    , ToEmailId: AddressDetail["ToEmail"].ToString()
                    , CCEmailId: AddressDetail["CCEmail"].ToString()
                    , BCCEmailId: AddressDetail["BCCEmail"].ToString()
                    , SmtpHost: SmtpDetails["Host"].ToString()
                    , SmtpPort: Convert.ToInt32(SmtpDetails["Port"])
                    , IsSSLEnabled: false
                    , SmptUserId: SmtpDetails["EmailUserName"].ToString()
                    , SmptPassword: SmtpDetails["EmailPassword"].ToString()
                    , strSubtect: AddressDetail["Subject"].ToString()
                    , strBody: "Bidder Monthly Report already generated for Period " + Month + "-" + Year + ".<br />Thanks & regards,<br />Auction-IT team."
                    , IsSendAttachment: false, path: null);
            }
            else if (ds.Tables.Count > 2 && status == true)
            {
                DataRow SmtpDetails = ds.Tables[ds.Tables.Count - 2].Rows[0];
                DataRow AddressDetail = ds.Tables[ds.Tables.Count - 1].Rows[0];

                status = objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString()
                    , ToEmailId: AddressDetail["ToEmail"].ToString()
                    , CCEmailId: AddressDetail["CCEmail"].ToString()
                    , BCCEmailId: AddressDetail["BCCEmail"].ToString()
                    , SmtpHost: SmtpDetails["Host"].ToString()
                    , SmtpPort: Convert.ToInt32(SmtpDetails["Port"])
                    , IsSSLEnabled: false
                    , SmptUserId: SmtpDetails["EmailUserName"].ToString()
                    , SmptPassword: SmtpDetails["EmailPassword"].ToString()
                    , strSubtect: AddressDetail["Subject"].ToString()
                    , strBody: "Hi All, <br /><br /> Greetings.<br /><br />Please find attached Bidder monthly report for period " + Month + "-" + Year + ".<br /><br />Thanks & regards,<br />Auction-IT team."
                    , IsSendAttachment: true, path: filename);
            }

            return status;
        }

        public bool SendMonthlyReport(string Month, string Year)
        {
            bool status = true;
            string strpath = AppDomain.CurrentDomain.BaseDirectory;
            string filename = strpath + "MonthlyReport_" + Month + "_" + Year + ".xlsx";
            DeletePreviousFiles(strpath, "MonthlyReport_", ".xlsx", Month + "_" + Year);
            DataSet ds = new DataSet();
            string msg = "";
            NotificationDatalayer objNotificationDatalayer = new NotificationDatalayer();
            status = objNotificationDatalayer.GenerateExcelFileforMonthlyReport(filename, Month, Year, ref ds, ref msg);

            Notification objNotification = new Notification();

            if (!status)
            {
                status = objNotification.SendEmail(FromEmailId: strFromEmailId, FromDisplayName: strFromDisplayName
                    , ToEmailId: strToEmailId
                    , CCEmailId: strCCEmailId
                    , BCCEmailId: strBCCEmailId
                    , SmtpHost: strSmtpHost
                    , SmtpPort: intSmtpPort
                    , IsSSLEnabled: boolIsSSLEnabled
                    , SmptUserId: strSmptUserId
                    , SmptPassword: strSmptPassword
                    , strSubtect: "**Error while generating monthly report"
                    , strBody: "Error while generating monthly report is " + msg
                    , IsSendAttachment: false, path: null);
            }
            else if (ds.Tables.Count == 2 && status == true)
            {
                DataRow SmtpDetails = ds.Tables[ds.Tables.Count - 2].Rows[0];
                DataRow AddressDetail = ds.Tables[ds.Tables.Count - 1].Rows[0];

                status = objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString()
                    , ToEmailId: AddressDetail["ToEmail"].ToString()
                    , CCEmailId: AddressDetail["CCEmail"].ToString()
                    , BCCEmailId: AddressDetail["BCCEmail"].ToString()
                    , SmtpHost: SmtpDetails["Host"].ToString()
                    , SmtpPort: Convert.ToInt32(SmtpDetails["Port"])
                    , IsSSLEnabled: false
                    , SmptUserId: SmtpDetails["EmailUserName"].ToString()
                    , SmptPassword: SmtpDetails["EmailPassword"].ToString()
                    , strSubtect: AddressDetail["Subject"].ToString()
                    , strBody: "Monthly report already generated for Period " + Month + "-" + Year + ".<br />Thanks & regards,<br />Auction-IT team."
                    , IsSendAttachment: false, path: null);
            }
            else if (ds.Tables.Count > 2 && status == true)
            {
                DataRow SmtpDetails = ds.Tables[ds.Tables.Count - 2].Rows[0];
                DataRow AddressDetail = ds.Tables[ds.Tables.Count - 1].Rows[0];

                status = objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString()
                    , ToEmailId: AddressDetail["ToEmail"].ToString()
                    , CCEmailId: AddressDetail["CCEmail"].ToString()
                    , BCCEmailId: AddressDetail["BCCEmail"].ToString()
                    , SmtpHost: SmtpDetails["Host"].ToString()
                    , SmtpPort: Convert.ToInt32(SmtpDetails["Port"])
                    , IsSSLEnabled: false
                    , SmptUserId: SmtpDetails["EmailUserName"].ToString()
                    , SmptPassword: SmtpDetails["EmailPassword"].ToString()
                    , strSubtect: AddressDetail["Subject"].ToString()
                    , strBody: "Hi All, <br /><br /> Greetings.<br /><br />Please find attached monthly report for period " + Month + "-" + Year + ".<br /><br />Thanks & regards,<br />Auction-IT team."
                    , IsSendAttachment: true, path: filename);
            }

            return status;
        }
        //


        public bool SendWeeklyOpenEmailStats(string StartDate, string EndDate)
        {
            bool status = true;
            string strpath = AppDomain.CurrentDomain.BaseDirectory;
            string filename = strpath + "OpenEmailStats_" + StartDate.Replace("/", "") + "_" + EndDate.Replace("/", "") + ".xlsx";
            DeletePreviousFiles(strpath, "OpenEmailStats_", ".xlsx", StartDate.Replace("/", "") + "_" + EndDate.Replace("/", ""));
            DataSet ds = new DataSet();
            string msg = "";
            NotificationDatalayer objNotificationDatalayer = new NotificationDatalayer();
            status = objNotificationDatalayer.GenerateOpenEmailStatsReport(filename, StartDate, EndDate, ref ds, ref msg);

            Notification objNotification = new Notification();

            if (!status)
            {
                status = objNotification.SendEmail(FromEmailId: strFromEmailId, FromDisplayName: strFromDisplayName
                    , ToEmailId: strToEmailId
                    , CCEmailId: strCCEmailId
                    , BCCEmailId: strBCCEmailId
                    , SmtpHost: strSmtpHost
                    , SmtpPort: intSmtpPort
                    , IsSSLEnabled: boolIsSSLEnabled
                    , SmptUserId: strSmptUserId
                    , SmptPassword: strSmptPassword
                    , strSubtect: "**Error while generating Weekly Open Email Rate report"
                    , strBody: "Error while generating Weekly Open Email Rate report is " + msg
                    , IsSendAttachment: false, path: null);
            }
            else if (ds.Tables.Count == 2 && status == true)
            {
                DataRow SmtpDetails = ds.Tables[ds.Tables.Count - 2].Rows[0];
                DataRow AddressDetail = ds.Tables[ds.Tables.Count - 1].Rows[0];

                status = objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString()
                    , ToEmailId: AddressDetail["ToEmail"].ToString()
                    , CCEmailId: AddressDetail["CCEmail"].ToString()
                    , BCCEmailId: AddressDetail["BCCEmail"].ToString()
                    , SmtpHost: SmtpDetails["Host"].ToString()
                    , SmtpPort: Convert.ToInt32(SmtpDetails["Port"])
                    , IsSSLEnabled: false
                    , SmptUserId: SmtpDetails["EmailUserName"].ToString()
                    , SmptPassword: SmtpDetails["EmailPassword"].ToString()
                    , strSubtect: AddressDetail["Subject"].ToString()
                    , strBody: "Weekly Open Email Rate report already generated for period " + StartDate + " to " + EndDate + ".<br />Thanks & regards,<br />Auction-IT team."
                    , IsSendAttachment: false, path: null);
            }
            else if (ds.Tables.Count > 2 && status == true)
            {
                DataRow SmtpDetails = ds.Tables[ds.Tables.Count - 2].Rows[0];
                DataRow AddressDetail = ds.Tables[ds.Tables.Count - 1].Rows[0];

                status = objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString()
                    , ToEmailId: AddressDetail["ToEmail"].ToString()
                    , CCEmailId: AddressDetail["CCEmail"].ToString()
                    , BCCEmailId: AddressDetail["BCCEmail"].ToString()
                    , SmtpHost: SmtpDetails["Host"].ToString()
                    , SmtpPort: Convert.ToInt32(SmtpDetails["Port"])
                    , IsSSLEnabled: false
                    , SmptUserId: SmtpDetails["EmailUserName"].ToString()
                    , SmptPassword: SmtpDetails["EmailPassword"].ToString()
                    , strSubtect: AddressDetail["Subject"].ToString()
                    , strBody: OpenEmailBody(StartDate, EndDate, ds.Tables[0])
                    , IsSendAttachment: true, path: filename);
            }

            return status;
        }

        private string OpenEmailBody(string StartDate, string EndDate, DataTable dt)
        {
            string strbody = "<span style='font-family:Verdana;font-size:12px'>Hi All, <br /><br /> Greetings.<br /><br />Below grid contains the Open Email Stats for period of " + StartDate + " to " + EndDate + ".<br /><br />";

            strbody = strbody + "<table  border='2' cellpadding='10' style='font-family:Verdana;font-size:12px;text-align:center'>";
            strbody = strbody + "<tr>";

            for (int i = 0; i < dt.Columns.Count; i++)
            {
                strbody = strbody + "<td>" + dt.Columns[i].ColumnName + "</td>";
            };

            strbody = strbody + "</tr>";

            for (int i = 0; i < dt.Rows.Count; i++)
            {

                strbody = strbody + "<tr>";

                for (int j = 0; j < dt.Columns.Count; j++)
                {
                    strbody = strbody + "<td>" + dt.Rows[i][j] + "</td>";
                };

                strbody = strbody + "</tr>";

            };
            strbody = strbody + "</table><br /><br />Also, Auction wise open email stats have been attached for your reference.<br /> <br />Regards,<br />Auction-IT team.</span>";

            return strbody;
        }

        public bool SendWeeklyReport(string StartDate, string EndDate)
        {
            bool status = true;
            string strpath = AppDomain.CurrentDomain.BaseDirectory;
            string filename = strpath + "WeeklyReport_" + StartDate.Replace("/", "") + "_" + EndDate.Replace("/", "") + ".xlsx";
            DeletePreviousFiles(strpath, "WeeklyReport_", ".xlsx", StartDate.Replace("/", "") + "_" + EndDate.Replace("/", ""));
            DataSet ds = new DataSet();
            string msg = "";
            NotificationDatalayer objNotificationDatalayer = new NotificationDatalayer();
            status = objNotificationDatalayer.GenerateExcelFileforWeeklyReport(filename, StartDate, EndDate, ref ds, ref msg);

            Notification objNotification = new Notification();

            if (!status)
            {
                status = objNotification.SendEmail(FromEmailId: strFromEmailId, FromDisplayName: strFromDisplayName
                    , ToEmailId: strToEmailId
                    , CCEmailId: strCCEmailId
                    , BCCEmailId: strBCCEmailId
                    , SmtpHost: strSmtpHost
                    , SmtpPort: intSmtpPort
                    , IsSSLEnabled: boolIsSSLEnabled
                    , SmptUserId: strSmptUserId
                    , SmptPassword: strSmptPassword
                    , strSubtect: "**Error while generating weekly report"
                    , strBody: "Error while generating weekly report is " + msg
                    , IsSendAttachment: false, path: null);
            }
            else if (ds.Tables.Count == 2 && status == true)
            {
                DataRow SmtpDetails = ds.Tables[ds.Tables.Count - 2].Rows[0];
                DataRow AddressDetail = ds.Tables[ds.Tables.Count - 1].Rows[0];

                status = objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString()
                    , ToEmailId: AddressDetail["ToEmail"].ToString()
                    , CCEmailId: AddressDetail["CCEmail"].ToString()
                    , BCCEmailId: AddressDetail["BCCEmail"].ToString()
                    , SmtpHost: SmtpDetails["Host"].ToString()
                    , SmtpPort: Convert.ToInt32(SmtpDetails["Port"])
                    , IsSSLEnabled: false
                    , SmptUserId: SmtpDetails["EmailUserName"].ToString()
                    , SmptPassword: SmtpDetails["EmailPassword"].ToString()
                    , strSubtect: AddressDetail["Subject"].ToString()
                    , strBody: "Weekly report already generated for period " + StartDate + " to " + EndDate + ".<br />Thanks & regards,<br />Auction-IT team."
                    , IsSendAttachment: false, path: null);
            }
            else if (ds.Tables.Count > 2 && status == true)
            {
                DataRow SmtpDetails = ds.Tables[ds.Tables.Count - 2].Rows[0];
                DataRow AddressDetail = ds.Tables[ds.Tables.Count - 1].Rows[0];

                status = objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString()
                    , ToEmailId: AddressDetail["ToEmail"].ToString()
                    , CCEmailId: AddressDetail["CCEmail"].ToString()
                    , BCCEmailId: AddressDetail["BCCEmail"].ToString()
                    , SmtpHost: SmtpDetails["Host"].ToString()
                    , SmtpPort: Convert.ToInt32(SmtpDetails["Port"])
                    , IsSSLEnabled: false
                    , SmptUserId: SmtpDetails["EmailUserName"].ToString()
                    , SmptPassword: SmtpDetails["EmailPassword"].ToString()
                    , strSubtect: AddressDetail["Subject"].ToString()
                    , strBody: "Hi All, <br /><br /> Greetings.<br /><br />Please find attached weekly report for period " + StartDate + " to " + EndDate + ".<br /><br />Thanks & regards,<br />Auction-IT team."
                    , IsSendAttachment: true, path: filename);
            }

            return status;
        }

        public bool SendNonJSLRevenueReport()
        {
            string StartDate = DateTime.Now.Date.ToShortDateString();
            bool status = true;
            string strpath = AppDomain.CurrentDomain.BaseDirectory;
            string filename = strpath + "RevenueReport_" + StartDate.Replace("/", "") + ".xlsx";

            DeletePreviousFiles(strpath, "RevenueReport", ".xlsx", StartDate.Replace("/", ""));

            DataSet ds = new DataSet();
            string msg = "";
            NotificationDatalayer objNotificationDatalayer = new NotificationDatalayer();
            status = objNotificationDatalayer.GenerateExcelFileforNonJSLRevenueReport(filename, ref ds, ref msg);

            Notification objNotification = new Notification();

            if (!status)
            {
                status = objNotification.SendEmail(FromEmailId: strFromEmailId, FromDisplayName: strFromDisplayName
                    , ToEmailId: strToEmailId
                    , CCEmailId: strCCEmailId
                    , BCCEmailId: strBCCEmailId
                    , SmtpHost: strSmtpHost
                    , SmtpPort: intSmtpPort
                    , IsSSLEnabled: boolIsSSLEnabled
                    , SmptUserId: strSmptUserId
                    , SmptPassword: strSmptPassword
                    , strSubtect: "**Error while generating weekly report"
                    , strBody: "Error while generating weekly report." + msg
                    , IsSendAttachment: false, path: null);
            }
            else if (ds.Tables.Count == 2 && status == true)
            {
                DataRow SmtpDetails = ds.Tables[0].Rows[0];
                DataRow AddressDetail = ds.Tables[1].Rows[0];

                status = objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString()
                    , ToEmailId: AddressDetail["ToEmail"].ToString()
                    , CCEmailId: AddressDetail["CCEmail"].ToString()
                    , BCCEmailId: AddressDetail["BCCEmail"].ToString()
                    , SmtpHost: SmtpDetails["Host"].ToString()
                    , SmtpPort: Convert.ToInt32(SmtpDetails["Port"])
                    , IsSSLEnabled: false
                    , SmptUserId: SmtpDetails["EmailUserName"].ToString()
                    , SmptPassword: SmtpDetails["EmailPassword"].ToString()
                    , strSubtect: AddressDetail["Subject"].ToString()
                    , strBody: "Revenue report already generated for " + StartDate + ".<br />Thanks & regards,<br />Auction-IT team."
                    , IsSendAttachment: false, path: null);
            }
            else if (ds.Tables.Count >= 3 && status == true)
            {
                DataRow SmtpDetails = ds.Tables[ds.Tables.Count - 2].Rows[0];
                DataRow AddressDetail = ds.Tables[ds.Tables.Count - 1].Rows[0];
                DataTable dt = ds.Tables[ds.Tables.Count - 3];

                status = objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString()
                    , ToEmailId: AddressDetail["ToEmail"].ToString()
                    , CCEmailId: AddressDetail["CCEmail"].ToString()
                    , BCCEmailId: AddressDetail["BCCEmail"].ToString()
                    , SmtpHost: SmtpDetails["Host"].ToString()
                    , SmtpPort: Convert.ToInt32(SmtpDetails["Port"])
                    , IsSSLEnabled: false
                    , SmptUserId: SmtpDetails["EmailUserName"].ToString()
                    , SmptPassword: SmtpDetails["EmailPassword"].ToString()
                    , strSubtect: AddressDetail["Subject"].ToString()
                    , strBody: "Hi All, <br /><br /> Greetings.<br /><br />Please find attached revenue report for Date " + StartDate + ". Also, snapshot of the report has been mentioned in below grid.<br /><br /> " + GetRevenueEmailBody(dt) + "<br /><br />Thanks & regards,<br />Auction-IT team."
                    , IsSendAttachment: true, path: filename);
            }

            return status;
        }

        public bool SendNonJSLRevenueReportNewLogic()
        {
            string StartDate = DateTime.Now.Date.ToShortDateString();
            bool status = true;
            string strpath = AppDomain.CurrentDomain.BaseDirectory;
            string filename = strpath + "RevenueReport_NewLogic_" + StartDate.Replace("/", "") + ".xlsx";

            DeletePreviousFiles(strpath, "RevenueReport_NewLogic_", ".xlsx", StartDate.Replace("/", ""));

            DataSet ds = new DataSet();
            string msg = "";
            NotificationDatalayer objNotificationDatalayer = new NotificationDatalayer();
            status = objNotificationDatalayer.GenerateExcelFileforNonJSLRevenueReportNewLogic(filename, ref ds, ref msg);

            Notification objNotification = new Notification();

            if (!status)
            {
                status = objNotification.SendEmail(FromEmailId: strFromEmailId, FromDisplayName: strFromDisplayName
                    , ToEmailId: strToEmailId
                    , CCEmailId: strCCEmailId
                    , BCCEmailId: strBCCEmailId
                    , SmtpHost: strSmtpHost
                    , SmtpPort: intSmtpPort
                    , IsSSLEnabled: boolIsSSLEnabled
                    , SmptUserId: strSmptUserId
                    , SmptPassword: strSmptPassword
                    , strSubtect: "**Error while generating weekly report"
                    , strBody: "Error while generating weekly report." + msg
                    , IsSendAttachment: false, path: null);
            }
            else if (ds.Tables.Count == 2 && status == true)
            {
                DataRow SmtpDetails = ds.Tables[0].Rows[0];
                DataRow AddressDetail = ds.Tables[1].Rows[0];

                status = objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString()
                    , ToEmailId: AddressDetail["ToEmail"].ToString()
                    , CCEmailId: AddressDetail["CCEmail"].ToString()
                    , BCCEmailId: AddressDetail["BCCEmail"].ToString()
                    , SmtpHost: SmtpDetails["Host"].ToString()
                    , SmtpPort: Convert.ToInt32(SmtpDetails["Port"])
                    , IsSSLEnabled: false
                    , SmptUserId: SmtpDetails["EmailUserName"].ToString()
                    , SmptPassword: SmtpDetails["EmailPassword"].ToString()
                    , strSubtect: AddressDetail["Subject"].ToString()
                    , strBody: "Revenue report already generated for " + StartDate + ".<br />Thanks & regards,<br />Auction-IT team."
                    , IsSendAttachment: false, path: null);
            }
            else if (ds.Tables.Count >= 3 && status == true)
            {
                DataRow SmtpDetails = ds.Tables[ds.Tables.Count - 2].Rows[0];
                DataRow AddressDetail = ds.Tables[ds.Tables.Count - 1].Rows[0];
                DataTable dt = ds.Tables[ds.Tables.Count - 3];

                status = objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString()
                    , ToEmailId: AddressDetail["ToEmail"].ToString()
                    , CCEmailId: AddressDetail["CCEmail"].ToString()
                    , BCCEmailId: AddressDetail["BCCEmail"].ToString()
                    , SmtpHost: SmtpDetails["Host"].ToString()
                    , SmtpPort: Convert.ToInt32(SmtpDetails["Port"])
                    , IsSSLEnabled: false
                    , SmptUserId: SmtpDetails["EmailUserName"].ToString()
                    , SmptPassword: SmtpDetails["EmailPassword"].ToString()
                    , strSubtect: AddressDetail["Subject"].ToString()
                    , strBody: "Hi All, <br /><br /> Greetings.<br /><br />Please find attached revenue report based on new logic for Date " + StartDate + ". Also, snapshot of the report has been mentioned in below grid.<br /><br /> " + GetRevenueEmailBody(dt) + "<br /><br />Thanks & regards,<br />Auction-IT team."
                    , IsSendAttachment: true, path: filename);
            }

            return status;
        }

        private void DeletePreviousFiles(string dirPath, string fileNameStartsWith, string fileNameEndsWith, string fileNameToBeKept)
        {
            try
            {
                string[] files = Directory.GetFiles(dirPath);

                foreach (string file in files)
                {
                    if (file.Contains(fileNameStartsWith) && file.EndsWith(fileNameEndsWith))
                    {
                        if (!file.Contains(fileNameToBeKept))
                        {
                            File.Delete(file);
                        }
                    }

                }
            }
            catch (Exception)
            {
                throw;
            }
        }

        public string GetWhatupFooter()
        {
            return "<br><hr /><br><table border='0'><tr><td rowspan='2'><img src='https://auctionit.in/Assets/img/w1.png' alt='Icon' width='70px' height='70px'></td><td calspan='5'><strong>WE ARE NOW ON WHATSAPP.</strong> <td></tr>  <tr><td calspan='5'>For information on upcomming auctions, past wins & more, Send <strong>Hi</strong> to <strong>8448246762</strong> or <a href='https://wa.me/918448246762?text=Hi'>Click Here</a> <td></tr> </table>";
        }

        private string GetRevenueEmailBody(DataTable dt)
        {
            StringBuilder st = new StringBuilder();
            st.Append("<table style='text-align:left;' border='1' ><tr style='background-color:#000; color:#fff; font-weight:bold;'><td>Particulars</td><td>Amount (Rs. In Cr)</td></tr>");
            foreach (DataRow dr in dt.Rows)
            {
                st.Append("<tr><td style='text-align:left;'>" + dr[0].ToString() + "</td><td style='text-align:right;'>" + dr[1].ToString() + "</td></tr>");
            }
            st.Append("</table>");
            return st.ToString();

        }

        public bool SendBenchmarkPriceStatus()
        {
            bool status = true;

            string StartDate = DateTime.Now.Date.ToShortDateString();

            if (DateTime.Now.DayOfWeek == DayOfWeek.Monday || DateTime.Now.DayOfWeek == DayOfWeek.Tuesday)
                StartDate = DateTime.Now.Date.AddDays(-3).ToShortDateString();
            else
                StartDate = DateTime.Now.Date.AddDays(-2).ToShortDateString();

            DataSet ds = new DataSet();
            string msg = "";
            NotificationDatalayer objNotificationDatalayer = new NotificationDatalayer();
            status = objNotificationDatalayer.GenerateBenchmarkPriceStatus(ref ds, ref msg);

            Notification objNotification = new Notification();

            if (!status)
            {
                status = objNotification.SendEmail(FromEmailId: strFromEmailId, FromDisplayName: strFromDisplayName
                    , ToEmailId: strToEmailId
                    , CCEmailId: strCCEmailId
                    , BCCEmailId: strBCCEmailId
                    , SmtpHost: strSmtpHost
                    , SmtpPort: intSmtpPort
                    , IsSSLEnabled: boolIsSSLEnabled
                    , SmptUserId: strSmptUserId
                    , SmptPassword: strSmptPassword
                    , strSubtect: "**Error while fetching benchmark price status"
                    , strBody: "Error while fetching benchmark price status." + msg
                    , IsSendAttachment: false, path: null);
            }
            else if (ds.Tables.Count == 2 && status == true)
            {
                DataRow SmtpDetails = ds.Tables[0].Rows[0];
                DataRow AddressDetail = ds.Tables[1].Rows[0];

                status = objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString()
                    , ToEmailId: AddressDetail["ToEmail"].ToString()
                    , CCEmailId: AddressDetail["CCEmail"].ToString()
                    , BCCEmailId: AddressDetail["BCCEmail"].ToString()
                    , SmtpHost: SmtpDetails["Host"].ToString()
                    , SmtpPort: Convert.ToInt32(SmtpDetails["Port"])
                    , IsSSLEnabled: false
                    , SmptUserId: SmtpDetails["EmailUserName"].ToString()
                    , SmptPassword: SmtpDetails["EmailPassword"].ToString()
                    , strSubtect: AddressDetail["Subject"].ToString()
                    , strBody: "Benchmark price status for " + StartDate + "  has been sent.<br />Thanks & regards,<br />Auction-IT team."
                    , IsSendAttachment: false, path: null);
            }
            else if (ds.Tables.Count == 3 && status == true)
            {
                DataTable dt = ds.Tables[0];
                DataRow SmtpDetails = ds.Tables[1].Rows[0];
                DataRow AddressDetail = ds.Tables[2].Rows[0];

                status = objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString()
                    , ToEmailId: AddressDetail["ToEmail"].ToString()
                    , CCEmailId: AddressDetail["CCEmail"].ToString()
                    , BCCEmailId: AddressDetail["BCCEmail"].ToString()
                    , SmtpHost: SmtpDetails["Host"].ToString()
                    , SmtpPort: Convert.ToInt32(SmtpDetails["Port"])
                    , IsSSLEnabled: false
                    , SmptUserId: SmtpDetails["EmailUserName"].ToString()
                    , SmptPassword: SmtpDetails["EmailPassword"].ToString()
                    , strSubtect: AddressDetail["Subject"].ToString()
                    , strBody: "Hi All, <br /><br /> Greetings.<br /><br />Below is the Benchmark Material Price Status for last 30 days starting " + StartDate + ".<br /><br /> " + GetBenchmarkPriceStatusEmailBody(dt) + "<br /><br />Thanks & regards,<br />Auction-IT team."
                    , IsSendAttachment: false, path: "");
            }

            return status;
        }

        private string GetBenchmarkPriceStatusEmailBody(DataTable dt)
        {
            StringBuilder st = new StringBuilder();
            st.Append("<table style='text-align:left;' border='1' ><tr style='background-color:#000; color:#fff; font-weight:bold;'><td>Date</td><td>Updated Price Count</td><td>Not Updated Price Count</td></tr>");
            foreach (DataRow dr in dt.Rows)
            {
                st.Append("<tr><td style='text-align:left;'>" + dr[0].ToString() + "</td><td style='text-align:right;'>" + dr[1].ToString() + "</td><td style='text-align:right;'>" + dr[2].ToString() + "</td></tr>");
            }
            st.Append("</table>");
            return st.ToString();

        }

        public bool SendNewItems()
        {
            string StartDate = DateTime.Now.Date.ToShortDateString();
            bool status = true;
            string strpath = AppDomain.CurrentDomain.BaseDirectory;
            string filename = strpath + "NewItemStatus_" + StartDate.Replace("/", "") + ".xlsx";
            DeletePreviousFiles(strpath, "NewItemStatus_", ".xlsx", StartDate.Replace("/", ""));
            DataSet ds = new DataSet();
            string msg = "";
            NotificationDatalayer objNotificationDatalayer = new NotificationDatalayer();
            status = objNotificationDatalayer.GenerateExcelFileforNewItemsStatus(filename, ref ds, ref msg);

            Notification objNotification = new Notification();

            if (!status)
            {
                status = objNotification.SendEmail(FromEmailId: strFromEmailId, FromDisplayName: strFromDisplayName
                    , ToEmailId: strToEmailId
                    , CCEmailId: strCCEmailId
                    , BCCEmailId: strBCCEmailId
                    , SmtpHost: strSmtpHost
                    , SmtpPort: intSmtpPort
                    , IsSSLEnabled: boolIsSSLEnabled
                    , SmptUserId: strSmptUserId
                    , SmptPassword: strSmptPassword
                    , strSubtect: "**Error while generating Item Status"
                    , strBody: "Error while generating Item Status." + msg
                    , IsSendAttachment: false, path: null);
            }
            else if (ds.Tables.Count == 2 && status == true)
            {
                DataRow SmtpDetails = ds.Tables[0].Rows[0];
                DataRow AddressDetail = ds.Tables[1].Rows[0];

                status = objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString()
                    , ToEmailId: AddressDetail["ToEmail"].ToString()
                    , CCEmailId: AddressDetail["CCEmail"].ToString()
                    , BCCEmailId: AddressDetail["BCCEmail"].ToString()
                    , SmtpHost: SmtpDetails["Host"].ToString()
                    , SmtpPort: Convert.ToInt32(SmtpDetails["Port"])
                    , IsSSLEnabled: false
                    , SmptUserId: SmtpDetails["EmailUserName"].ToString()
                    , SmptPassword: SmtpDetails["EmailPassword"].ToString()
                    , strSubtect: AddressDetail["Subject"].ToString()
                    , strBody: "Item Status report already generated for " + StartDate + ".<br />Thanks & regards,<br />Auction-IT team."
                    , IsSendAttachment: false, path: null);
            }
            else if (ds.Tables.Count >= 3 && status == true)
            {
                DataRow SmtpDetails = ds.Tables[ds.Tables.Count - 2].Rows[0];
                DataRow AddressDetail = ds.Tables[ds.Tables.Count - 1].Rows[0];

                status = objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString()
                    , ToEmailId: AddressDetail["ToEmail"].ToString()
                    , CCEmailId: AddressDetail["CCEmail"].ToString()
                    , BCCEmailId: AddressDetail["BCCEmail"].ToString()
                    , SmtpHost: SmtpDetails["Host"].ToString()
                    , SmtpPort: Convert.ToInt32(SmtpDetails["Port"])
                    , IsSSLEnabled: false
                    , SmptUserId: SmtpDetails["EmailUserName"].ToString()
                    , SmptPassword: SmtpDetails["EmailPassword"].ToString()
                    , strSubtect: AddressDetail["Subject"].ToString()
                    , strBody: "Hi All, <br /><br /> Greetings.<br /><br />Please find attached new Item Status report for Date " + StartDate + ".<br /><br />Thanks & regards,<br />Auction-IT team."
                    , IsSendAttachment: true, path: filename);
            }
            return status;
        }

        public bool SendSurveyStatus()
        {
            string StartDate = DateTime.Now.Date.ToShortDateString();
            bool status = true;

            string strpath = AppDomain.CurrentDomain.BaseDirectory;
            string filename = strpath + "SurveyStatus_" + StartDate.Replace("/", "") + ".xlsx";

            DeletePreviousFiles(strpath, "SurveyStatus_", ".xlsx", StartDate.Replace("/", ""));

            DataSet ds = new DataSet();
            string msg = "";
            NotificationDatalayer objNotificationDatalayer = new NotificationDatalayer();
            status = objNotificationDatalayer.GenerateExcelFileforSurveyStatus(filename, ref ds, ref msg);

            Notification objNotification = new Notification();

            if (!status)
            {
                status = objNotification.SendEmail(FromEmailId: strFromEmailId, FromDisplayName: strFromDisplayName
                    , ToEmailId: strToEmailId
                    , CCEmailId: strCCEmailId
                    , BCCEmailId: strBCCEmailId
                    , SmtpHost: strSmtpHost
                    , SmtpPort: intSmtpPort
                    , IsSSLEnabled: boolIsSSLEnabled
                    , SmptUserId: strSmptUserId
                    , SmptPassword: strSmptPassword
                    , strSubtect: "**Error while generating Item Status"
                    , strBody: "Error while generating Item Status." + msg
                    , IsSendAttachment: false, path: null);
            }
            else if (ds.Tables.Count == 2 && status == true)
            {
                DataRow SmtpDetails = ds.Tables[0].Rows[0];
                DataRow AddressDetail = ds.Tables[1].Rows[0];

                status = objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString()
                    , ToEmailId: AddressDetail["ToEmail"].ToString()
                    , CCEmailId: AddressDetail["CCEmail"].ToString()
                    , BCCEmailId: AddressDetail["BCCEmail"].ToString()
                    , SmtpHost: SmtpDetails["Host"].ToString()
                    , SmtpPort: Convert.ToInt32(SmtpDetails["Port"])
                    , IsSSLEnabled: false
                    , SmptUserId: SmtpDetails["EmailUserName"].ToString()
                    , SmptPassword: SmtpDetails["EmailPassword"].ToString()
                    , strSubtect: AddressDetail["Subject"].ToString()
                    , strBody: "Item Status report already generated for " + StartDate + ".<br />Thanks & regards,<br />Auction-IT team."
                    , IsSendAttachment: false, path: null);
            }
            else if (ds.Tables.Count >= 3 && status == true)
            {
                DataRow SmtpDetails = ds.Tables[ds.Tables.Count - 2].Rows[0];
                DataRow AddressDetail = ds.Tables[ds.Tables.Count - 1].Rows[0];

                if (ds.Tables[0].Rows.Count > 0)
                {
                    DataTable dt = ds.Tables[0];
                    msg = "<html><body><table border='0' style ='font-family:Calibri; font-size:15px;'><tr><td>Dear All,<br /><br />";
                    msg = msg + "Please find below the summary of Survey Status.Also, survey detail file has been atteched for your reference.<br /><br />";
                    msg = msg + "<table border='1' style ='font-family:Calibri; font-size:15px;text-align:center;'>";
                    msg = msg + "<tr>";

                    foreach (DataColumn dc in dt.Columns)
                    {
                        msg = msg + "<td>" + dc.ColumnName + "</td>";
                    }
                    msg = msg + "</tr>";
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        msg = msg + "<tr>";
                        for (int c = 0; c < dt.Columns.Count; c++)
                        {
                            msg = msg + "<td style='text-align:center;'>" + dt.Rows[i][c].ToString() + "</td>";
                        }
                    }
                    msg = msg + "</tr>";
                    msg = msg + "</table><br><br>With Best Regards,<br>Auction-it Team<br><br><span style='font:8'>This is an auto generated email. Please do not reply on this.</span></td></tr></table></body></html>";

                    status = objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString()
                        , ToEmailId: AddressDetail["ToEmail"].ToString()
                        , CCEmailId: AddressDetail["CCEmail"].ToString()
                        , BCCEmailId: AddressDetail["BCCEmail"].ToString()
                        , SmtpHost: SmtpDetails["Host"].ToString()
                        , SmtpPort: Convert.ToInt32(SmtpDetails["Port"])
                        , IsSSLEnabled: false
                        , SmptUserId: SmtpDetails["EmailUserName"].ToString()
                        , SmptPassword: SmtpDetails["EmailPassword"].ToString()
                        , strSubtect: AddressDetail["Subject"].ToString()
                        , strBody: msg
                        , IsSendAttachment: true, path: filename);
                }
            }
            return status;
        }

        private bool SendBuyerListForAnnualSubscriptionForWhatsAppMsgBlast()
        {
            bool status = true;

            string StartDate = DateTime.Now.Date.ToShortDateString();

            string strpath = AppDomain.CurrentDomain.BaseDirectory;
            string filename = strpath + "BuyerList_" + StartDate.Replace("/", "") + ".xlsx";
            DeletePreviousFiles(strpath, "BuyerList_", ".xlsx", StartDate.Replace("/", ""));
            DataSet ds = new DataSet();
            string msg = "";
            NotificationDatalayer objNotificationDatalayer = new NotificationDatalayer();
            status = objNotificationDatalayer.GenerateExcelFileforSubscriptionBuyer(filename, ref ds, ref msg);

            msg = "<html><body><span style ='font-family:Calibri; font-size:15px;'>Dear All,<br /><br />";
            msg = msg + "Please find attached excel file containing list of eligible buyers for subscription.<br /><br />";
            msg = msg + "With Best Regards,<br>Auction-it Team<br><br><span style='font:8'>This is an auto generated email. Please do not reply on this.</span></body></html>";

            Notification objNotification = new Notification();

            if (!status)
            {
                status = objNotification.SendEmail(FromEmailId: strFromEmailId, FromDisplayName: strFromDisplayName
                    , ToEmailId: strToEmailId
                    , CCEmailId: strCCEmailId
                    , BCCEmailId: strBCCEmailId
                    , SmtpHost: strSmtpHost
                    , SmtpPort: intSmtpPort
                    , IsSSLEnabled: boolIsSSLEnabled
                    , SmptUserId: strSmptUserId
                    , SmptPassword: strSmptPassword
                    , strSubtect: "**Error while generating Eligible Buyer List For Subscription"
                    , strBody: "Error while generating Eligible Buyer List For Subscription is " + msg
                    , IsSendAttachment: false, path: null);
            }
            else if (ds.Tables.Count == 2 && status == true)
            {
                DataRow SmtpDetails = ds.Tables[ds.Tables.Count - 2].Rows[0];
                DataRow AddressDetail = ds.Tables[ds.Tables.Count - 1].Rows[0];

                status = objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString()
                    , ToEmailId: AddressDetail["ToEmail"].ToString()
                    , CCEmailId: AddressDetail["CCEmail"].ToString()
                    , BCCEmailId: AddressDetail["BCCEmail"].ToString()
                    , SmtpHost: SmtpDetails["Host"].ToString()
                    , SmtpPort: Convert.ToInt32(SmtpDetails["Port"])
                    , IsSSLEnabled: false
                    , SmptUserId: SmtpDetails["EmailUserName"].ToString()
                    , SmptPassword: SmtpDetails["EmailPassword"].ToString()
                    , strSubtect: AddressDetail["Subject"].ToString()
                    , strBody: "Eligible Buyer List For Subscription sent for the day.<br />Thanks & regards,<br />Auction-IT team."
                    , IsSendAttachment: false, path: null);
            }
            else if (ds.Tables.Count > 2 && status == true)
            {
                DataRow SmtpDetails = ds.Tables[ds.Tables.Count - 2].Rows[0];
                DataRow AddressDetail = ds.Tables[ds.Tables.Count - 1].Rows[0];


                status = objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString()
                    , ToEmailId: AddressDetail["ToEmail"].ToString()
                    , CCEmailId: AddressDetail["CCEmail"].ToString()
                    , BCCEmailId: AddressDetail["BCCEmail"].ToString()
                    , SmtpHost: SmtpDetails["Host"].ToString()
                    , SmtpPort: Convert.ToInt32(SmtpDetails["Port"])
                    , IsSSLEnabled: false
                    , SmptUserId: SmtpDetails["EmailUserName"].ToString()
                    , SmptPassword: SmtpDetails["EmailPassword"].ToString()
                    , strSubtect: AddressDetail["Subject"].ToString()
                    , strBody: msg
                    , IsSendAttachment: true, path: filename);
            }

            return status;
        }

        public bool SendSubscriptionSummary()
        {
            string StartDate = DateTime.Now.Date.ToShortDateString();
            bool status = true;

            string strpath = AppDomain.CurrentDomain.BaseDirectory;
            string filename = strpath + "PaymentDetail_" + StartDate.Replace("/", "") + ".xlsx";

            DeletePreviousFiles(strpath, "PaymentDetail_", ".xlsx", StartDate.Replace("/", ""));

            DataSet ds = new DataSet();
            string msg = "";
            NotificationDatalayer objNotificationDatalayer = new NotificationDatalayer();
            status = objNotificationDatalayer.GenerateExcelFileforSubscriptionPaymentDetail(filename, ref ds, ref msg);


            Notification objNotification = new Notification();

            if (!status)
            {
                status = objNotification.SendEmail(FromEmailId: strFromEmailId, FromDisplayName: strFromDisplayName
                    , ToEmailId: strToEmailId
                    , CCEmailId: strCCEmailId
                    , BCCEmailId: strBCCEmailId
                    , SmtpHost: strSmtpHost
                    , SmtpPort: intSmtpPort
                    , IsSSLEnabled: boolIsSSLEnabled
                    , SmptUserId: strSmptUserId
                    , SmptPassword: strSmptPassword
                    , strSubtect: "**Error while generating Subscription Summary"
                    , strBody: "Error while generating Subscription Summary." + msg
                    , IsSendAttachment: false, path: null);
            }
            else if (ds.Tables.Count == 2 && status == true)
            {
                DataRow SmtpDetails = ds.Tables[0].Rows[0];
                DataRow AddressDetail = ds.Tables[1].Rows[0];

                status = objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString()
                    , ToEmailId: AddressDetail["ToEmail"].ToString()
                    , CCEmailId: AddressDetail["CCEmail"].ToString()
                    , BCCEmailId: AddressDetail["BCCEmail"].ToString()
                    , SmtpHost: SmtpDetails["Host"].ToString()
                    , SmtpPort: Convert.ToInt32(SmtpDetails["Port"])
                    , IsSSLEnabled: false
                    , SmptUserId: SmtpDetails["EmailUserName"].ToString()
                    , SmptPassword: SmtpDetails["EmailPassword"].ToString()
                    , strSubtect: AddressDetail["Subject"].ToString()
                    , strBody: "Subscription Summary report already generated for " + StartDate + ".<br />Thanks & regards,<br />Auction-IT team."
                    , IsSendAttachment: false, path: null);
            }
            else if (ds.Tables.Count >= 3 && status == true)
            {
                DataTable dtSummary = ds.Tables[1];
                DataRow SmtpDetails = ds.Tables[ds.Tables.Count - 2].Rows[0];
                DataRow AddressDetail = ds.Tables[ds.Tables.Count - 1].Rows[0];
                
                msg = "<html><body><span style ='font-family:Calibri; font-size:15px;'>Dear All,<br /><br />";
                msg = msg + "Please find attached excel file containing annual subscription payments detail.<br /><br />";
                msg = msg + "Also, below is the summary of subscription for current FY:<br /><br />";

                msg = msg + " <table style ='font-family:Calibri; font-size:15px;' border='1'>";
                msg = msg + " <thead align='center' >";
                foreach (DataColumn dc in dtSummary.Columns)
                {
                    msg = msg + "<th>" + dc.ColumnName + "</th>";
                }
                msg = msg + "</thead>";

                msg = msg + " <tr align='center'>";
                foreach (DataRow dr in dtSummary.Rows)
                {
                    for (int i = 0; i < dtSummary.Columns.Count; i++)
                    {
                        msg = msg + "<td>" + dr[i] + "</td>";
                    }
                }
                msg = msg + " </tr>";
                msg = msg + "</table>";

                msg = msg + " <br /><br />";
                msg = msg + "With Best Regards,<br>Auction-it Team<br><br></span><span style ='font-family:Calibri; font-size:12px;'>This is an auto generated email. Please do not reply on this.</span></body></html>";
                
                status = objNotification.SendEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString()
                    , ToEmailId: AddressDetail["ToEmail"].ToString()
                    , CCEmailId: AddressDetail["CCEmail"].ToString()
                    , BCCEmailId: AddressDetail["BCCEmail"].ToString()
                    , SmtpHost: SmtpDetails["Host"].ToString()
                    , SmtpPort: Convert.ToInt32(SmtpDetails["Port"])
                    , IsSSLEnabled: false
                    , SmptUserId: SmtpDetails["EmailUserName"].ToString()
                    , SmptPassword: SmtpDetails["EmailPassword"].ToString()
                    , strSubtect: AddressDetail["Subject"].ToString()
                    , strBody: msg
                    , IsSendAttachment: true, path: filename);
            }
            return status;
        }

        //Added by Anil on 19-05-2025
        private void SendEmailToAttendMaterialPrefSurvey(DataTable dtAuctionDetials, DataTable dtClientNotification, DataTable dtSetting, DataRow SmtpDetails, NotificationType notificationType, string p)
        {
            string errorMessage = "";
            Notification objNotification = new Notification();
            try
            {
                bool IsEmailSent = false;
                string StrTemplate = "";
                string Subject = "";
                string strTo = "";
                string ccEmail = "";
                string bccEmail = "";
                int i = 0;

                foreach (DataRow row in dtAuctionDetials.Rows)
                {
                    IsEmailSent = false;
                    i = i + 1;

                    Console.WriteLine(i);

                    StringBuilder strMessage = new StringBuilder();
                    NotificationDatalayer objNotificationDatalayer = new NotificationDatalayer();
                    try
                    {
                        StrTemplate = "<span style ='font-family:Calibri; font-size:15px;'>" + row["EmailTemplate"].ToString() + "</span>";
                        Subject = row["EmailSubject"].ToString();
                        strTo = row["EmailId"].ToString();
                        ccEmail = row["CCEmail"].ToString();
                        bccEmail = row["BCCEmail"].ToString();
                        if (row["IsEmailSent"] != null && !Convert.ToBoolean(row["IsEmailSent"]))
                        {
                            IsEmailSent = false;
                            strMessage.Clear();
                            strMessage.Append(StrTemplate);
                            IsEmailSent = objNotification.SendSubscriptionEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString(), ToEmailId: strTo, CCEmailId: ccEmail, BCCEmailId: bccEmail, SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(),
                                                   SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: Subject, strBody: strMessage.ToString(), IsSendAttachment: false, path: null, "NewClientNotification");

                            objNotificationDatalayer.AddUpdateNotificationLog(0, Convert.ToInt32(notificationType), row["UserId"].ToString(), IsEmailSent, false, strTo, "", "", false, "0", "0", strMessage.ToString());
                        }
                    }
                    catch (Exception ex)
                    {
                        errorMessage = ex.ToString();
                        objNotification.SendSubscriptionEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString(), ToEmailId: ErrorEmail, CCEmailId: null, BCCEmailId: null,
                                                 SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(), SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: InfoSubject, strBody: errorMessage, IsSendAttachment: false, path: null, "NewClientNotification");
                        objNotificationDatalayer.AddUpdateNotificationLog(0, Convert.ToInt32(notificationType), row["UserId"].ToString(), IsEmailSent, false, strTo, "", "", true, "0", "0", errorMessage);
                    }
                }
            }
            catch (Exception ex)
            {
                errorMessage = ex.ToString();
                objNotification.SendSubscriptionEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString(), ToEmailId: ErrorEmail, CCEmailId: null, BCCEmailId: null,
                                         SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(), SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: InfoSubject, strBody: errorMessage, IsSendAttachment: false, path: null, "NewClientNotification");
            }
        }

        //Added by Anil on 19-05-2025

        //Added by Anil on 11-08-2025
        private void SendEmailForPaymentServiceInvoiceReminder(DataTable dtAuctionDetials, DataTable dtClientNotification, DataTable dtSetting, DataRow SmtpDetails, NotificationType notificationType, string p)
        {
            string errorMessage = "";
            Notification objNotification = new Notification();
            try
            {
                bool IsEmailSent = false;
                string StrTemplate = "";
                string Subject = "";
                string strTo = "";
                string ccEmail = "";
                string bccEmail = "";
                int i = 0;

                foreach (DataRow row in dtAuctionDetials.Rows)
                {
                    IsEmailSent = false;
                    i = i + 1;

                    Console.WriteLine(i);

                    StringBuilder strMessage = new StringBuilder();
                    NotificationDatalayer objNotificationDatalayer = new NotificationDatalayer();
                    try
                    {
                        StrTemplate = "<span style ='font-family:Calibri; font-size:15px;'>" + row["EmailTemplate"].ToString() + "</span>";
                        Subject = row["EmailSubject"].ToString();
                        strTo = row["EmailId"].ToString();
                        ccEmail = row["CCEmail"].ToString();
                        bccEmail = row["BCCEmail"].ToString();
                        if (row["IsEmailSent"] != null && !Convert.ToBoolean(row["IsEmailSent"]))
                        {
                            IsEmailSent = false;
                            strMessage.Clear();
                            strMessage.Append(StrTemplate);
                            IsEmailSent = objNotification.SendSubscriptionEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString(), ToEmailId: strTo, CCEmailId: ccEmail, BCCEmailId: bccEmail, SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(),
                                                   SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: Subject, strBody: strMessage.ToString(), IsSendAttachment: false, path: null, "");

                            objNotificationDatalayer.AddUpdateNotificationLog(0, Convert.ToInt32(notificationType), row["UserId"].ToString(), IsEmailSent, false, strTo, ccEmail, bccEmail, false, "0", "0", strMessage.ToString());
                        }
                    }
                    catch (Exception ex)
                    {
                        errorMessage = ex.ToString();
                        objNotification.SendSubscriptionEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString(), ToEmailId: ErrorEmail, CCEmailId: null, BCCEmailId: null,
                                                 SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(), SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: InfoSubject, strBody: errorMessage, IsSendAttachment: false, path: null, "");
                        objNotificationDatalayer.AddUpdateNotificationLog(0, Convert.ToInt32(notificationType), row["UserId"].ToString(), IsEmailSent, false, strTo, ccEmail, bccEmail, true, "0", "0", errorMessage);
                    }
                }
            }
            catch (Exception ex)
            {
                errorMessage = ex.ToString();
                objNotification.SendSubscriptionEmail(FromEmailId: SmtpDetails["EmailUserName"].ToString(), FromDisplayName: SmtpDetails["DisplayName"].ToString(), ToEmailId: ErrorEmail, CCEmailId: null, BCCEmailId: null,
                                         SmtpHost: SmtpDetails["Host"].ToString(), SmtpPort: Convert.ToInt32(SmtpDetails["Port"]), IsSSLEnabled: false, SmptUserId: SmtpDetails["EmailUserName"].ToString(), SmptPassword: SmtpDetails["EmailPassword"].ToString(), strSubtect: InfoSubject, strBody: errorMessage, IsSendAttachment: false, path: null, "");
            }
        }

        //End Added by Anil on 11-08-2025
    }
}