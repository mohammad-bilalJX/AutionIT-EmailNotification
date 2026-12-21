using System;
using System.IO;
using System.Collections.Generic;
using System.Data;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Net.Mail;
using System.Net;
using SelectPdf;
using OfficeOpenXml;
using OfficeOpenXml.Style;
using OfficeOpenXml.Drawing.Chart;
using System.Drawing;

using System.Configuration;
using System.Net.Mime;

namespace NotificationLibrary
{
    public class Notification
    {
        /// <summary>
        /// Email sending.
        /// </summary>
        /// <param name="FromEmailId"></param>
        /// <param name="ToEmailId"></param>
        /// <param name="CCEmailId"></param>
        /// <param name="SmtpHost"></param>
        /// <param name="SmtpPort"></param>
        /// <param name="IsSSLEnabled"></param>
        /// <param name="SmptUserId"></param>
        /// <param name="SmptPassword"></param>
        /// <param name="strSubtect"></param>
        /// <param name="strBody"></param>
        /// <returns></returns>
        public bool SendEmail(string FromEmailId, string FromDisplayName, string ToEmailId, string CCEmailId, string BCCEmailId, string SmtpHost, int SmtpPort,
                       bool IsSSLEnabled, string SmptUserId, string SmptPassword, string strSubtect, string strBody, bool IsSendAttachment, string path)
        {
            //ToEmailId = "Vijay.kumar@jindalx.com";
            //CCEmailId = "arun.sharma@jindalx.com";
            //BCCEmailId = "";

            bool IsSent = false;
            try
            {
                // check subject
                if (string.IsNullOrEmpty(strSubtect))
                    strSubtect = "Empty Subject";

                MailMessage NewMail = new MailMessage();
                NewMail.Subject = strSubtect;
                NewMail.IsBodyHtml = true;
                NewMail.Body = strBody;

                if (ToEmailId != null && ToEmailId.Length > 0)
                {
                    string[] MailToAddress = ToEmailId.Split(',');
                    for (int i = 0; i <= MailToAddress.Length - 1; i++)
                    {
                        NewMail.To.Add(new MailAddress(MailToAddress[i].Trim()));
                    }
                }

                if (BCCEmailId != null && BCCEmailId.Length > 0)
                {
                    string[] ToMailBCCEmailId = BCCEmailId.Split(',');
                    for (int i = 0; i <= ToMailBCCEmailId.Length - 1; i++)
                    {
                        NewMail.Bcc.Add(new MailAddress(ToMailBCCEmailId[i].Trim()));
                    }
                }

                // attachment
                if (IsSendAttachment)
                {
                    string fileName = System.IO.Path.GetFileName(path.TrimEnd());
                    Attachment objattachment = new Attachment(path, System.Net.Mime.MediaTypeNames.Application.Octet);
                    objattachment.Name = fileName;
                    NewMail.Attachments.Add(objattachment);
                }
                // for cc 
                if (!string.IsNullOrEmpty(CCEmailId))
                {
                    string[] MailCcAddress = CCEmailId.Split(',');
                    for (int i = 0; i <= MailCcAddress.Length - 1; i++)
                    {
                        NewMail.CC.Add(new MailAddress(MailCcAddress[i].Trim()));
                    }
                }

                if (!string.IsNullOrWhiteSpace(FromDisplayName))
                    NewMail.From = new MailAddress(FromEmailId, FromDisplayName);
                else
                    NewMail.From = new MailAddress(FromEmailId);


                SmtpClient smtp = new SmtpClient();
                if (!string.IsNullOrEmpty(SmtpHost))
                    smtp.Host = SmtpHost;
                if (SmtpPort > 0)
                    smtp.Port = SmtpPort;
                smtp.EnableSsl = IsSSLEnabled;

                if (!string.IsNullOrEmpty(SmptUserId) && !string.IsNullOrEmpty(SmptPassword))
                    smtp.Credentials = new NetworkCredential(SmptUserId, SmptPassword);                

                try
                {

                    smtp.Send(NewMail);                    
                    
                    IsSent = true;
                }
                catch 
                {
                    IsSent = false;
                }
            }
            catch(Exception ex)
            {
                LogWrite(ex.Message);
            }
            return IsSent;
        }
        // Added by Anil on 25-10-2022

        public bool SendSubscriptionEmail(string FromEmailId, string FromDisplayName, string ToEmailId, string CCEmailId, string BCCEmailId, string SmtpHost, int SmtpPort,
                       bool IsSSLEnabled, string SmptUserId, string SmptPassword, string strSubtect, string strBody, bool IsSendAttachment, string path)
        {
            //ToEmailId = "Vijay.kumar@jindalx.com";
            //CCEmailId = "arun.sharma@jindalx.com";
            //BCCEmailId = "";

            bool IsSent = false;
            try
            {
                // check subject
                if (string.IsNullOrEmpty(strSubtect))
                    strSubtect = "Empty Subject";

                MailMessage NewMail = new MailMessage();
                NewMail.Subject = strSubtect;
                NewMail.IsBodyHtml = true;
                NewMail.Body = strBody;

                if (ToEmailId != null && ToEmailId.Length > 0)
                {
                    string[] MailToAddress = ToEmailId.Split(',');
                    for (int i = 0; i <= MailToAddress.Length - 1; i++)
                    {
                        NewMail.To.Add(new MailAddress(MailToAddress[i].Trim()));
                    }
                }

                if (BCCEmailId != null && BCCEmailId.Length > 0)
                {
                    string[] ToMailBCCEmailId = BCCEmailId.Split(',');
                    for (int i = 0; i <= ToMailBCCEmailId.Length - 1; i++)
                    {
                        NewMail.Bcc.Add(new MailAddress(ToMailBCCEmailId[i].Trim()));
                    }
                }

                // attachment
                if (IsSendAttachment)
                {
                    string fileName = System.IO.Path.GetFileName(path.TrimEnd());
                    Attachment objattachment = new Attachment(path, System.Net.Mime.MediaTypeNames.Application.Octet);
                    objattachment.Name = fileName;
                    NewMail.Attachments.Add(objattachment);
                }

                //Embed Image

                bool ContainImageInEmailBody = true;
                if (!ContainImageInEmailBody)
                {
                    NewMail.Body = strBody;
                }
                else
                {
                    NewMail.AlternateViews.Add(Mail_Body(strBody, "Subscription"));
                }

                //

                // for cc 
                if (!string.IsNullOrEmpty(CCEmailId))
                {
                    string[] MailCcAddress = CCEmailId.Split(',');
                    for (int i = 0; i <= MailCcAddress.Length - 1; i++)
                    {
                        NewMail.CC.Add(new MailAddress(MailCcAddress[i].Trim()));
                    }
                }

                if (!string.IsNullOrWhiteSpace(FromDisplayName))
                    NewMail.From = new MailAddress(FromEmailId, FromDisplayName);
                else
                    NewMail.From = new MailAddress(FromEmailId);


                SmtpClient smtp = new SmtpClient();
                if (!string.IsNullOrEmpty(SmtpHost))
                    smtp.Host = SmtpHost;
                if (SmtpPort > 0)
                    smtp.Port = SmtpPort;
                smtp.EnableSsl = IsSSLEnabled;

                if (!string.IsNullOrEmpty(SmptUserId) && !string.IsNullOrEmpty(SmptPassword))
                    smtp.Credentials = new NetworkCredential(SmptUserId, SmptPassword);

                try
                {

                    smtp.Send(NewMail);

                    IsSent = true;
                }
                catch
                {
                    IsSent = false;
                }
            }
            catch (Exception ex)
            {
                LogWrite(ex.Message);
            }
            return IsSent;
        }



        private static AlternateView Mail_Body(string msg, string ImageNameToAddInEmailBody)
        {
            AlternateView AV = AlternateView.CreateAlternateViewFromString(msg, null, MediaTypeNames.Text.Html); ;

            if (ImageNameToAddInEmailBody.ToUpper() == "Subscription".ToUpper())
            {
                string b1path = AppDomain.CurrentDomain.BaseDirectory + @"EmbededImages\Image1.png";
                LinkedResource b1Img = new LinkedResource(b1path, MediaTypeNames.Image.Jpeg);
                b1Img.ContentId = "b1";
                b1Img.TransferEncoding = TransferEncoding.Base64;

                string b2path = AppDomain.CurrentDomain.BaseDirectory + @"EmbededImages\Image2.png";
                LinkedResource b2Img = new LinkedResource(b2path, MediaTypeNames.Image.Jpeg);
                b2Img.ContentId = "b2";
                b2Img.TransferEncoding = TransferEncoding.Base64;


                string str = msg;
                AV = AlternateView.CreateAlternateViewFromString(str, null, MediaTypeNames.Text.Html);
                AV.LinkedResources.Add(b1Img);
                AV.LinkedResources.Add(b2Img);
                //AV.LinkedResources.Add(b3Img);

            }

            if (ImageNameToAddInEmailBody.ToUpper() == "NewClientNotification".ToUpper())
            {
                string b1path = AppDomain.CurrentDomain.BaseDirectory + @"EmbededImages\TataMotors.jpg";
                LinkedResource b1Img = new LinkedResource(b1path, MediaTypeNames.Image.Jpeg);
                b1Img.ContentId = "b1";
                b1Img.TransferEncoding = TransferEncoding.Base64;

                string str = msg;
                AV = AlternateView.CreateAlternateViewFromString(str, null, MediaTypeNames.Text.Html);
                AV.LinkedResources.Add(b1Img);

            }

            return AV;

        }


        // End 
        public static string SendSMS(string APIWithMessage)
        {

          ///  APIWithMessage = "http://bulksms.analytixmantra.com/sendsms/sendsms.php?username=AMDemotrc&password=demo123&type=TEXT&sender=ANLTXM&mobile=+919910357875&message=Your credentials for AuctionIT are-jatinadmin-Password-RB9mN1xS";

            try
            {
                WebRequest req = WebRequest.Create(APIWithMessage);
                WebResponse resp = req.GetResponse();
                var sr = new System.IO.StreamReader(resp.GetResponseStream());
                return sr.ReadToEnd().Trim();   

               //return "SUBMIT_SUCCESS";
                            
            }
            catch (WebException ex)
            {
                var httpWebResponse = ex.Response as HttpWebResponse;
                if (httpWebResponse != null)
                {
                    switch (httpWebResponse.StatusCode)
                    {
                        case HttpStatusCode.NotFound:
                            return "404:URL not found :" + APIWithMessage;
                            break;
                        case HttpStatusCode.BadRequest:
                            return "400:Bad Request";
                            break;

                        default:
                            return httpWebResponse.StatusCode.ToString();
                    }
                }
            }
            return null;
        }
        public void LogWrite(string strMsg)
        {
            try
            {
                //commented and added by anil on 11-12-2024
                //string Logpath =  Convert.ToString(System.Configuration.ConfigurationManager.AppSettings["LogPath"]);
                string Logpath = AppDomain.CurrentDomain.BaseDirectory + @"ErrorLog\";
                //End commented and added by anil on 11-12-2024

                if (Logpath.Trim() != "")
                {
                    string strFilePath = "", strErrFilePath = "";
                    if (!Directory.Exists(Logpath))
                    {
                        Directory.CreateDirectory(Logpath);
                    }
                    if (!Directory.Exists(Logpath + "ErrorLog\\"))
                    {
                        Directory.CreateDirectory(Logpath + "ErrorLog\\");
                    }
                    strFilePath = Logpath.Trim() + "EmailSenderLog_" + DateTime.Now.ToString("ddMyyy") + ".log";
                    strErrFilePath = Logpath.Trim() + "ErrorLog\\EmailSenderErrorLog_" + DateTime.Now.ToString() + ".log";

                    StreamWriter Fs = new StreamWriter(strFilePath, true);
                    Fs.WriteLine(DateTime.Now + "\t" + strMsg);
                    Fs.Close();
                    Fs.Dispose();

                    if (strMsg.Contains("Exception"))
                    {
                        Fs = new StreamWriter(strErrFilePath, true);
                        Fs.WriteLine(DateTime.Now + "\t" + "---------------------------------------------------------------------------------------------------");
                        Fs.WriteLine(DateTime.Now + "\t" + strMsg);
                        Fs.Close();
                        Fs.Dispose();
                    }
                }
            }
            catch (Exception ex)
            { 
                throw ex; 
            }
        }

        public static void GenerateCatalogFile(byte[] pdf, string path, string fileName)
        {   
            string st = path;
            System.IO.File.WriteAllBytes(path + fileName, pdf);    
        }

        public static void GeneratePDF(string htmlString, string path, int auctionId, int BidderId, string WhatsAppMobileNumber)
        {

            
            string baseUrl = "";

            string pdf_page_size = "A4";
            PdfPageSize pageSize = (PdfPageSize)Enum.Parse(typeof(PdfPageSize),
                pdf_page_size, true);

            string pdf_orientation = "Portrait";
            PdfPageOrientation pdfOrientation =
                (PdfPageOrientation)Enum.Parse(typeof(PdfPageOrientation),
                pdf_orientation, true);

            int webPageWidth = 1024;
            try
            {
                webPageWidth = 1024;
            }
            catch { }

            int webPageHeight = 0;


            // instantiate a html to pdf converter object
            HtmlToPdf converter = new HtmlToPdf();

            // set converter options
            converter.Options.PdfPageSize = pageSize;
            converter.Options.PdfPageOrientation = pdfOrientation;
            converter.Options.MarginTop = 30;
            converter.Options.MarginBottom = 30;
            converter.Options.MarginRight = 30;
            converter.Options.MarginLeft = 30;

            converter.Options.WebPageWidth = webPageWidth;
            converter.Options.WebPageHeight = webPageHeight;


            // create a new pdf document converting an url
            PdfDocument doc = converter.ConvertHtmlString(htmlString, baseUrl);

            // save pdf document
            byte[] pdf = doc.Save();

            // close pdf document
            doc.Close();
            string fullpatah = path + "Lot_Confirmation_Letter.pdf";

            System.IO.File.WriteAllBytes(fullpatah, pdf);


            //Added and commented by Anil on 18-04-2023


            string tempFileName = Guid.NewGuid().ToString().Replace("-", "").Substring(0, 8) + ".pdf";
            string LetterPath = ConfigurationManager.AppSettings["LetterPath"].ToString();
            string LetterDirectory = LetterPath + '\\' + auctionId.ToString();

            if (!Directory.Exists(LetterDirectory))
            {
                Directory.CreateDirectory(LetterDirectory);
            }

            string DestinationPath = LetterPath + '\\' + auctionId.ToString() + '\\' + tempFileName;
            System.IO.File.WriteAllBytes(DestinationPath, pdf);

            NotificationDatalayer dlare = new NotificationDatalayer();
            dlare.UpdateLotConfirmationLogForWhatsApp(auctionId, BidderId, tempFileName, WhatsAppMobileNumber);


            //Notification objNoti= new Notification();
            //objNoti.UploadLotconfirmationOnFTP(auctionId, BidderId, fullpatah, WhatsAppMobileNumber);

            //End Added and commented by Anil on 18-04-2023

        }


        public string UploadLotconfirmationOnFTP(int auctionId, int BidderId, string fileName, string WhatsAppMobileNumber)
        {
            string tempFileName = "";
            string Host = ConfigurationManager.AppSettings["sFtpHost"] != null ? ConfigurationManager.AppSettings["sFtpHost"].ToString() : "";
            string UserName = ConfigurationManager.AppSettings["sFtpUserName"] != null ? ConfigurationManager.AppSettings["sFtpUserName"].ToString() : "";
            string Password = ConfigurationManager.AppSettings["sFtpPassword"] != null ? ConfigurationManager.AppSettings["sFtpPassword"].ToString() : "";
            int Port = ConfigurationManager.AppSettings["sFtpPort"] != null ? Convert.ToInt32(ConfigurationManager.AppSettings["sFtpPort"]) : 22;
            string catPath = ConfigurationManager.AppSettings["CatPath"].ToString();

            //**   Directoty Check if exist then tis give error else create new direcory
            string HostAndDirecotry = "ftp://" + Host + "/" + auctionId.ToString();
            try
            {
                FtpWebRequest request = (FtpWebRequest)WebRequest.Create(HostAndDirecotry);
                request.Credentials = new NetworkCredential(UserName, Password);
                request.UsePassive = true;
                request.UseBinary = true;
                request.KeepAlive = false;
                request.Method = WebRequestMethods.Ftp.MakeDirectory;
                using (var resp = (FtpWebResponse)request.GetResponse())
                {
                    Console.WriteLine(resp.StatusCode);
                }
            }
            catch (WebException ex)
            {
                string sterErr= ex.ToString();
            }

            //******** Upload File with new Name
            tempFileName = Guid.NewGuid().ToString().Replace("-", "").Substring(0, 8) + ".pdf";
            using (var client = new WebClient())
            {
                client.Credentials = new NetworkCredential(UserName, Password);
                client.UploadFile(HostAndDirecotry + "/" + tempFileName, WebRequestMethods.Ftp.UploadFile, fileName);
            }
            
            // Update in log table 
            NotificationDatalayer dlare= new NotificationDatalayer();
            dlare.UpdateLotConfirmationLogForWhatsApp(auctionId, BidderId, tempFileName, WhatsAppMobileNumber);

            return "";
        }

        // Added by Anil on 25-10-2022

        public bool SendSubscriptionEmail(string FromEmailId, string FromDisplayName, string ToEmailId, string CCEmailId, string BCCEmailId, string SmtpHost, int SmtpPort,
                       bool IsSSLEnabled, string SmptUserId, string SmptPassword, string strSubtect, string strBody, bool IsSendAttachment, string path, string NotificationType)
        {
            //ToEmailId = "Vijay.kumar@jindalx.com";
            //CCEmailId = "arun.sharma@jindalx.com";
            //BCCEmailId = "";

            bool IsSent = false;
            try
            {
                // check subject
                if (string.IsNullOrEmpty(strSubtect))
                    strSubtect = "Empty Subject";

                MailMessage NewMail = new MailMessage();
                NewMail.Subject = strSubtect;
                NewMail.IsBodyHtml = true;
                NewMail.Body = strBody;

                if (ToEmailId != null && ToEmailId.Length > 0)
                {
                    string[] MailToAddress = ToEmailId.Split(',');
                    for (int i = 0; i <= MailToAddress.Length - 1; i++)
                    {
                        NewMail.To.Add(new MailAddress(MailToAddress[i].Trim()));
                    }
                }

                if (BCCEmailId != null && BCCEmailId.Length > 0)
                {
                    string[] ToMailBCCEmailId = BCCEmailId.Split(',');
                    for (int i = 0; i <= ToMailBCCEmailId.Length - 1; i++)
                    {
                        NewMail.Bcc.Add(new MailAddress(ToMailBCCEmailId[i].Trim()));
                    }
                }

                // attachment
                if (IsSendAttachment)
                {
                    string fileName = System.IO.Path.GetFileName(path.TrimEnd());
                    Attachment objattachment = new Attachment(path, System.Net.Mime.MediaTypeNames.Application.Octet);
                    objattachment.Name = fileName;
                    NewMail.Attachments.Add(objattachment);
                }

                //Embed Image

                bool ContainImageInEmailBody = true;
                if (!ContainImageInEmailBody)
                {
                    NewMail.Body = strBody;
                }
                else
                {
                    NewMail.AlternateViews.Add(Mail_Body(strBody, NotificationType));
                }

                //

                // for cc 
                if (!string.IsNullOrEmpty(CCEmailId))
                {
                    string[] MailCcAddress = CCEmailId.Split(',');
                    for (int i = 0; i <= MailCcAddress.Length - 1; i++)
                    {
                        NewMail.CC.Add(new MailAddress(MailCcAddress[i].Trim()));
                    }
                }

                if (!string.IsNullOrWhiteSpace(FromDisplayName))
                    NewMail.From = new MailAddress(FromEmailId, FromDisplayName);
                else
                    NewMail.From = new MailAddress(FromEmailId);


                SmtpClient smtp = new SmtpClient();
                if (!string.IsNullOrEmpty(SmtpHost))
                    smtp.Host = SmtpHost;
                if (SmtpPort > 0)
                    smtp.Port = SmtpPort;
                smtp.EnableSsl = IsSSLEnabled;

                if (!string.IsNullOrEmpty(SmptUserId) && !string.IsNullOrEmpty(SmptPassword))
                    smtp.Credentials = new NetworkCredential(SmptUserId, SmptPassword);

                try
                {

                    smtp.Send(NewMail);

                    IsSent = true;
                }
                catch
                {
                    IsSent = false;
                }
            }
            catch (Exception ex)
            {
                LogWrite(ex.Message);
            }
            return IsSent;
        }

        // End
        public static void GenarateExcelFileOfClientWiseBuyersReport(DataTable tbl, string path, string FileName)
        {
            path = path + FileName;
            if (File.Exists(path)) File.Delete(path);
            FileInfo newFile = new FileInfo(path);

            using (ExcelPackage pck = new ExcelPackage(newFile))
            {
                DataView dvClient = new DataView(tbl);
                string[] columnNames = { "Client Name" };
                DataTable DistinctClient = dvClient.ToTable(true, columnNames);

              

                foreach (DataRow ro in DistinctClient.Rows)
                {
                    ExcelWorksheet ws = pck.Workbook.Worksheets.Add(ro["Client Name"].ToString());


                    DataView dvClientWiseDataList = new DataView(tbl, "[Client Name] = '" + ro["Client Name"].ToString() + "'", "[Buyers Names]", DataViewRowState.CurrentRows);

                    DataTable dtClientWiseDataList = dvClientWiseDataList.ToTable();

                    //Load the datatable into the sheet, starting from cell A1. Print the column names on row 1
                    ws.Cells["A1"].LoadFromDataTable(dtClientWiseDataList, true);
                    //Format the header for column 1-3

                    using (ExcelRange rng = ws.Cells[1, 1, 1, dtClientWiseDataList.Columns.Count])
                    {
                        rng.Style.Font.Bold = true;
                        rng.Style.Fill.PatternType = ExcelFillStyle.Solid;                      //Set Pattern for the background to Solid
                        rng.Style.Fill.BackgroundColor.SetColor(Color.FromArgb(79, 129, 189));  //Set color to dark blue
                        rng.Style.Font.Color.SetColor(Color.White);

                    }
                    using (ExcelRange rng = ws.Cells[1, 1, dtClientWiseDataList.Rows.Count + 1, dtClientWiseDataList.Columns.Count])
                    {
                        rng.AutoFitColumns();
                        rng.Style.Border.Bottom.Style = ExcelBorderStyle.Thin;
                        rng.Style.Border.Top.Style = ExcelBorderStyle.Thin;
                        rng.Style.Border.Left.Style = ExcelBorderStyle.Thin;
                        rng.Style.Border.Right.Style = ExcelBorderStyle.Thin;
                    }
                }
                pck.Save();

            }
        }
    }

    public class ErrorLogRepository
    {
        public void SaveErrorLog(ErrorLog objErrorLog)
        {
            //using (IDbConnection connection = new cDbConnection().GetConnection)
            //{
            //    try
            //    {
            //        DynamicParameters obj = new DynamicParameters();
            //        obj.Add("@ModuleName", objErrorLog.ErrorModule);
            //        obj.Add("@ActionName", objErrorLog.ErrorActionName);
            //        obj.Add("@LogDetails", objErrorLog.ErrorMessageDetails);
            //        obj.Add("@IPAddress", "");
            //        obj.Add("@CreateBy", objErrorLog.UserId);
            //        connection.Open();
            //        connection.Execute("usp_ErrorLog", obj, commandType: CommandType.StoredProcedure);
            //    }
            //    finally
            //    {
            //    }
            //}
        }
    }

    public class ErrorLog
    {
        public string ErrorLogid { get; set; }
        public string ErrorModule { get; set; }
        public string ErrorActionName { get; set; }
        public string ErrorMessageDetails { get; set; }
        public string ErrorLogDateTime { get; set; }
        public int UserId { get; set; }
    }




}
