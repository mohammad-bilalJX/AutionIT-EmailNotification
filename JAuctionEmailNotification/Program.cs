using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using NotificationLibrary;
namespace JAuctionEmailNotification
{
    public class Program
    {
        static void Main(string[] args)
        {

            NotificationBusinessLayers objNotification1 = new NotificationBusinessLayers();

            // //////////////////////////////////////////////////////////////////////////////////////
            // \\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\
            // ---------------------------------------------------------------------------------------
            // Following functions are used to send email and SMS for upcoming auction to all buyers -- ARUN SHARMA

            //objNotification1.SendNotification(NotificationType.NorificationUpcomingAuctionSMSToRegister);
            //bjNotification1.SendNotification(NotificationType.NorificationUpcomingAuctionSMSToUnRegister);
            //objNotification1.SendNotification(NotificationType.NorificationUpcomingAuctionEmail);            
            //Environment.Exit(0);
            // ---------------------------------------------------------------------------------------
            // //////////////////////////////////////////////////////////////////////////////////////
            // \\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\
            // ---------------------------------------------------------------------------------------
            // ---------------------------------------------------------------------------------------
            // ---------------------------------------------------------------------------------------


            // //////////////////////////////////////////////////////////////////////////////////////
            // \\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\
            // ---------------------------------------------------------------------------------------
            // Following functions are used to send email and SMS for subscription -- ARUN SHARMA

            //objNotification1.SendNotification(NotificationType.NotificationSubscriptionEmail);
            //objNotification1.SendNotification(NotificationType.NotificationSubscriptionSMS);
            //Environment.Exit(0);
            // ---------------------------------------------------------------------------------------
            // //////////////////////////////////////////////////////////////////////////////////////
            // \\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\
            // ---------------------------------------------------------------------------------------
            // ---------------------------------------------------------------------------------------
            // ---------------------------------------------------------------------------------------

            //objNotification1.SendNotification(NotificationType.HOTLead);
            //objNotification1.SendNotification(NotificationType.HOTLeadReconnect);

            //anil

            if (!objNotification1.SendReports())
            {
                Console.WriteLine("Scheduled Reports Failed");
            }

            //////var path = System.Reflection.Assembly.GetEntryAssembly().Location;
            //////var d = System.IO.Path.GetFileNameWithoutExtension(System.Reflection.Assembly.GetEntryAssembly().Location);
            //////var dd = System.Diagnostics.Process.GetProcessesByName(System.IO.Path.GetFileNameWithoutExtension(System.Reflection.Assembly.GetEntryAssembly().Location)).Count();
            //////Console.WriteLine(d.ToString() + " count : " + dd.ToString() + " Path : " + path);
            //////var temp = Console.Read();  

            if (System.Diagnostics.Process.GetProcessesByName(System.IO.Path.GetFileNameWithoutExtension(System.Reflection.Assembly.GetEntryAssembly().Location)).Count() <= 1)
            {
                NotificationBusinessLayers objNotification = new NotificationBusinessLayers();
                foreach (NotificationType objEnumNotification in Enum.GetValues(typeof(NotificationType)))
                {
                    objNotification.SendNotification(objEnumNotification);

                }
            }
            Environment.Exit(0);
        }
    }
}
