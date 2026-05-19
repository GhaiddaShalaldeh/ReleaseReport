using System;
using System.Collections.Generic;
using System.Data;
using System.Data.OracleClient;
using System.IO;
using System.Net.Mail;
using System.Text;

namespace ReleaseDailyReports
{
    internal class Program
    {
        private static OracleConnection oracleConnection;
        static List<RELEASEREPORTNAMES> reportsubjects = new List<RELEASEREPORTNAMES>();
        static List<releasereportselects> reportselects = new List<releasereportselects>();
        static List<RELEASEREPORTEMAILS> reportemails = new List<RELEASEREPORTEMAILS>();
        private static List<Attachment> attachList = new List<Attachment>();
        private static List<String> toAddress = new List<String>();
        private static String fromEmail = "release@aibnk.com";
        private static String hostEmail = "192.168.200.151";
        static void Main(string[] args)
        {
            DateTime d = DateTime.Now;
            string constring = "";
            var checkday = d.ToString("tt");
            try
            {
                constring = ReadFile("dbcon");
            }
            catch
            {
                CreatetextFile("Failed to find connection file ");
            }
            //string constring = Decript("Gdwd#Vrxufh@xql{>Xvhu#LG@ghyhorshu>sdvvzrug@ghy456789");
            Boolean checkConn = true;
            try
            {
                oracleConnection = getOracleConnection(constring);
            }
            catch
            {
                checkConn = false;
            }
            if (checkConn == false)
            {
                CreatetextFile("Failed to connect to database");
                Environment.Exit(0);

            }
            Boolean checkEmailSub = readEmailSubjects();
            if (checkEmailSub == false)
            {
                InsertLogs("99", "Reading Error", "Failed to read Email Subjects");
                Environment.Exit(0);

            }
            foreach (var sub in reportsubjects)
            {
                Boolean readSelect = readSelects(checkday, sub.reportnumber);
                if (readSelect == false)
                {
                    InsertLogs(sub.reportnumber, sub.reportname, "Failed to read Files Selects");
                    Environment.Exit(0);

                }
                foreach (var sel in reportselects)
                {

                    if (File.Exists(sel.filename + ".xls"))
                    {
                        File.Delete(sel.filename + ".xls");
                    }

                }
                Boolean readEmail = readEmails(sub.reportnumber);
                if (readEmail == false)
                {
                    InsertLogs(sub.reportnumber, sub.reportname, "Failed to read Emails");
                    Environment.Exit(0);

                }
                foreach (var sel in reportselects)
                {
                    Boolean createfile = CreateCSVFile(sel.sqlstatment, sel.filename);
                    if (createfile == false)
                    {
                        InsertLogs(sub.reportnumber, sel.filename, "Failed to Create File");
                        Environment.Exit(0);

                    }
                    attachList.Add(new Attachment(sel.filename + ".xls"));

                }
                Boolean sendemail = sendEmail(sub.reportname);
                if (sendemail == false)
                {
                    InsertLogs(sub.reportnumber, sub.reportname, "Failed to Send Email");
                    Environment.Exit(0);

                }
                reportselects.Clear();
                reportemails.Clear();
                attachList.Clear();
                toAddress.Clear();
            }

            oracleConnection.Close();

        }

        public static void InsertLogs(string reportnumber, string reportname, string logmessage)
        {
            string insertyest = @"INSERT INTO DEVELOPER.RELEASEREPORTLOGS (REPORTNUMBER, REPORTNAME, LOGDATE, LOGMESSAGE) VALUES  ('" + reportnumber + "', '" + reportname + "',sysdate , '" + logmessage + "')";
            using (var command = oracleConnection.CreateCommand())
            {

                command.CommandText = insertyest;
                command.ExecuteNonQuery();

            }

        }
        private static Boolean readEmails(string reportNumber)
        {

            string select = @"SELECT email,reports FROM RELEASEREPORTEMAILS where status = 'A'";

            using (var command = oracleConnection.CreateCommand())
            {
                command.CommandText = select;

                try
                {
                    using (var reader = command.ExecuteReader())
                    {
                        while (reader.Read())
                        {
                            try
                            {
                                RELEASEREPORTEMAILS report = new RELEASEREPORTEMAILS();
                                report.email = reader.GetValue(0).ToString();
                                report.reports = reader.GetValue(1).ToString();
                                string[] reportId = report.reports.Split(',');
                                for (int i = 0; i < reportId.Length; i++)
                                {
                                    if (reportId[i].Equals(reportNumber))
                                    {
                                        reportemails.Add(report);
                                        toAddress.Add(report.email);
                                    }
                                }
                            }
                            catch (Exception e) { return false; }

                        }

                    }
                }
                catch (Exception ex)
                {
                    return false;
                }
                return true;


            }
        }
        private static Boolean readSelects(string checkday, string reportNumber)
        {

            string select = @"SELECT sqlstatment,filename FROM releasereportselects where status ='A' and reporttime = '" + checkday + "' and reportnumber ='" + reportNumber + "'";

            using (var command = oracleConnection.CreateCommand())
            {
                command.CommandText = select;

                try
                {
                    using (var reader = command.ExecuteReader())
                    {
                        while (reader.Read())
                        {
                            try
                            {
                                releasereportselects report = new releasereportselects();
                                report.sqlstatment = reader.GetValue(0).ToString();
                                report.filename = reader.GetValue(1).ToString();
                                reportselects.Add(report);
                            }
                            catch (Exception e) { return false; }

                        }

                    }
                }
                catch (Exception ex)
                {
                    return false;
                }
                return true;


            }
        }
        private static Boolean readEmailSubjects()
        {

            string select = @"SELECT reportnumber,reportname FROM RELEASEREPORTNAMES where status = 'A'";

            using (var command = oracleConnection.CreateCommand())
            {
                command.CommandText = select;

                try
                {
                    using (var reader = command.ExecuteReader())
                    {
                        while (reader.Read())
                        {
                            try
                            {
                                RELEASEREPORTNAMES report = new RELEASEREPORTNAMES();
                                report.reportnumber = reader.GetValue(0).ToString();
                                report.reportname = reader.GetValue(1).ToString();
                                if (report.reportname.Equals("ATM Failed Transactions Of"))
                                    report.reportname = "ATM Failed Transactions Of (" + DateTime.Today.AddDays(-1).ToString("dd-MM-yyyy") + " )";
                                reportsubjects.Add(report);
                            }
                            catch (Exception e)
                            {
                                return false;
                            }

                        }

                    }
                }
                catch (Exception ex)
                {
                    return false;
                }
                return true;

            }
        }
        public static void CreatetextFile(string script)
        {

            // Create the CSV file to which grid data will be exported.
            StreamWriter sw = new StreamWriter("log.txt", false, Encoding.Unicode);
            sw.Write(script);

            sw.Write(sw.NewLine);
            // Now write all the rows.
            sw.Close();

        }
        public static Boolean CreateCSVFile(string script, string strFilePath)
        {
            try
            {
                strFilePath += ".xls";
                DataTable dt = new DataTable();
                OracleDataAdapter dap = new OracleDataAdapter(script, oracleConnection);
                dap.Fill(dt);

                #region Export Grid to CSV
                // Create the CSV file to which grid data will be exported.
                StreamWriter sw = new StreamWriter(strFilePath, false, Encoding.Unicode);

                // First we will write the headers.

                int iColCount = dt.Columns.Count;

                for (int i = 0; i < iColCount; i++)
                {
                    sw.Write(dt.Columns[i]);
                    if (i < iColCount - 1)
                    {
                        sw.Write("\t");
                    }
                }
                sw.Write(sw.NewLine);
                // Now write all the rows.
                foreach (DataRow dr in dt.Rows)
                {
                    for (int i = 0; i < iColCount; i++)
                    {
                        if (!Convert.IsDBNull(dr[i]))
                        {
                            string data = dr[i].ToString();
                            sw.Write(dr[i].ToString());
                        }
                        if (i < iColCount - 1)
                        {
                            sw.Write("\t");
                        }
                    }
                    sw.Write(sw.NewLine);
                }
                sw.Close();
            }
            catch
            {
                return false;
            }
            #endregion
            return true;
        }
        private static Boolean sendEmail(string subject)
        {
            System.Net.Mail.MailMessage message = new System.Net.Mail.MailMessage();
            System.Net.Mail.SmtpClient smtp = new System.Net.Mail.SmtpClient(hostEmail);

            //fill to address

            for (int i = 0; i < toAddress.Count; i++)
            {
                string mail = toAddress[i];
                message.To.Add(mail);
            }

            // fill other data 
            message.Subject = subject;
            message.From = new System.Net.Mail.MailAddress(fromEmail);
            message.Body = "";
            message.Body += "\r\nBest Regards";



            try
            {
                for (int i = 0; i < attachList.Count; i++)
                {
                    message.Attachments.Add(attachList[i]);
                }
            }
            catch (Exception e)
            {
                return false;
            }

            if (attachList.Count == 0)
            {

            }
            else
            {
                try
                {
                    smtp.Send(message);
                }
                catch
                {
                    return false;
                }
            }
            return true;

        }
        private static OracleConnection getOracleConnection(string DB)
        {

            OracleConnection con = new OracleConnection();
            con.ConnectionString = DB;

            con.Open();
            return con;
        }
        public static string ReadFile(string DB)
        {
            try
            {
                DB = DB + ".enc";
                string[] allLines = File.ReadAllLines(DB);
                string Result = Decript(allLines[0].ToString());
                return Result;
            }
            catch
            {
                return "";
            }
        }
        public static string Decript(string Source)
        {
            string STR = string.Empty;
            char[] arr = Source.ToCharArray();
            int len = arr.Length;
            for (int i = 0; i < len; i++)
            {
                int x = char.ConvertToUtf32(arr[i].ToString(), 0);
                x = (x - 3);
                string str = char.ConvertFromUtf32(x).ToString();
                STR += str;
            }
            return STR;
        }
    }
}
