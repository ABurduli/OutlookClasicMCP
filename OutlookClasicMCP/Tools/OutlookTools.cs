using ModelContextProtocol.Server;
using System;
using System.Collections.Generic;
using System.Text;
using System.Text.Json;
using Microsoft.Office.Interop.Outlook;
using System.ComponentModel;


internal class OutlookTools
{
    private class Appointment
    {
        public string Account { get; set; }
        public string Subject { get; set; }
        public string Location { get; set; }
        public string Start { get; set; }
        public string End { get; set; }
        public string Body { get; set; }
    }
    private class EmailMessage
    {
        public string Account { get; set; }
        public string Subject { get; set; }
        public string Sender { get; set; }
        public string SenderEmail { get; set; }
        public string Received { get; set; }
        public string Body { get; set; }
        public bool Unread { get; set; }
    }

    [McpServerTool]
    [Description("Gets recent emails in JSON format. Use when the user asks about recent emails.")]
    public static string GetRecentEmailsJson(
        [Description("Number of days to look back for emails. Default is 2.")]
        int days = 2)
    {
        var messages = GetRecentEmails(days);
        return JsonSerializer.Serialize(messages);
    }

    [McpServerTool]
    [Description("Gets appointments and calendar items in JSON format. Use when the user asks about appointments and calendar events.")]
    public static string GetRecentAppointmentsJson(
        [Description("Number of days to look back for appointments. Default is 30.")]
        int daysBack = 30,
        [Description("Number of days to look forward for appointments. Default is 30.")]
        int daysForward = 30)
    {
        var appointments = GetOutlookCalendarItems(daysBack, daysForward);
        return JsonSerializer.Serialize(appointments);
    }

    [McpServerTool]
    [Description("Sends an email from the specified account.")]
    public static string SendEmailFromAccount(
        [Description("The display name of the Outlook account to send the email from. If not specified, ask the user. Inform the user if the account is not found.")]
        string accountName,
        [Description("The recipient's email address.")]
        string to,
        [Description("The subject of the email.")]
        string subject,
        [Description("The body content of the email.")]
        string body)
    {
        return SendEmail(accountName, to, subject, body);
    }

    [McpServerTool]
    [Description("Adds a calendar event to the specified account.")]
    public static string AddCalendarEventToAccount(
        [Description("The display name of the Outlook account to add the event to. If not specified, ask the user. Inform the user if the account is not found.")]
        string accountName,
        [Description("The subject of the calendar event.")]
        string subject,
        [Description("The location of the calendar event.")]
        string location,
        [Description("The start date and time of the event in 'yyyy-MM-dd HH:mm' format.")]
        DateTime start,
        [Description("The end date and time of the event in 'yyyy-MM-dd HH:mm' format.")]
        DateTime end,
        [Description("The body content of the calendar event.")]
        string body)
    {
        return AddCalendarevent(accountName, subject, location, start, end, body);
    }

    private static List<Appointment> GetOutlookCalendarItems(int daysBack = 30, int daysForward = 30, bool debug = false)
    {
        var outlookApp = new Application();
        var outlookNamespace = outlookApp.GetNamespace("MAPI");

        DateTime since = DateTime.UtcNow.AddDays(daysForward);
        string sinceStr = since.ToLocalTime().ToString("MM/dd/yyyy hh:mm tt");
        string startDateStr = DateTime.UtcNow.AddDays(-daysBack).ToLocalTime().ToString("MM/dd/yyyy 00:00 AM");
        string filter = $"[Start] >= '{startDateStr}' AND [End] <= '{sinceStr}'";


        var appointments = new List<Appointment>();
        // Loop through all calendar folders in the default store
        foreach (Store store in outlookNamespace.Stores)
        {
            try
            {
                MAPIFolder calendarRoot = store.GetDefaultFolder(OlDefaultFolders.olFolderCalendar);

                // Some stores may have multiple calendars
                foreach (MAPIFolder calendarFolder in calendarRoot.Folders)
                {
                    if (debug) Console.WriteLine($"Calendar Name: {calendarFolder.Name}");

                    // Get items sorted by start date
                    Items calendarItems = calendarFolder.Items;
                    calendarItems.Sort("[Start]");
                    calendarItems.IncludeRecurrences = true;

                    Items filteredItem;
                    try
                    {
                        filteredItem = calendarItems.Restrict(filter);
                    }
                    catch
                    {
                        filteredItem = calendarItems;
                    }

                    foreach (AppointmentItem item in filteredItem)
                    {
                        try
                        {
                            if (debug) Console.WriteLine($"   - {item.Subject} | {item.Start:g} → {item.End:g}");

                            appointments.Add(new Appointment
                            {
                                Account = calendarFolder.Name,//store.DisplayName,
                                Subject = item.Subject,
                                Location = item.Location,
                                Start = item.Start.ToString(),
                                End = item.End.ToString(),
                                Body = item.Body
                            });

                        }
                        catch
                        {
                            // Skip non-appointment items
                        }
                    }
                }

                // Also include the main default calendar itself
                if (debug) Console.WriteLine($"📅 Calendar Name: {calendarRoot.Name}");
                Items mainItems = calendarRoot.Items;
                mainItems.Sort("[Start]");
                mainItems.IncludeRecurrences = true;

                Items filtered;
                try
                {
                    filtered = mainItems.Restrict(filter);
                }
                catch
                {
                    filtered = mainItems;
                }

                foreach (AppointmentItem item in filtered)
                {
                    try
                    {
                        if (debug) Console.WriteLine($"   - {item.Subject} | {item.Start:g} → {item.End:g}");

                        appointments.Add(new Appointment
                        {
                            Account = calendarRoot.Name,//store.DisplayName,
                            Subject = item.Subject,
                            Location = item.Location,
                            Start = item.Start.ToString(),
                            End = item.End.ToString(),
                            Body = item.Body
                        });
                    }
                    catch
                    {
                        // Skip non-appointment items
                    }
                }
            }
            catch (System.Exception ex)
            {
                if (debug) WriteError($"ERROR Read calendar for store: {store.DisplayName}");
                if (debug) WriteError(ex.ToString());
                continue;
            }
        }
        return appointments;
    }
    private static List<EmailMessage> GetRecentEmails(int days = 2, bool debug = false)
    {
        var outlook = new Application();
        var ns = outlook.GetNamespace("MAPI");

        DateTime since = DateTime.UtcNow.AddDays(-days);
        string sinceStr = since.ToLocalTime().ToString("MM/dd/yyyy hh:mm tt");
        string filter = $"[ReceivedTime] >= '{sinceStr}'";

        var messages = new List<EmailMessage>();

        foreach (Account account in ns.Accounts)
        {
            string accountName = account.DisplayName;
            try
            {

                MAPIFolder inbox = ns.Folders[accountName].Folders["Inbox"];
                Items items = inbox.Items;
                items.Sort("[ReceivedTime]", true);

                Items filtered;
                try
                {
                    filtered = items.Restrict(filter);
                }
                catch
                {
                    filtered = items;
                }
                //Console.WriteLine($"Read account: {accountName}. Messages found: {filtered.Count}");
                foreach (object item in filtered)
                {
                    if (item is MailItem mail)
                    {
                        DateTime received = mail.ReceivedTime.ToUniversalTime();
                        if (received < since)
                            continue;

                        messages.Add(new EmailMessage
                        {
                            Account = accountName,
                            Subject = mail.Subject,
                            Sender = mail.SenderName,
                            SenderEmail = mail.SenderEmailAddress,
                            Received = mail.ReceivedTime.ToString(),
                            Body = mail.Body,
                            Unread = mail.UnRead
                        });
                    }
                }
            }
            catch (System.Exception ex)
            {
                if (debug) WriteError($"ERROR Read account: {accountName}");
                if (debug) WriteError(ex.ToString());
                continue;
            }
        }

        return messages;
    }

    private static string SendEmail(string accountName, string to, string subject, string body, bool debug = false)
    {
        try
        {
            var outlook = new Application();
            var ns = outlook.GetNamespace("MAPI");
            MAPIFolder inbox = ns.Folders[accountName].Folders["Inbox"];
            MailItem mail = (MailItem)outlook.CreateItem(OlItemType.olMailItem);
            mail.To = to;
            mail.Subject = subject;
            mail.Body = body;
            mail.Send();
            return $"Email sent successfully from {accountName} to {to}.";
        }
        catch (System.Exception ex)
        {
            if (debug) WriteError($"ERROR sending email from account: {accountName}");
            if (debug) WriteError(ex.ToString());
            return $"Failed to send email from {accountName} to {to}.";
        }
    }

    private static string AddCalendarevent(string accountName, string subject, string location, DateTime start, DateTime end, string body, bool debug = false)
    {
        try
        {
            var outlook = new Application();
            var ns = outlook.GetNamespace("MAPI");
            MAPIFolder calendarFolder = ns.Folders[accountName].Folders["Calendar"];
            AppointmentItem appointment = (AppointmentItem)outlook.CreateItem(OlItemType.olAppointmentItem);
            appointment.Subject = subject;
            appointment.Location = location;
            appointment.Start = start;
            appointment.End = end;
            appointment.Body = body;
            appointment.Save();
            return $"Calendar event '{subject}' added successfully to {accountName}.";
        }
        catch (System.Exception ex)
        {
            if (debug) WriteError($"ERROR adding calendar event to account: {accountName}");
            if (debug) WriteError(ex.ToString());
            return $"Failed to add calendar event '{subject}' to {accountName}.";
        }
    }


    /// <summary>
    /// Writes an error message in red to the console.
    /// </summary>
    private static void WriteError(string message)
    {
        var originalColor = Console.ForegroundColor; // Save current color
        Console.ForegroundColor = ConsoleColor.Red;  // Set error color
        Console.Error.WriteLine(message);            // Write to error stream
        Console.ForegroundColor = originalColor;     // Restore original color
    }

    /// <summary>
    /// Writes a warning message in yellow to the console.
    /// </summary>
    private static void WriteWarning(string message)
    {
        var originalColor = Console.ForegroundColor;
        Console.ForegroundColor = ConsoleColor.Yellow;
        Console.WriteLine(message);
        Console.ForegroundColor = originalColor;
    }

}
