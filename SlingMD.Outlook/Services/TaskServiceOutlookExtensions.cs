using System.Threading.Tasks;
using System.Windows.Forms;
using Microsoft.Office.Interop.Outlook;
using SlingMD.Outlook.Models;

namespace SlingMD.Outlook.Services
{
    /// <summary>
    /// Outlook COM task creation for the Core task text service.
    /// </summary>
    public static class TaskServiceOutlookExtensions
    {
        public static Task CreateOutlookTask(this TaskService service, MailItem mail)
        {
            if (!service.ShouldCreateTasks)
            {
                return Task.CompletedTask;
            }

            Microsoft.Office.Interop.Outlook.Application outlookApp = null;
            Microsoft.Office.Interop.Outlook.TaskItem task = null;

            try
            {
                TaskDueDates dates = service.ComputeDueDates();

                outlookApp = mail.Application;
                task = (Microsoft.Office.Interop.Outlook.TaskItem)outlookApp.CreateItem(OlItemType.olTaskItem);
                task.Subject = $"Follow up: {mail.Subject ?? "No Subject"}";
                task.Body = $"Follow up on email from {mail.SenderName ?? "Unknown Sender"}\n\nOriginal email:\n{mail.Body ?? string.Empty}";

                task.DueDate = dates.DueDate;
                task.ReminderSet = true;
                task.ReminderTime = dates.ReminderDateTime;
                task.Save();
            }
            catch (System.Exception ex)
            {
                MessageBox.Show($"Failed to create Outlook task: {ex.Message}", "SlingMD", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
            finally
            {
                if (task != null)
                {
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(task);
                }

                if (outlookApp != null)
                {
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(outlookApp);
                }
            }

            return Task.CompletedTask;
        }
    }
}
