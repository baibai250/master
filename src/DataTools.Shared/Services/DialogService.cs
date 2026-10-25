using System;
using System.Windows;
using Microsoft.Win32;

namespace DataTools.Shared.Services
{
    public sealed class DialogService : IDialogService
    {
        public string? OpenFile(string title, string filter)
        {
            var dlg = new OpenFileDialog { Title = title, Filter = filter };
            return dlg.ShowDialog() == true ? dlg.FileName : null;
        }

        public string[] OpenFolders(string title)
        {
            var dlg = new OpenFolderDialog
            {
                Title = title,
                Multiselect = true
            };
            return dlg.ShowDialog() == true ? dlg.FolderNames : Array.Empty<string>();
        }

        public string? SaveFile(string title, string filter, string defaultFileName)
        {
            var dlg = new SaveFileDialog { Title = title, Filter = filter, FileName = defaultFileName };
            return dlg.ShowDialog() == true ? dlg.FileName : null;
        }

        public void Info(string message, string title) =>
            MessageBox.Show(message, title, MessageBoxButton.OK, MessageBoxImage.Information);

        public void Warn(string message, string title) =>
            MessageBox.Show(message, title, MessageBoxButton.OK, MessageBoxImage.Warning);

        public void Error(string message, string title) =>
            MessageBox.Show(message, title, MessageBoxButton.OK, MessageBoxImage.Error);
    }
}