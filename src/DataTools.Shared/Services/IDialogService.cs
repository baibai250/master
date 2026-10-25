namespace DataTools.Shared.Services
{
    public interface IDialogService
    {
        string? OpenFile(string title, string filter);
        string[] OpenFolders(string title);
        string? SaveFile(string title, string filter, string defaultFileName);
        void Info(string message, string title);
        void Warn(string message, string title);
        void Error(string message, string title);
    }
}