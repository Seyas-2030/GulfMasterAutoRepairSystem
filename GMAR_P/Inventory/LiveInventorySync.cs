using GMAR_P.Inventory;
using GulfMasters.Views;
using Microsoft.Win32;
using System;
using System.IO;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;

namespace GulfMasters.Inventory
{
    /// <summary>
    /// اختيار ملف المخزون وتشغيل المزامنة ومراقبة الملف.
    /// </summary>
    public static class LiveInventorySync
    {
        private static readonly object Gate = new();

        private static FileSystemWatcher? _watcher;
        private static CancellationTokenSource? _pendingSync;
        private static string? _activePath;


        public static async Task<string?> ChooseAndSynchronize(Window? owner)
        {
            var dialog = new OpenFileDialog
            {
                Filter = "Excel Files|*.xlsx;*.xls;*.xlsb",
                Title = "اختر ملف المخزون / Select Inventory Excel File",
                CheckFileExists = true
            };


            if (dialog.ShowDialog(owner) != true)
                return null;


            try
            {
                string fullPath = Path.GetFullPath(dialog.FileName);


                await Task.Run(() => PartsSyncEngine.SynchronizeFromFile(fullPath));


                StartWatching(fullPath);

                StockSession.CurrentStockFile = fullPath;

                return fullPath;
            }
            catch (Exception ex)
            {
                MessageBox.Show(
                    $"فشل استيراد ملف المخزون:\n{ex.Message}",
                    "خطأ في الاستيراد",
                    MessageBoxButton.OK,
                    MessageBoxImage.Error);

                return null;
            }
        }



        public static void StartWatching(string filePath)
        {
            string fullPath = Path.GetFullPath(filePath);

            lock (Gate)
            {
                StopWatchingInternal();

                _activePath = fullPath;


                _watcher = new FileSystemWatcher(
                    Path.GetDirectoryName(fullPath)!,
                    Path.GetFileName(fullPath))
                {
                    NotifyFilter =
                        NotifyFilters.LastWrite |
                        NotifyFilters.Size |
                        NotifyFilters.FileName,

                    IncludeSubdirectories = false,
                    EnableRaisingEvents = true
                };


                _watcher.Changed += OnFileChanged;
                _watcher.Created += OnFileChanged;
                _watcher.Renamed += OnFileRenamed;
            }
        }



        private static void OnFileRenamed(
            object sender,
            RenamedEventArgs e)
        {
            if (string.Equals(
                e.FullPath,
                _activePath,
                StringComparison.OrdinalIgnoreCase))
            {
                QueueBackgroundSync();
            }
        }



        private static void OnFileChanged(
            object sender,
            FileSystemEventArgs e)
        {
            QueueBackgroundSync();
        }



        private static void QueueBackgroundSync()
        {
            string? path;
            CancellationToken token;


            lock (Gate)
            {
                _pendingSync?.Cancel();
                _pendingSync?.Dispose();


                _pendingSync = new CancellationTokenSource();

                token = _pendingSync.Token;

                path = _activePath;
            }



            _ = Task.Run(async () =>
            {
                try
                {
                    await Task.Delay(350, token);


                    if (path == null ||
                        token.IsCancellationRequested)
                        return;


                    PartsSyncEngine.SynchronizeFromFile(
                        path,
                        isBackgroundSync: true);
                }
                catch (OperationCanceledException)
                {

                }
                catch (Exception ex)
                {
                    PartsSyncEngine.LogSyncError(
                        path ?? string.Empty,
                        ex);
                }

            }, token);
        }



        private static void StopWatchingInternal()
        {
            _pendingSync?.Cancel();
            _pendingSync?.Dispose();

            _pendingSync = null;


            if (_watcher != null)
            {
                _watcher.EnableRaisingEvents = false;
                _watcher.Dispose();
                _watcher = null;
            }
        }
    }
}
