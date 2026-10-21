using System.Windows;
using GulfMasters.Database;

namespace GulfMasters
{
    public partial class App : Application
    {
        protected override void OnStartup(StartupEventArgs e)
        {
            base.OnStartup(e);
            
            // Initialize local SQLite database & RAM cache
            DatabaseInitializer.Initialize();
            GulfMasters.Inventory.StockMemoryCache.Initialize();
        }
    }
}

