using GulfMasters.Database;
using Microsoft.Data.Sqlite;

namespace GulfMasters.Inventory
{
    public static class InventoryCacheService
    {
        public static void Refresh(List<PartsSyncEngine.ParsedPartInfo> parts)
        {
            DatabaseHelper.ExecuteTransaction((conn, trans) =>
            {
                using (var clearCmd = new SqliteCommand(
                    "DELETE FROM InventoryCache;",
                    conn,
                    trans))
                {
                    clearCmd.ExecuteNonQuery();
                }


                using var cmd = new SqliteCommand(@"
                    INSERT INTO InventoryCache
                    (
                        PartNo,
                        Description,
                        Category,
                        QtyInStock,
                        CostPrice,
                        SalePrice,
                        Location,
                        CarModel,
                        LastSync
                    )
                    VALUES
                    (
                        @partNo,
                        @desc,
                        @cat,
                        @qty,
                        @cost,
                        @sale,
                        @loc,
                        @model,
                        @sync
                    );",
                    conn,
                    trans);

                cmd.Parameters.Add("@partNo", SqliteType.Text);
                cmd.Parameters.Add("@desc", SqliteType.Text);
                cmd.Parameters.Add("@cat", SqliteType.Text);
                cmd.Parameters.Add("@qty", SqliteType.Real);
                cmd.Parameters.Add("@cost", SqliteType.Real);
                cmd.Parameters.Add("@sale", SqliteType.Real);
                cmd.Parameters.Add("@loc", SqliteType.Text);
                cmd.Parameters.Add("@model", SqliteType.Text);
                cmd.Parameters.Add("@sync", SqliteType.Text);
                cmd.Prepare();

                string syncedAt = DateTime.UtcNow.ToString("o");
                foreach (var part in parts)
                {
                    cmd.Parameters["@partNo"].Value = part.PartNo;
                    cmd.Parameters["@desc"].Value = part.Description;
                    cmd.Parameters["@cat"].Value = part.Category;
                    cmd.Parameters["@qty"].Value = part.CalculatedQty;
                    cmd.Parameters["@cost"].Value = part.CostPrice;
                    cmd.Parameters["@sale"].Value = part.SalePrice;
                    cmd.Parameters["@loc"].Value = part.Location;
                    cmd.Parameters["@model"].Value = part.CarModel;
                    cmd.Parameters["@sync"].Value = syncedAt;
                    cmd.ExecuteNonQuery();
                }
            });
        }
    }
}
