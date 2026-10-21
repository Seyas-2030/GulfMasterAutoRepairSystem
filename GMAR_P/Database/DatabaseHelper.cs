using System;
using System.Collections.Generic;
using System.Data;
using Microsoft.Data.Sqlite;

namespace GulfMasters.Database
{
    public static class DatabaseHelper
    {
        private static string GetConnectionString()
        {
            return DatabaseInitializer.GetConnectionString();
        }

        public static int ExecuteNonQuery(string query, params SqliteParameter[] parameters)
        {
            using (var connection = new SqliteConnection(GetConnectionString()))
            {
                connection.Open();
                using (var command = new SqliteCommand(query, connection))
                {
                    if (parameters != null)
                    {
                        command.Parameters.AddRange(parameters);
                    }
                    return command.ExecuteNonQuery();
                }
            }
        }

        public static object? ExecuteScalar(string query, params SqliteParameter[] parameters)
        {
            using (var connection = new SqliteConnection(GetConnectionString()))
            {
                connection.Open();
                using (var command = new SqliteCommand(query, connection))
                {
                    if (parameters != null)
                    {
                        command.Parameters.AddRange(parameters);
                    }
                    return command.ExecuteScalar();
                }
            }
        }

        public static List<T> ExecuteQuery<T>(string query, Func<SqliteDataReader, T> mapFunction, params SqliteParameter[] parameters)
        {
            var results = new List<T>();
            using (var connection = new SqliteConnection(GetConnectionString()))
            {
                connection.Open();
                using (var command = new SqliteCommand(query, connection))
                {
                    if (parameters != null)
                    {
                        command.Parameters.AddRange(parameters);
                    }
                    using (var reader = command.ExecuteReader())
                    {
                        while (reader.Read())
                        {
                            results.Add(mapFunction(reader));
                        }
                    }
                }
            }
            return results;
        }

        public static T? ExecuteSingleQuery<T>(string query, Func<SqliteDataReader, T> mapFunction, params SqliteParameter[] parameters)
        {
            using (var connection = new SqliteConnection(GetConnectionString()))
            {
                connection.Open();
                using (var command = new SqliteCommand(query, connection))
                {
                    if (parameters != null)
                    {
                        command.Parameters.AddRange(parameters);
                    }
                    using (var reader = command.ExecuteReader())
                    {
                        if (reader.Read())
                        {
                            return mapFunction(reader);
                        }
                    }
                }
            }
            return default;
        }

        public static void ExecuteTransaction(Action<SqliteConnection, SqliteTransaction> action)
        {
            using (var connection = new SqliteConnection(GetConnectionString()))
            {
                connection.Open();
                using (var transaction = connection.BeginTransaction())
                {
                    try
                    {
                        action(connection, transaction);
                        transaction.Commit();
                    }
                    catch (Exception)
                    {
                        transaction.Rollback();
                        throw;
                    }
                }
            }
        }
    }
}
