using System;
using System.Collections.Generic;
using Microsoft.Data.Sqlite;

namespace Group4338
{
    public class DatabaseHelper
    {
        public void InsertOrders(List<Order> orders, string dbPath)
        {
            using (var conn = new SqliteConnection($"Data Source={dbPath}"))
            {
                conn.Open();
                foreach (var order in orders)
                {
                    string sql = @"INSERT OR REPLACE INTO orders 
                (id, order_code, date_created, client_id, services) 
                VALUES (@id, @code, @date, @client, @services)";
                    using (var cmd = new SqliteCommand(sql, conn))
                    {
                        cmd.Parameters.AddWithValue("@id", order.Id);
                        cmd.Parameters.AddWithValue("@code", order.OrderCode);
                        cmd.Parameters.AddWithValue("@date", order.DateCreated);
                        cmd.Parameters.AddWithValue("@client", order.ClientId);
                        cmd.Parameters.AddWithValue("@services", order.Services);
                        cmd.ExecuteNonQuery();
                    }
                }
            }
        }

        public void InsertOrdersFromJson(List<OrderJson> jsonOrders, string dbPath)
        {
            using (var conn = new SqliteConnection($"Data Source={dbPath}"))
            {
                conn.Open();
                foreach (var jsonOrder in jsonOrders)
                {
                    string sql = @"INSERT OR REPLACE INTO orders 
                        (id, order_code, date_created, client_id, services) 
                        VALUES (@id, @code, @date, @client, @services)";
                    using (var cmd = new SqliteCommand(sql, conn))
                    {
                        cmd.Parameters.AddWithValue("@id", jsonOrder.Id);
                        cmd.Parameters.AddWithValue("@code", jsonOrder.OrderCode);
                        cmd.Parameters.AddWithValue("@date", jsonOrder.DateCreated);
                        cmd.Parameters.AddWithValue("@client", jsonOrder.ClientId);
                        cmd.Parameters.AddWithValue("@services", jsonOrder.Services);
                        cmd.ExecuteNonQuery();
                    }
                }
            }
        }

        public List<Order> GetAllOrders(string dbPath)
        {
            var orders = new List<Order>();
            using (var conn = new SqliteConnection($"Data Source={dbPath}"))
            {
                conn.Open();
                string sql = "SELECT * FROM orders ORDER BY date_created";
                using (var cmd = new SqliteCommand(sql, conn))
                using (var reader = cmd.ExecuteReader())
                {
                    while (reader.Read())
                    {
                        orders.Add(new Order
                        {
                            Id = reader.GetInt32(0),
                            OrderCode = reader.GetString(1),
                            DateCreated = reader.GetString(2), // Оставляем как строку
                            ClientId = reader.GetInt32(3),
                            Services = reader.GetString(4)
                        });
                    }
                }
            }
            return orders;
        }
    }
}