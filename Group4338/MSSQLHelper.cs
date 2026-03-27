using System;
using System.Collections.Generic;
using System.Data.SqlClient;
using System.Windows;

namespace Group4338
{
	public class MSSQLHelper
	{
		private string connectionString = @"Server=(localdb)\MSSQLLocalDB;Database=Lab3ServicesDB;Trusted_Connection=True;";


		public MSSQLHelper()
		{
			
			TestConnection();
		}

		private void TestConnection()
		{
			try
			{
				using (var connection = new SqlConnection(connectionString))
				{
					connection.Open();
					System.Diagnostics.Debug.WriteLine("Подключение к MS SQL успешно!");
				}
			}
			catch (Exception ex)
			{
				MessageBox.Show($"Ошибка подключения к БД: {ex.Message}\n\n" +
							   "Проверьте:\n" +
							   "1. Запущен ли SQL Server\n" +
							   "2. Правильное имя сервера\n" +
							   "3. Существует ли БД Lab3ServicesDB",
							   "Ошибка БД",
							   MessageBoxButton.OK,
							   MessageBoxImage.Warning);
			}
		}

		public void CreateTableIfNotExists()
		{
			string sql = @"
                IF NOT EXISTS (SELECT * FROM sysobjects WHERE name='Services' AND xtype='U')
                BEGIN
                    CREATE TABLE Services (
                        Id INT PRIMARY KEY,
                        Name NVARCHAR(200) NOT NULL,
                        Type NVARCHAR(100) NOT NULL,
                        Cost DECIMAL(18,2) NOT NULL
                    )
                END";

			using (var connection = new SqlConnection(connectionString))
			{
				connection.Open();
				using (var command = new SqlCommand(sql, connection))
				{
					command.ExecuteNonQuery();
				}
			}
		}

		public void SaveServices(List<Service> services)
		{
			using (var connection = new SqlConnection(connectionString))
			{
				connection.Open();

				
				string deleteSql = "DELETE FROM Services";
				using (var deleteCmd = new SqlCommand(deleteSql, connection))
				{
					deleteCmd.ExecuteNonQuery();
				}

				foreach (var service in services)
				{
					string insertSql = @"
                        INSERT INTO Services (Id, Name, Type, Cost) 
                        VALUES (@id, @name, @type, @cost)";

					using (var command = new SqlCommand(insertSql, connection))
					{
						command.Parameters.AddWithValue("@id", service.Id);
						command.Parameters.AddWithValue("@name", service.Name);
						command.Parameters.AddWithValue("@type", service.Type);
						command.Parameters.AddWithValue("@cost", service.Cost);
						command.ExecuteNonQuery();
					}
				}
			}
		}

		public List<Service> GetAllServices()
		{
			var services = new List<Service>();

			using (var connection = new SqlConnection(connectionString))
			{
				connection.Open();
				string sql = "SELECT * FROM Services ORDER BY Cost";

				using (var command = new SqlCommand(sql, connection))
				using (var reader = command.ExecuteReader())
				{
					while (reader.Read())
					{
						services.Add(new Service
						{
							Id = reader.GetInt32(0),
							Name = reader.GetString(1),
							Type = reader.GetString(2),
							Cost = reader.GetDecimal(3)
						});
					}
				}
			}

			return services;
		}

		public void ClearTable()
		{
			using (var connection = new SqlConnection(connectionString))
			{
				connection.Open();
				string sql = "DELETE FROM Services";
				using (var command = new SqlCommand(sql, connection))
				{
					command.ExecuteNonQuery();
				}
			}
		}

		public int GetCount()
		{
			using (var connection = new SqlConnection(connectionString))
			{
				connection.Open();
				string sql = "SELECT COUNT(*) FROM Services";
				using (var command = new SqlCommand(sql, connection))
				{
					return (int)command.ExecuteScalar();
				}
			}
		}
	}
}