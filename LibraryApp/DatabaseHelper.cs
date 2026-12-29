using System;
using System.Data;
using Microsoft.Data.SqlClient;

namespace LibraryApp
{
    public static class DatabaseHelper
    {
        private static readonly string ConnectionString =
            "Server=localhost;Database=LibraryDB;Trusted_Connection=True;TrustServerCertificate=True;";

        // Проверява дали връзката с базата работи
        public static bool TestConnection(out string errorMessage)
        {
            try
            {
                using SqlConnection conn = new SqlConnection(ConnectionString);
                conn.Open();
                errorMessage = string.Empty;
                return true;
            }
            catch (Exception ex)
            {
                errorMessage = ex.Message;
                return false;
            }
        }

        // За SELECT заявки — връща таблица (удобно за DataGridView и ComboBox)
        public static DataTable ExecuteQuery(string query, SqlParameter[]? parameters = null)
        {
            using SqlConnection conn = new SqlConnection(ConnectionString); 
            using SqlCommand cmd = new SqlCommand(query, conn);

            if (parameters != null && parameters.Length > 0)
                cmd.Parameters.AddRange(parameters);

            using SqlDataAdapter adapter = new SqlDataAdapter(cmd);
            DataTable dt = new DataTable();
            adapter.Fill(dt);
            return dt;
        }

        // За INSERT, UPDATE и DELETE заявки — връща броя засегнати редове
        public static int ExecuteNonQuery(string query, SqlParameter[]? parameters = null)
        {
            using SqlConnection conn = new SqlConnection(ConnectionString);
            using SqlCommand cmd = new SqlCommand(query, conn);

            if (parameters != null)
                cmd.Parameters.AddRange(parameters);

            conn.Open();
            return cmd.ExecuteNonQuery();
        }

        // За съхранени процедури, които връщат таблица (напр. sp_PublisherStats, sp_SearchBooksByAuthor)
        public static DataTable ExecuteStoredProcedureQuery(string procedureName, SqlParameter[]? parameters = null)
        {
            using SqlConnection conn = new SqlConnection(ConnectionString);
            using SqlCommand cmd = new SqlCommand(procedureName, conn);
            cmd.CommandType = CommandType.StoredProcedure;

            if (parameters != null && parameters.Length > 0)
                cmd.Parameters.AddRange(parameters);

            using SqlDataAdapter adapter = new SqlDataAdapter(cmd);
            DataTable dt = new DataTable();
            adapter.Fill(dt);
            return dt;
        }

        // За съхранени процедури за промяна на данни (напр. sp_AddBook, sp_DeleteReader, sp_BorrowBookTransaction)
        public static int ExecuteStoredProcedureNonQuery(string procedureName, SqlParameter[]? parameters = null)
        {
            using SqlConnection conn = new SqlConnection(ConnectionString);
            using SqlCommand cmd = new SqlCommand(procedureName, conn)
            {
                CommandType = CommandType.StoredProcedure
            };

            if (parameters != null)
                cmd.Parameters.AddRange(parameters);

            conn.Open();
            return cmd.ExecuteNonQuery();
        }
    }
}