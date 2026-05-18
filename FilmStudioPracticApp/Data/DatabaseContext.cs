using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace FilmStudioPracticApp.DataAccess
{
    public static class DatabaseContext
    {
        public static string ConnectionString { get; } = @"Server=XYZ\SQLEXPRESS;Database=film studio;Trusted_Connection=True;TrustServerCertificate=True;";
    }
}