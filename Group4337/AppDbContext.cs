using Microsoft.EntityFrameworkCore;
using OfficeOpenXml.FormulaParsing.Excel.Functions.Numeric;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace Group4337
{
    public class AppDbContext : DbContext
    {
        private const string ConnectionString = "server=DESKTOP-UI1KGT2;Initial Catalog=PeopleDB;Integrated Security=True;TrustServerCertificate=True;";

        public DbSet<Human> Humans { get; set; }

        protected override void OnConfiguring(DbContextOptionsBuilder optionsBuilder)
        {
            optionsBuilder.UseSqlServer(ConnectionString);
        }
    }
}
