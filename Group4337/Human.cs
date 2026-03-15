using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace Group4337
{
    public class Human
    {
        public int Id { get; set; }
        public string FIO { get; set; } = "";
        public int ClientCode { get; set; }
        public DateTime BirthDate { get; set; }
        public string Index { get; set; } = "";
        public string City { get; set; } = "";
        public string Street { get; set; } = "";
        public string House { get; set; } = "";
        public string Apartment { get; set; } = "";
        public string Email { get; set; } = "";
    }
}
