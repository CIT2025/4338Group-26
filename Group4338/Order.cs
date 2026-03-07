using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace Group4338
{
    public class Order
    {
        public int Id { get; set; }
        public string OrderCode { get; set; } = string.Empty;
        public DateTime DateCreated { get; set; }
        public int ClientId { get; set; }
        public string Services { get; set; } = string.Empty;
    }
}
