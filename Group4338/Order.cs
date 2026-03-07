using System;

namespace Group4338
{
    public class Order
    {
        public int Id { get; set; }
        public string OrderCode { get; set; } = string.Empty;
        public string DateCreated { get; set; } = string.Empty; // Изменили с DateTime на string
        public int ClientId { get; set; }
        public string Services { get; set; } = string.Empty;
    }
}