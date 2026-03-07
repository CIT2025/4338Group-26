using System;
using System.Text.Json.Serialization;

namespace Group4338
{
    public class OrderJson
    {
        [JsonPropertyName("Id")]
        public int Id { get; set; }

        [JsonPropertyName("OrderCode")]
        public string OrderCode { get; set; } = string.Empty;

        [JsonPropertyName("DateCreated")]
        public string DateCreated { get; set; } = string.Empty;

        [JsonPropertyName("ClientId")]
        public int ClientId { get; set; }

        [JsonPropertyName("Services")]
        public string Services { get; set; } = string.Empty;
    }
}