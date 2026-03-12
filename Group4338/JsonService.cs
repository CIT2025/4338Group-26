using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace Group4338
{
	public class JsonService
	{
		public int Id { get; set; }
		public string Name { get; set; }
		public string Type { get; set; }
		public decimal Cost { get; set; }
	}

	public class JsonData
	{
		public List<JsonService> Services { get; set; }
	}
}
