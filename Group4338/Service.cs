using System;

namespace Group4338
{
	public class Service
	{
		public int Id { get; set; }
		public string Name { get; set; }          
		public string Type { get; set; }          
		public decimal Cost { get; set; }         

		public override string ToString()
		{
			return $"{Id}: {Name} ({Type}) - {Cost} руб.";
		}
	}
}