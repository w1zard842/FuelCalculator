using System;

namespace FuelCalculator
{
    public class VehicleModel
    {
        public string Name { get; set; }
        public double Fuel { get; set; }
        public double Distance { get; set; }
        public double PricePerLiter { get; set; }

        public double Result
        {
            get
            {
                if (Distance <= 0) return 0;
                return (Fuel / Distance) * 100;
            }
        }

        public double CostPer100Km
        {
            get
            {
                return Result * PricePerLiter;
            }
        }
    }
}
