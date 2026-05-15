using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace EXX_AddonProduccion.Entities
{
    public class OITM
    {
        public int DocEntry { get; set; }
        public string DocDate{ get; set; }
        public string ItemCode { get; set; }
        public string ItemName { get; set; }
        public string WhsCode { get; set; }
        public double Quantity { get; set; }
        public double Width { get; set; }
        public double Perform { get; set; }
        public int Piezas { get; set; }
        public string Batch { get; set; }
        public string Unit { get; set; }
        public double Weight { get; set; }
        public List<OITM> Cortes { get; set; }
    }

    public class PiezaReq
    {
        public double Tamano;    // cm
        public int Minimo;    // cantidad mínima
        public string ItemCode;
        public string ItemName;
    }

    public class DefItem
    {
        public double Tam { get; set; }
        public int Falt { get; set; }
    }

    public struct PlanchaInfo
    {
        public int Indice;
        public int Espacio;
        public PlanchaInfo(int indice, int espacio) { Indice = indice; Espacio = espacio; }
    }

    public class CortePlancha
    {
        public Dictionary<double, int> Conteos = new Dictionary<double, int>(); // tamaño -> cantidad
        public double Usado => Conteos.Sum(kv => kv.Key * kv.Value);
        public double Merma(double largo) => largo - Usado;
        public CortePlancha Clone()
        {
            return new CortePlancha { Conteos = new Dictionary<double, int>(Conteos) };
        }
    }

    public class SolucionCorte
    {
        public List<CortePlancha> Planchas = new List<CortePlancha>();
        public double MermaTotal(double largo) => Planchas.Sum(p => p.Merma(largo));
        public Dictionary<double, int> ProduccionTotal()
        {
            return Planchas
                   .SelectMany(p => p.Conteos)
                   .GroupBy(kv => kv.Key)
                   .ToDictionary(g => g.Key, g => g.Sum(kv => kv.Value));
        }
        public SolucionCorte Clone()
        {
            return new SolucionCorte { Planchas = Planchas.Select(p => p.Clone()).ToList() };
        }
    }
}
