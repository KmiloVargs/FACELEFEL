using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace FacturacionElectonicaSBO.Comunes
{
    public class SEI_RequestTickets
    {
        public String febosId { get; set; }
        public String seguimientoId { get; set; }
        public String correo { get; set; }
        public String url { get; set; }
        public String error { get; set; }
        public String mensaje { get; set; }
    }
}
