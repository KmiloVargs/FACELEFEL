using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace FacturacionElectonicaSBO.Comunes
{
    public class SEI_Request
    {
    public String internalId { get; set; }
    public Int32 tipo { get; set; }
    public String enviar { get; set; }
    public String timbrar { get; set; }
    public String firmar { get; set; }
    public String entrada { get; set; }
    public String payload { get; set; }
    public String devolverXml { get; set; }
    public String foliar { get; set; }
    public String obtenerPdf { get; set; }      
    }
}
