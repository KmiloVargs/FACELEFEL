using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace FacturacionElectonicaSBO.Comunes
{
    public class Documento
    {
        public String febosId { get; set; }
        public Int32 tipoDocumento { get; set; }
        public Int32 folio { get; set; }
        public String fechaEmision { get; set; }
        public String fechaRecepcion { get; set; }
        public String rutEmisor { get; set; }
        public String razonSocialEmisor { get; set; }
        public Double montoTotal { get; set; }
        public Int32? formaDePago { get; set; }
        public String estadoSii { get; set; }
        public Int32 plazo { get; set; }
        public String fechaRecepcionSii { get; set; }
    }

    public class RootObjectDescarga
    {
        public String totalElementos { get; set; }
        public String totalPaginas { get; set; }
        public String paginaActual { get; set; }
        public String elementosPorPagina { get; set; }
        public List<Documento> documentos { get; set; }
        public Int32 codigo { get; set; }
        public String mensaje { get; set; }
        public String seguimientoId { get; set; }
        public List<String> errores { get; set; }
        public Int32 duracion { get; set; }
        public String hora { get; set; }
    }

    public class RootObjectGetXML
    {
        public String febosId { get; set; }
        public String rutEmisor { get; set; }
        public String rutReceptor { get; set; }
        public String razonSocialEmisor { get; set; }
        public String razonSocialReceptor { get; set; }
        public String fechaEmision { get; set; }
        public String folio { get; set; }
        public String tipo { get; set; }
        public String fechaRecepcion { get; set; }
        public String xmlData { get; set; }
        public String imagenLink { get; set; }
        public Int32 codigo { get; set; }
        public String mensaje { get; set; }
        public String seguimientoId { get; set; }
        public Int32 duracion { get; set; }
        public String hora { get; set; }
        public String[] errores { get; set; }
    }

    public class RootObjectCAF
    {
        public List<Caf> cafs { get; set; }
        public Int32 codigo { get; set; }
        public String mensaje { get; set; }
        public String seguimientoId { get; set; }
        public Int32 duracion { get; set; }
        public String hora { get; set; }
    }

    public class Caf
    {
        public int tipoDTE { get; set; }
        public int foliosTotales { get; set; }
        public int foliosUsados { get; set; }
        public int foliosLibres { get; set; }
    }

    public class RootObjectCAFDetalles
    {
        public List<cafsDetalle> cafsDetalle { get; set; }
        public Int32 codigo { get; set; }

        public String mensaje { get; set; }
        public String seguimientoId { get; set; }
    }

    public class cafsDetalle
    {
        public int tipoDTE { get; set; }
        public int totalFolios { get; set; }
        public int usados  { get; set; }
        public int libres { get; set; }
        public int rechazados { get; set; }
        public int anulados { get; set; }
        public int primerFolio { get; set; }
        public int ultimoFolio { get; set; }
        public int ultimoUsado { get; set; }
        public DateTime fechaVencimiento { get; set; }
        public int vencimientoDias { get; set; }
    }

    public class RootLog
    {
        public List<logs> logs { get; set; }
        public String duracion { get; set; } 
        public DateTime hora { get; set; }
        public int codigo { get; set; }
        public String seguimientoId { get; set; }
        public String mensaje { get; set; }
    }

    public class logs
    {
        public String tipo { get; set; }
        public String mensaje { get; set; }
    }

    public class RootMensaje
    {
        public response response { get; set; }
    }

    public class response
    {
        public int codigo { get; set; }
        public String mensaje { get; set; }
        public List<String> Errores { get; set; }
    }

    public class traerDocumentos
    {
        public int codigo { get; set; }
        public List<documentos> documentos { get; set; }

        public String mensaje { get; set; }
        public String seguimientoId { get; set; }


    }

    public class documentos
    {
        public String febosId { get; set; }
        public int folio { get; set; }
        public int estadoSii { get; set; }
        public int tipoDocumento { get; set; }

        public String rutReceptor { get; set; }

        public String fechaCreacion { get; set; }

        public String montoTotal { get; set; }
    }

    public class ticket
    {
        public int numeroTicket { get; set; }
        public int codigo { get; set; }
        public int duracion { get; set; }
        public String mensaje { get; set; }

    }

}
