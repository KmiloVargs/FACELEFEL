using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Web;
using System.Runtime.Serialization; //Necesaria para el Data Contract

namespace FacturacionElectonicaSBO
{
    [DataContract()]
    public class ResultMessage
    {
        [DataMember]
        public int Id;

        [DataMember]
        public string Mensaje = "";

        [DataMember]
        public string FebosId = "";

        [DataMember]
        public bool Success;

        [DataMember]
        public String folio;

        [DataMember]
        public String url;

        [DataMember]
        public String url2;

        [DataMember]
        public String url_m1;

        [DataMember]
        public String url_m2;

        [DataMember]
        public String xml;

        [DataMember]
        public String json;

        [DataMember]
        public String ruta_pdf;

        [DataMember]
        public String ruta_pdf_c;

        [DataMember]
        public String rut;

        [DataMember]
        public int codigo;

        [DataMember]
        public String idSeguimiento;

        [DataMember]
        public String idInterno;

        [DataMember]
        public int tipoDocumento;

        [DataMember]
        public int idSucursal;
    }
}
