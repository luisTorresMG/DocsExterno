using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using CsvHelper.Configuration;

namespace PD_WebService.Entities
{
    public class DocumentoFirmaCSVMap : ClassMap<DocumentoFirmaCSV>
    {
        public DocumentoFirmaCSVMap()
        {
            Map(m => m.Nombre).Index(0).Name("nombre");
            Map(m => m.Password).Index(1).Name("password");
            Map(m => m.DocumentoIdentidad).Index(2).Name("doc. identidad del usuario");
            Map(m => m.Correo).Index(3).Name("correo del usuario");
            Map(m => m.IdentificadorConsultas).Index(4).Name("identificador para consultas (ID)");
        }
    }
}
