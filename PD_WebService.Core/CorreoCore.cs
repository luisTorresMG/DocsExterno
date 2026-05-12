using PD.Repository;
using PD_WebService.DataAccess;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Net;
using System.Net.Mail;
using System.Text;
using System.Reflection;
using log4net;
using log4net.Config;
using System.Globalization;
namespace PD_WebService.Core
{
    public class CorreoCore
    {

        #region Variables
        ParametrosDataAccess _ParametrosDataAccess { get; set; }

        private static readonly ILog _log = LogManager.GetLogger(MethodBase.GetCurrentMethod().DeclaringType);

        #endregion

        #region Constructor
        public CorreoCore() {
            _ParametrosDataAccess = new ParametrosDataAccess();
        }
        #endregion

        #region Metodos


        public bool Enviar(string destinatario, FileStream archivo, string nombreArchivo, string body)
        {
            try
            {
                MailMessage mail = new MailMessage(_ParametrosDataAccess.GetParameterByClave(Params.SMTP_USR).parametro, destinatario);
                SmtpClient client = new SmtpClient();
                client.Port = int.Parse(_ParametrosDataAccess.GetParameterByClave(Params.SMTP_PORT).parametro);
                client.DeliveryMethod = SmtpDeliveryMethod.Network;
                client.UseDefaultCredentials = false;
                client.Credentials = new NetworkCredential(_ParametrosDataAccess.GetParameterByClave(Params.SMTP_USR).parametro, _ParametrosDataAccess.GetParameterByClave(Params.SMTP_PWD).parametro);
                client.EnableSsl = true;
                client.Timeout = 999999999;
                client.Host = _ParametrosDataAccess.GetParameterByClave(Params.SMTP_HOST).parametro;
                mail.Subject = "Solicitud de aprobación.";
                _log.Info("forma el body.");
                mail.Body = body;
                if (nombreArchivo != "")
                {
                    mail.Attachments.Add(new Attachment(archivo, nombreArchivo));
                }
                _log.Info("envia mail.");
                client.Send(mail);
                _log.Info("ejecuta dispose.");
                client.Dispose();
                return true;
            }
            catch (Exception ex)
            {
                _log.Info("error al enviar correo ex" + ex);
                return false;
               // throw new Exception(ex.Message);
            }
        }

       #endregion
    }

}
