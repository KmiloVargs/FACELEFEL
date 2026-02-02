using System;
using System.Data;
using System.Configuration;
using System.Web;
using System.Data.SqlClient;
using System.Text;

using FacturacionElectonicaSBO.Conexiones;

namespace FacturacionElectonicaSBO
{
    public class ConexionDB
    {
        //#region Atributos
        ////private string server = System.Configuration.ConfigurationManager.AppSettings["server"];
        ////private string uid = System.Configuration.ConfigurationManager.AppSettings["userDB"];
        ////private string pwd = System.Configuration.ConfigurationManager.AppSettings["userPWD"];
        ////private string database = System.Configuration.ConfigurationManager.AppSettings["database"];
        //private string server = Conexiones.Conexion_SBO.m_oCompany.Server;
        //private string uid = Conexiones.Conexion_SBO.m_oCompany.DbUserName;
        //private string pwd = Conexiones.Conexion_SBO.m_oCompany.DbPassword;
        //private string database = Conexiones.Conexion_SBO.m_oCompany.CompanyDB;
        //private SqlConnection oConnection;
        //private SqlCommand oCommand;
        //private SqlDataReader oReader;
        //private SqlDataAdapter oAdapter;
        //private HanaConnection oHanaConnection;
        //private HanaCommand oHanaCommand;
        //private HanaDataReader oHanaReader;
        //private HanaDataAdapter oHanaAdapter;

        //#endregion

        //#region Propiedades
        ///// <summary>
        ///// Obtiene el valor de nombre del servidor
        ///// </summary>
        //public string Server
        //{
        //    get { return server; }
        //}

        ///// <summary>
        ///// Obtiene el valor del usuario de BD
        ///// </summary>
        //public string Uid
        //{
        //    get { return uid; }
        //}

        ///// <summary>
        ///// Obtiene el valor de la clave del usuario del servido
        ///// </summary>
        //public string Pwd
        //{
        //    get { return pwd; }
        //}

        ///// <summary>
        ///// Obtiene el valor del nombre de la BD a la que se esta conectado
        ///// </summary>
        //public string Database
        //{
        //    get { return database; }
        //}
        //#endregion

        //#region Constructor
        ///// <summary>
        ///// constructor de la clase, asigna los datos de conexion a la base de datos indicada en el archivo de configuracion
        ///// e instancia al objteo sqlConnection
        ///// </summary>
        //public ConexionDB()
        //{
        //    try
        //    {
        //        SAPbobsCOM.Recordset oRec = (SAPbobsCOM.Recordset)Conexion_SBO.m_oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
        //        String password = ConfigurationManager.AppSettings["DBPassword"];
        //        byte[] dataP = Convert.FromBase64String(password);
        //        string decodedPass = Encoding.UTF8.GetString(dataP);
                
        //        String user = ConfigurationManager.AppSettings["DBuser"];
        //        byte[] dataU = Convert.FromBase64String(user);
        //        string decodedUser = Encoding.UTF8.GetString(dataU);
                
        //        StringBuilder datosConexion = new StringBuilder();

        //        try
        //        {
        //            if (Conexion_SBO.m_oCompany.DbServerType == SAPbobsCOM.BoDataServerTypes.dst_HANADB)
        //            {
        //                //Server=10.0.1.60:30015;UserID=SYSTEM;Password=FarminGAgro2578
        //                datosConexion.AppendFormat("Server={0};", server);
        //                datosConexion.AppendFormat("UserID={0};", decodedUser == null || decodedUser.Equals("") ? uid : decodedUser);
        //                datosConexion.AppendFormat("Password={0};", decodedPass);
        //                datosConexion.AppendFormat("Current schema={0};", Database);
        //                //datosConexion.AppendFormat("Database={0};", DBName);
        //                //datosConexion.AppendFormat("Server={0};", Conexiones.Conexion_SBO.m_oCompany.Server);
        //                //datosConexion.AppendFormat("Uid={0};", Conexiones.Conexion_SBO.m_oCompany.DbUserName);
        //                //datosConexion.AppendFormat("Pwd={0};", Conexiones.Conexion_SBO.m_oCompany.DbPassword);
        //                //datosConexion.AppendFormat("Database={0};", Conexiones.Conexion_SBO.m_oCompany.CompanyDB);
        //                //this.oConnection = new SqlConnection(datosConexion.ToString());
                        
        //                if ((oHanaConnection != null) && (oHanaConnection.State == ConnectionState.Open))
        //                {
        //                    return;
        //                }
        //                oHanaConnection = new HanaConnection(datosConexion.ToString());
        //                oHanaConnection.Open();
        //            }
        //            else
        //            {
        //                //Server=10.0.1.60:30015;UserID=SYSTEM;Password=FarminGAgro2578
        //                datosConexion.AppendFormat("Server={0};", server);
        //                datosConexion.AppendFormat("Uid={0};", decodedUser == null || decodedUser.Equals("") ? uid : decodedUser);
        //                datosConexion.AppendFormat("Pwd={0};", decodedPass);
        //                datosConexion.AppendFormat("Database={0};", Database);
        //                //datosConexion.AppendFormat("Database={0};", DBName);
        //                //datosConexion.AppendFormat("Server={0};", Conexiones.Conexion_SBO.m_oCompany.Server);
        //                //datosConexion.AppendFormat("Uid={0};", Conexiones.Conexion_SBO.m_oCompany.DbUserName);
        //                //datosConexion.AppendFormat("Pwd={0};", Conexiones.Conexion_SBO.m_oCompany.DbPassword);
        //                //datosConexion.AppendFormat("Database={0};", Conexiones.Conexion_SBO.m_oCompany.CompanyDB);
        //                //this.oConnection = new SqlConnection(datosConexion.ToString());

        //                this.oConnection = new SqlConnection(datosConexion.ToString());
        //                probarConexionSql();
        //            }
        //        }
        //        catch (Exception ex)
        //        {
        //            throw ex;
        //        }
        //        //probarConexion();
        //    }
        //    catch (Exception ex)
        //    {
        //        Conexion_SBO.m_SBO_Appl.MessageBox("Error al conectar a Base de Datos: " + ex.Message, 1);
        //        Conexion_SBO.m_SBO_Appl.StatusBar.SetText("Conexion DB: " + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
        //        throw ex;
        //    }
        //}

        ///// <summary>
        ///// constructor de la clase, asigna los datos de conexion a la base de datos indicada en el archivo de configuracion
        ///// e instancia al objteo sqlConnection
        ///// </summary>
        ///// <param name="Server">Nombre del servidor</param>
        ///// <param name="Uid">Usuario de BD</param>
        ///// <param name="Pwd">Clave de usuario de BD</param>
        ///// <param name="DataBase">Nombre de la BD</param>
        //public ConexionDB(string Server, string Uid, string Pwd, string DataBase)
        //{
        //    try
        //    {
        //        this.server = Server;
        //        this.uid = Uid;
        //        this.pwd = Pwd;
        //        this.database = DataBase;
        //        StringBuilder datosConexion = new StringBuilder();
        //        datosConexion.AppendFormat("Server={0};", Server);
        //        datosConexion.AppendFormat("Uid={0};", Uid);
        //        datosConexion.AppendFormat("Pwd={0};", Pwd);
        //        datosConexion.AppendFormat("Current schema={0};", DataBase);
        //        this.oHanaConnection = new HanaConnection(datosConexion.ToString());
        //        probarConexion();
        //    }
        //    catch (Exception ex)
        //    {
        //        throw ex;
        //    }
        //}
        //#endregion

        //#region Metodos
        ///// <summary>
        ///// metodo encargado de ejecutar una consulta a la base de datos
        ///// </summary>
        ///// <param name="consulta">query</param>
        ///// <returns>un objeto del tipo IDataReader con el resultado de la consulta</returns>
        //public SqlDataReader ejecutarQueryReader(string consulta)
        //{
        //    try
        //    {
        //        this.oConnection.Open();
        //        this.oReader = null;
        //        this.oCommand = new SqlCommand(consulta, this.oConnection);
        //        this.oCommand.Prepare();
        //        this.oReader = this.oCommand.ExecuteReader(CommandBehavior.CloseConnection);
        //        return this.oReader;
        //    }
        //    catch (Exception ex)
        //    {
        //        this.oConnection.Close();
        //        throw ex;
        //    }
        //}

        //public HanaDataReader ejecutarQueryReaderHana(string consulta)
        //{
        //    try
        //    {
        //        if ((oHanaConnection != null) && (oHanaConnection.State == ConnectionState.Open))
        //        {
        //            this.oHanaReader = null;
        //            this.oHanaCommand = new HanaCommand(consulta, this.oHanaConnection);
        //            //this.oHanaCommand.CommandType = CommandType.StoredProcedure;
        //            this.oHanaCommand.Prepare();
        //            this.oHanaReader = this.oHanaCommand.ExecuteReader();
        //            return this.oHanaReader;
        //        }
        //        else
        //        {
        //            this.oHanaConnection.Open();
        //            this.oHanaReader = null;
        //            this.oHanaCommand = new HanaCommand(consulta, this.oHanaConnection);
        //            //this.oHanaCommand.CommandType = CommandType.StoredProcedure;
        //            this.oHanaCommand.Prepare();
        //            this.oHanaReader = this.oHanaCommand.ExecuteReader();
        //            return this.oHanaReader;
        //        }
        //    }
        //    catch (Exception ex)
        //    {
        //        int hola;
        //        String mensaje;
        //        Conexion_SBO.m_oCompany.GetLastError(out hola, out mensaje);
        //        this.oHanaConnection.Close();
        //        throw ex;
        //    }
        //}

        ///// <summary>
        ///// metodo encargado de ejecutar una consulta a la base de datos
        ///// </summary>
        ///// <param name="consulta">query</param>
        ///// <returns>un objeto del tipo IDataReader con el resultado de la consulta</returns>
        //public IDataAdapter ejecutarQueryAdapter(string consulta)
        //{
        //    try
        //    {
        //        this.oHanaConnection.Open();
        //        this.oHanaReader = null;
        //        this.oHanaCommand = new HanaCommand(consulta, this.oHanaConnection);
        //        if (this.oHanaAdapter == null) oHanaAdapter = new HanaDataAdapter();
        //        else
        //        {
        //            this.oHanaAdapter = null;
        //            oHanaAdapter = new HanaDataAdapter();
        //        }
        //        this.oHanaAdapter.SelectCommand = this.oHanaCommand;
        //        this.oHanaConnection.Close();
        //        return this.oHanaAdapter;
        //    }
        //    catch (Exception ex)
        //    {
        //        this.oHanaConnection.Close();
        //        throw ex;
        //    }
        //}

        ///// <summary>
        ///// metodo encargado de ejecutar una instruccion a la base de datos
        ///// </summary>
        ///// <param name="instruccion">update,delete o insert a realizar</param>
        ///// <returns>la cantidad de lineas afectas por la instruccion</returns>
        //public void ejecutarInstruccion(string instruccion)
        //{
        //    int retorno=0;
        //    try
        //    {
        //        this.oHanaConnection.Open();
        //        this.oHanaCommand = new HanaCommand(instruccion, this.oHanaConnection);
        //        this.oHanaCommand.Prepare();
        //        retorno = this.oHanaCommand.ExecuteNonQuery();
        //    }
        //    catch (Exception ex)
        //    {
        //        //retorno = -1;
        //        throw ex;
        //    }
        //    finally
        //    {
        //        this.oHanaConnection.Close();
        //    }
        //    //return retorno;
        //}

        ///// <summary>
        ///// Metodo para comprobar que se puede establecer una conexion a la BD
        ///// </summary>
        //public void probarConexion()
        //{
        //    try
        //    {
        //        this.oHanaConnection.Open();
        //        this.oHanaConnection.Close();
        //    }
        //    catch (Exception ex)
        //    {
        //        this.oHanaConnection.Close();
        //        this.oHanaConnection.Dispose();
        //        throw ex;
        //    }
        //}

        //public void probarConexionSql()
        //{
        //    try
        //    {
        //        this.oConnection.Open();
        //        this.oConnection.Close();
        //    }
        //    catch (Exception ex)
        //    {
        //        this.oConnection.Close();
        //        this.oConnection.Dispose();
        //        throw ex;
        //    }
        //}

        //public void cerrarConexion()
        //{
        //    if (this.oHanaConnection.State == ConnectionState.Open)
        //    {
        //        this.oHanaConnection.Close();
        //        this.oHanaConnection.Dispose();
        //    }
        //}

        //public void cerrarConexionSql()
        //{
        //    if (this.oConnection.State == ConnectionState.Open)
        //    {
        //        this.oConnection.Close();
        //        this.oConnection.Dispose();
        //    }
        //}

        //public static void ToggleConnectionStringProtection(bool protect)
        //{
        //    // Define the Dpapi provider name.
        //    string strProvider = "DataProtectionConfigurationProvider";
        //    // string strProvider = "RSAProtectedConfigurationProvider";

        //    Configuration oConfiguration = null;
        //    ConnectionStringsSection oSection = null;
        //    try
        //    {
        //        // Open the configuration file and retrieve the connectionStrings section.
        //        oConfiguration = ConfigurationManager.OpenExeConfiguration(ConfigurationUserLevel.None);

        //        if (oConfiguration != null)
        //        {
        //            bool blnChanged = false;
        //            oSection = oConfiguration.GetSection("connectionStrings") as System.Configuration.ConnectionStringsSection;

        //            if (oSection != null)
        //            {
        //                if ((!(oSection.ElementInformation.IsLocked)) && (!(oSection.SectionInformation.IsLocked)))
        //                {
        //                    if (protect)
        //                    {
        //                        if (!(oSection.SectionInformation.IsProtected))
        //                        {
        //                            blnChanged = true;
        //                            // Encrypt the section.
        //                            oSection.SectionInformation.ProtectSection(strProvider);
        //                        }
        //                    }
        //                    else
        //                    {
        //                        if (oSection.SectionInformation.IsProtected)
        //                        {
        //                            blnChanged = true;
        //                            // Remove encryption.
        //                            oSection.SectionInformation.UnprotectSection();
        //                        }
        //                    }
        //                }

        //                if (blnChanged)
        //                {
        //                    // Indicates whether the associated configuration section will be saved even if it has not been modified.
        //                    oSection.SectionInformation.ForceSave = true;
        //                    // Save the current configuration.
        //                    oConfiguration.Save(ConfigurationSaveMode.Full);
        //                }
        //            }
        //        }
        //    }
        //    catch (System.Exception ex)
        //    {
        //        throw (ex);
        //    }
        //    finally
        //    {
        //    }
        //}
        //#endregion
    }
}
