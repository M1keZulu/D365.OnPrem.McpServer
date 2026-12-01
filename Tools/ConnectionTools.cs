using System.ComponentModel;
using D365.OnPrem.McpServer.Crm;
using D365.OnPrem.McpServer.Json;
using Microsoft.Crm.Sdk.Messages;
using Microsoft.Xrm.Sdk.Query;
using ModelContextProtocol.Server;
using Newtonsoft.Json.Linq;

namespace D365.OnPrem.McpServer.Tools
{
    [McpServerToolType]
    public sealed class ConnectionTools : CrmToolBase
    {
        public ConnectionTools(CrmConnection conn, SdkJson json) : base(conn, json) { }

        [McpServerTool(Name = "connect", Idempotent = true, OpenWorld = true)]
        [Description("Connect (or reconnect) to an on-premises Dynamics 365 CRM organization with username/password. " +
                     "Any argument omitted falls back to the server's environment configuration (D365_* variables). " +
                     "Prefer configuring the password via D365_PASSWORD rather than passing it here.")]
        public string Connect(
            [Description("Organization URL, e.g. https://crm.contoso.local/OrgName or https://org.contoso.com (IFD).")] string url = null,
            [Description("User name: 'user', 'DOMAIN\\user' or 'user@domain'.")] string username = null,
            [Description("Password. Omit to use D365_PASSWORD.")] string password = null,
            [Description("Windows domain (AD auth).")] string domain = null,
            [Description("AD (Windows/NTLM/Kerberos, default), IFD (claims-based internet-facing) or Claims.")] string authType = null,
            [Description("Optional ADFS home realm URI (IFD/Claims).")] string homeRealmUri = null,
            [Description("Full XrmTooling connection string; overrides all other arguments.")] string connectionString = null)
        {
            return Run(() =>
            {
                var current = Conn.Settings;
                var settings = new CrmSettings
                {
                    ConnectionString = connectionString,
                    Url = url ?? current.Url,
                    Username = username ?? current.Username,
                    Password = password ?? current.Password,
                    Domain = domain ?? (username != null ? null : current.Domain),
                    AuthType = authType ?? current.AuthType,
                    HomeRealmUri = homeRealmUri ?? current.HomeRealmUri,
                    TimeoutMinutes = current.TimeoutMinutes,
                    ReadOnly = current.ReadOnly,
                    IgnoreSslErrors = current.IgnoreSslErrors,
                    DefaultSolution = current.DefaultSolution,
                    LanguageCode = current.LanguageCode,
                    OutputDirectory = current.OutputDirectory
                };
                Conn.Connect(settings);
                return Info();
            });
        }

        [McpServerTool(Name = "connection_info", ReadOnly = true, Idempotent = true)]
        [Description("Show the connected organization, CRM version, current user (WhoAmI), base language and server mode (read-only, default solution).")]
        public string ConnectionInfo() => Run(Info);

        private JObject Info()
        {
            var client = Conn.Client;
            var who = Conn.Execute<WhoAmIResponse>(new WhoAmIRequest());
            string userName = null;
            try { userName = Conn.Retrieve("systemuser", who.UserId, new ColumnSet("fullname", "domainname")).GetAttributeValue<string>("domainname"); }
            catch { /* ignore */ }
            return new JObject
            {
                ["Organization"] = client.ConnectedOrgFriendlyName,
                ["OrganizationUniqueName"] = client.ConnectedOrgUniqueName,
                ["OrganizationId"] = who.OrganizationId,
                ["Version"] = client.ConnectedOrgVersion?.ToString(),
                ["Url"] = client.CrmConnectOrgUriActual?.ToString(),
                ["UserId"] = who.UserId,
                ["User"] = userName,
                ["BusinessUnitId"] = who.BusinessUnitId,
                ["BaseLanguageCode"] = Conn.LanguageCode,
                ["ReadOnlyMode"] = Conn.ReadOnly,
                ["DefaultSolution"] = Conn.Settings.DefaultSolution,
                ["OutputDirectory"] = Conn.OutputDirectory
            };
        }
    }
}
