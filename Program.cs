using System;
using System.Reflection;
using System.Threading.Tasks;
using D365.OnPrem.McpServer.Crm;
using D365.OnPrem.McpServer.Json;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Hosting;
using Microsoft.Extensions.Logging;
using ModelContextProtocol.Protocol;

namespace D365.OnPrem.McpServer
{
    internal static class Program
    {
        private const string Instructions =
@"Tools for customizing an on-premises Dynamics 365 / Dataverse organization through the Organization Service SDK.

Workflow tips:
- Call connection_info first to confirm the target organization (and connect to switch orgs).
- Curated tools cover common customization tasks (solutions, publishers, entities, attributes, relationships, option sets, forms, views, web resources, publish, import/export, dependencies).
- ANY other SDK message (about 390, e.g. InsertStatusValue, CreateEntityKey, RetrieveEntityChanges, AddPrivilegesRole, custom actions) can be run with execute_sdk_message.
  Use list_sdk_messages to discover and describe_sdk_message to get the exact parameter JSON shape BEFORE calling execute_sdk_message; use describe_sdk_type for nested types.
- Metadata changes are not visible in the UI until published: use publish_customizations (preferred, per entity) or publish_all_customizations.
- Always pass solutionUniqueName (or rely on the configured default solution) so new components land in the right unmanaged solution.
- Schema names must include the publisher prefix (see list_publishers).

JSON conventions:
- Labels: a plain string (base language) or {""Labels"":{""1033"":""English"",""1025"":""Arabic""}}.
- EntityReference: ""entity:guid"" or {""LogicalName"":""account"",""Id"":""guid""}. OptionSetValue/Money: plain numbers.
- Polymorphic metadata (AttributeMetadata, RelationshipMetadata...): add ""$type"", e.g. {""$type"":""StringAttributeMetadata"",...}.
- Binary (byte[]): base64, or a local file path / {""$file"":""C:\\path""}. Large binary outputs are written to files.
- Destructive tools (delete_*) cannot be undone; check get_dependencies first.";

        private static async Task<int> Main(string[] args)
        {
            try
            {
                var builder = Host.CreateApplicationBuilder(args);
                builder.Logging.ClearProviders();
                builder.Logging.AddConsole(o => o.LogToStandardErrorThreshold = LogLevel.Trace);
                builder.Logging.SetMinimumLevel(LogLevel.Warning);

                builder.Services.AddSingleton(_ => CrmSettings.FromEnvironment());
                builder.Services.AddSingleton<CrmConnection>();
                builder.Services.AddSingleton<SdkJson>();

                builder.Services
                    .AddMcpServer(o =>
                    {
                        o.ServerInfo = new Implementation
                        {
                            Name = "d365-crm-onprem",
                            Title = "Dynamics 365 CRM (on-premises)",
                            Version = Assembly.GetExecutingAssembly().GetName().Version.ToString()
                        };
                        o.ServerInstructions = Instructions;
                    })
                    .WithStdioServerTransport()
                    .WithToolsFromAssembly();

                await builder.Build().RunAsync().ConfigureAwait(false);
                return 0;
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine(ex);
                return 1;
            }
        }
    }
}
