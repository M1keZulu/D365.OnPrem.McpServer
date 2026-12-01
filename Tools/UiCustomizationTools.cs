using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.IO;
using System.Linq;
using System.Text;
using D365.OnPrem.McpServer.Crm;
using D365.OnPrem.McpServer.Json;
using Microsoft.Crm.Sdk.Messages;
using Microsoft.Xrm.Sdk;
using Microsoft.Xrm.Sdk.Query;
using ModelContextProtocol.Server;
using Newtonsoft.Json.Linq;

namespace D365.OnPrem.McpServer.Tools
{
    /// <summary>Forms (systemform), views (savedquery) and web resources.</summary>
    [McpServerToolType]
    public sealed class UiCustomizationTools : CrmToolBase
    {
        public UiCustomizationTools(CrmConnection conn, SdkJson json) : base(conn, json) { }

        private static readonly Dictionary<int, string> FormTypes = new Dictionary<int, string>
        {
            [0] = "Dashboard", [1] = "AppointmentBook", [2] = "Main", [3] = "MiniCampaignBO", [4] = "Preview", [5] = "MobileExpress",
            [6] = "QuickView", [7] = "QuickCreate", [8] = "Dialog", [9] = "TaskFlowForm", [10] = "InteractionCentricDashboard",
            [11] = "Card", [12] = "MainInteractive", [100] = "Other", [101] = "MainBackup", [102] = "AppointmentBookBackup"
        };

        private static readonly Dictionary<int, string> ViewTypes = new Dictionary<int, string>
        {
            [0] = "Public", [1] = "AdvancedFind", [2] = "Associated", [4] = "QuickFind", [8] = "Reporting", [16] = "OfflineFilters",
            [64] = "Lookup", [128] = "SMAppointmentBookView", [256] = "OutlookFilters", [512] = "AddressBookFilters",
            [1024] = "MainApplicationView", [2048] = "SavedQueryTypeOther", [4096] = "InteractiveWorkflowView", [8192] = "OfflineTemplate",
            [16384] = "CustomDefinedView", [65536] = "ExportFieldTranslationsView", [131072] = "OutlookTemplate"
        };

        private static readonly Dictionary<string, int> WebResourceTypes = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase)
        {
            [".htm"] = 1, [".html"] = 1, [".css"] = 2, [".js"] = 3, [".xml"] = 4, [".png"] = 5, [".jpg"] = 6, [".jpeg"] = 6,
            [".gif"] = 7, [".xap"] = 8, [".xsl"] = 9, [".xslt"] = 9, [".ico"] = 10, [".svg"] = 11, [".resx"] = 12
        };

        private static readonly HashSet<int> TextWebResourceTypes = new HashSet<int> { 1, 2, 3, 4, 9, 11, 12 };

        // ---------------- Forms ----------------

        [McpServerTool(Name = "list_forms", ReadOnly = true, Idempotent = true)]
        [Description("List forms (systemform) of an entity, or dashboards when entityLogicalName is omitted and type=Dashboard.")]
        public string ListForms(
            [Description("Entity logical name (omit for dashboards).")] string entityLogicalName = null,
            [Description("Optional form type: Main, QuickCreate, QuickView, Card, Dashboard, MainInteractive, or a numeric code.")] string type = null)
        {
            return Run(() =>
            {
                var q = new QueryExpression("systemform") { ColumnSet = new ColumnSet("formid", "name", "type", "objecttypecode", "isdefault", "formactivationstate", "ismanaged", "description", "iscustomizable") };
                if (!string.IsNullOrWhiteSpace(entityLogicalName)) q.Criteria.AddCondition("objecttypecode", ConditionOperator.Equal, entityLogicalName.Trim().ToLowerInvariant());
                if (!string.IsNullOrWhiteSpace(type)) q.Criteria.AddCondition("type", ConditionOperator.Equal, ParseCode(type, FormTypes, "form type"));
                q.AddOrder("name", OrderType.Ascending);
                return Conn.RetrieveMultiple(q).Entities.Select(f => new JObject
                {
                    ["FormId"] = f.Id,
                    ["Name"] = f.GetAttributeValue<string>("name"),
                    ["Entity"] = f.GetAttributeValue<string>("objecttypecode"),
                    ["Type"] = Name(FormTypes, f.GetAttributeValue<OptionSetValue>("type")?.Value),
                    ["IsDefault"] = f.GetAttributeValue<bool?>("isdefault"),
                    ["Active"] = f.GetAttributeValue<OptionSetValue>("formactivationstate")?.Value == 1,
                    ["IsManaged"] = f.GetAttributeValue<bool?>("ismanaged"),
                    ["Description"] = f.GetAttributeValue<string>("description")
                }).ToList();
            });
        }

        [McpServerTool(Name = "get_form_xml", ReadOnly = true, Idempotent = true)]
        [Description("Get a form's FormXml (unpublished changes included). Optionally save it to a file for editing.")]
        public string GetFormXml(
            [Description("Form GUID, or 'entity/Form Name'.")] string form,
            [Description("Optional file path to write the FormXml to.")] string saveToFile = null)
        {
            return Run(() =>
            {
                var id = SolutionComponents.ResolveId(Conn, 60, form);
                var f = RetrieveUnpublished("systemform", id, "name", "objecttypecode", "type", "formxml");
                var xml = f.GetAttributeValue<string>("formxml");
                var result = new JObject { ["FormId"] = id, ["Name"] = f.GetAttributeValue<string>("name"), ["Entity"] = f.GetAttributeValue<string>("objecttypecode"), ["Type"] = Name(FormTypes, f.GetAttributeValue<OptionSetValue>("type")?.Value) };
                if (!string.IsNullOrWhiteSpace(saveToFile))
                {
                    var path = WriteText(saveToFile, xml);
                    result["File"] = path;
                    result["Length"] = xml?.Length ?? 0;
                }
                else result["FormXml"] = xml;
                return result;
            });
        }

        [McpServerTool(Name = "create_form")]
        [Description("Create a form (systemform) from FormXml.")]
        public string CreateForm(
            [Description("Entity logical name ('none' for dashboards).")] string entityLogicalName,
            [Description("Form name.")] string name,
            [Description("Form type: Main, QuickCreate, QuickView, Card, Dashboard, or numeric code.")] string type,
            [Description("FormXml content, or a path to a file containing it.")] string formXml,
            [Description("Description.")] string description = null,
            [Description("Solution unique name (defaults to D365_DEFAULT_SOLUTION).")] string solutionUniqueName = null,
            [Description("Publish the entity after creating.")] bool publish = false)
        {
            return Write("create_form", () =>
            {
                var entity = entityLogicalName.Trim().ToLowerInvariant();
                var form = new Entity("systemform")
                {
                    ["name"] = name,
                    ["objecttypecode"] = entity,
                    ["type"] = new OptionSetValue(ParseCode(type, FormTypes, "form type")),
                    ["formxml"] = ReadTextOrFile(formXml)
                };
                if (description != null) form["description"] = description;
                var id = Conn.Create(form, Conn.ResolveSolution(solutionUniqueName));
                if (publish) PublishEntityOrDashboard(entity, id);
                return new JObject { ["FormId"] = id, ["Published"] = publish };
            });
        }

        [McpServerTool(Name = "update_form")]
        [Description("Update a form's FormXml and/or name/description. Get the current XML with get_form_xml first.")]
        public string UpdateForm(
            [Description("Form GUID, or 'entity/Form Name'.")] string form,
            [Description("New FormXml content, or a path to a file containing it.")] string formXml = null,
            [Description("New name.")] string name = null,
            [Description("New description.")] string description = null,
            [Description("Set as active (true) or inactive (false).")] bool? active = null,
            [Description("Solution unique name (defaults to D365_DEFAULT_SOLUTION); the form is added to it.")] string solutionUniqueName = null,
            [Description("Publish the entity after updating.")] bool publish = true)
        {
            return Write("update_form", () =>
            {
                var id = SolutionComponents.ResolveId(Conn, 60, form);
                var update = new Entity("systemform", id);
                if (formXml != null) update["formxml"] = ReadTextOrFile(formXml);
                if (name != null) update["name"] = name;
                if (description != null) update["description"] = description;
                if (active.HasValue) update["formactivationstate"] = new OptionSetValue(active.Value ? 1 : 0);
                if (update.Attributes.Count == 0) throw new ArgumentException("Nothing to update.");
                var solution = Conn.ResolveSolution(solutionUniqueName);
                Conn.Update(update, solution);
                AddToSolution(solution, 60, id);
                var entity = Conn.Retrieve("systemform", id, new ColumnSet("objecttypecode")).GetAttributeValue<string>("objecttypecode");
                if (publish) PublishEntityOrDashboard(entity, id);
                return new JObject { ["Updated"] = id, ["Published"] = publish };
            });
        }

        // ---------------- Views ----------------

        [McpServerTool(Name = "list_views", ReadOnly = true, Idempotent = true)]
        [Description("List system views (savedquery) of an entity.")]
        public string ListViews(
            [Description("Entity logical name.")] string entityLogicalName,
            [Description("Optional view type: Public, AdvancedFind, Associated, QuickFind, Lookup, or numeric code.")] string type = null)
        {
            return Run(() =>
            {
                var q = new QueryExpression("savedquery") { ColumnSet = new ColumnSet("savedqueryid", "name", "querytype", "isdefault", "isquickfindquery", "ismanaged", "statecode", "description") };
                q.Criteria.AddCondition("returnedtypecode", ConditionOperator.Equal, entityLogicalName.Trim().ToLowerInvariant());
                if (!string.IsNullOrWhiteSpace(type)) q.Criteria.AddCondition("querytype", ConditionOperator.Equal, ParseCode(type, ViewTypes, "view type"));
                q.AddOrder("name", OrderType.Ascending);
                return Conn.RetrieveMultiple(q).Entities.Select(v => new JObject
                {
                    ["ViewId"] = v.Id,
                    ["Name"] = v.GetAttributeValue<string>("name"),
                    ["Type"] = Name(ViewTypes, v.GetAttributeValue<int?>("querytype")),
                    ["IsDefault"] = v.GetAttributeValue<bool?>("isdefault"),
                    ["IsManaged"] = v.GetAttributeValue<bool?>("ismanaged"),
                    ["Active"] = v.GetAttributeValue<OptionSetValue>("statecode")?.Value == 0,
                    ["Description"] = v.GetAttributeValue<string>("description")
                }).ToList();
            });
        }

        [McpServerTool(Name = "get_view", ReadOnly = true, Idempotent = true)]
        [Description("Get a view's FetchXml and LayoutXml.")]
        public string GetView([Description("View GUID, or 'entity/View Name'.")] string view)
        {
            return Run(() =>
            {
                var id = SolutionComponents.ResolveId(Conn, 26, view);
                var v = RetrieveUnpublished("savedquery", id, "name", "returnedtypecode", "querytype", "isdefault", "fetchxml", "layoutxml", "description");
                return new JObject
                {
                    ["ViewId"] = id,
                    ["Name"] = v.GetAttributeValue<string>("name"),
                    ["Entity"] = v.GetAttributeValue<string>("returnedtypecode"),
                    ["Type"] = Name(ViewTypes, v.GetAttributeValue<int?>("querytype")),
                    ["IsDefault"] = v.GetAttributeValue<bool?>("isdefault"),
                    ["Description"] = v.GetAttributeValue<string>("description"),
                    ["FetchXml"] = v.GetAttributeValue<string>("fetchxml"),
                    ["LayoutXml"] = v.GetAttributeValue<string>("layoutxml")
                };
            });
        }

        [McpServerTool(Name = "create_view")]
        [Description("Create a system view (savedquery). LayoutXml example: <grid name='resultset' object='{otc}' jump='name' select='1' icon='1' preview='1'>" +
                     "<row name='result' id='{entity}id'><cell name='name' width='300'/></row></grid>.")]
        public string CreateView(
            [Description("Entity logical name.")] string entityLogicalName,
            [Description("View name.")] string name,
            [Description("FetchXml query.")] string fetchXml,
            [Description("LayoutXml (grid columns).")] string layoutXml,
            [Description("View type: Public (default), AdvancedFind, Associated, QuickFind, Lookup or numeric code.")] string type = "Public",
            [Description("Description.")] string description = null,
            [Description("Solution unique name (defaults to D365_DEFAULT_SOLUTION).")] string solutionUniqueName = null,
            [Description("Publish the entity after creating.")] bool publish = false)
        {
            return Write("create_view", () =>
            {
                var entity = entityLogicalName.Trim().ToLowerInvariant();
                var view = new Entity("savedquery")
                {
                    ["name"] = name,
                    ["returnedtypecode"] = entity,
                    ["querytype"] = ParseCode(type, ViewTypes, "view type"),
                    ["fetchxml"] = ReadTextOrFile(fetchXml),
                    ["layoutxml"] = ReadTextOrFile(layoutXml)
                };
                if (description != null) view["description"] = description;
                var id = Conn.Create(view, Conn.ResolveSolution(solutionUniqueName));
                if (publish) PublishEntityOrDashboard(entity, null);
                return new JObject { ["ViewId"] = id, ["Published"] = publish };
            });
        }

        [McpServerTool(Name = "update_view")]
        [Description("Update a system view's FetchXml, LayoutXml, name or description.")]
        public string UpdateView(
            [Description("View GUID, or 'entity/View Name'.")] string view,
            [Description("New FetchXml.")] string fetchXml = null,
            [Description("New LayoutXml.")] string layoutXml = null,
            [Description("New name.")] string name = null,
            [Description("New description.")] string description = null,
            [Description("Make this the default view.")] bool? isDefault = null,
            [Description("Solution unique name (defaults to D365_DEFAULT_SOLUTION); the view is added to it.")] string solutionUniqueName = null,
            [Description("Publish the entity after updating.")] bool publish = true)
        {
            return Write("update_view", () =>
            {
                var id = SolutionComponents.ResolveId(Conn, 26, view);
                var update = new Entity("savedquery", id);
                if (fetchXml != null) update["fetchxml"] = ReadTextOrFile(fetchXml);
                if (layoutXml != null) update["layoutxml"] = ReadTextOrFile(layoutXml);
                if (name != null) update["name"] = name;
                if (description != null) update["description"] = description;
                if (isDefault.HasValue) update["isdefault"] = isDefault.Value;
                if (update.Attributes.Count == 0) throw new ArgumentException("Nothing to update.");
                var solution = Conn.ResolveSolution(solutionUniqueName);
                Conn.Update(update, solution);
                AddToSolution(solution, 26, id);
                var entity = Conn.Retrieve("savedquery", id, new ColumnSet("returnedtypecode")).GetAttributeValue<string>("returnedtypecode");
                if (publish) PublishEntityOrDashboard(entity, null);
                return new JObject { ["Updated"] = id, ["Published"] = publish };
            });
        }

        // ---------------- Web resources ----------------

        [McpServerTool(Name = "list_web_resources", ReadOnly = true, Idempotent = true)]
        [Description("List web resources (without content).")]
        public string ListWebResources(
            [Description("Optional name substring filter, e.g. 'new_/js/'.")] string filter = null,
            [Description("Only unmanaged/customizable (non-hidden) resources.")] bool customOnly = true)
        {
            return Run(() =>
            {
                var q = new QueryExpression("webresource") { ColumnSet = new ColumnSet("webresourceid", "name", "displayname", "webresourcetype", "ismanaged", "modifiedon") };
                if (!string.IsNullOrWhiteSpace(filter)) q.Criteria.AddCondition("name", ConditionOperator.Like, "%" + filter.Trim() + "%");
                if (customOnly) q.Criteria.AddCondition("ishidden", ConditionOperator.Equal, false);
                q.AddOrder("name", OrderType.Ascending);
                return RetrieveAll(q).Select(w => new JObject
                {
                    ["Id"] = w.Id,
                    ["Name"] = w.GetAttributeValue<string>("name"),
                    ["DisplayName"] = w.GetAttributeValue<string>("displayname"),
                    ["Type"] = w.GetAttributeValue<OptionSetValue>("webresourcetype")?.Value,
                    ["IsManaged"] = w.GetAttributeValue<bool?>("ismanaged"),
                    ["ModifiedOn"] = w.GetAttributeValue<DateTime?>("modifiedon")
                }).ToList();
            });
        }

        [McpServerTool(Name = "get_web_resource", ReadOnly = true, Idempotent = true)]
        [Description("Get a web resource's content (latest, including unpublished). Text resources are returned decoded unless saveToFile is set.")]
        public string GetWebResource(
            [Description("Web resource name or GUID.")] string webResource,
            [Description("Optional file path to save the content to.")] string saveToFile = null)
        {
            return Run(() =>
            {
                var id = SolutionComponents.ResolveId(Conn, 61, webResource);
                var w = RetrieveUnpublished("webresource", id, "name", "displayname", "webresourcetype", "content");
                var type = w.GetAttributeValue<OptionSetValue>("webresourcetype")?.Value ?? 0;
                var bytes = Convert.FromBase64String(w.GetAttributeValue<string>("content") ?? string.Empty);
                var result = new JObject { ["Id"] = id, ["Name"] = w.GetAttributeValue<string>("name"), ["DisplayName"] = w.GetAttributeValue<string>("displayname"), ["Type"] = type, ["Bytes"] = bytes.Length };
                if (!string.IsNullOrWhiteSpace(saveToFile))
                {
                    var path = FullPath(saveToFile);
                    Directory.CreateDirectory(Path.GetDirectoryName(path));
                    File.WriteAllBytes(path, bytes);
                    result["File"] = path;
                }
                else if (TextWebResourceTypes.Contains(type)) result["Content"] = DecodeText(bytes);
                else result["File"] = Json.SaveBinary(bytes, Path.GetFileName(w.GetAttributeValue<string>("name")));
                return result;
            });
        }

        [McpServerTool(Name = "upsert_web_resource")]
        [Description("Create or update a web resource from a local file or inline text content, add it to the solution and optionally publish.")]
        public string UpsertWebResource(
            [Description("Web resource name including publisher prefix, e.g. 'new_/js/loanapplication.js'.")] string name,
            [Description("Local file path with the content.")] string filePath = null,
            [Description("Inline text content (alternative to filePath).")] string content = null,
            [Description("Display name (defaults to the name).")] string displayName = null,
            [Description("Type code (1 HTML, 2 CSS, 3 JS, 4 XML, 5 PNG, 6 JPG, 7 GIF, 8 XAP, 9 XSL, 10 ICO, 11 SVG, 12 RESX). Inferred from the extension when omitted.")] int? type = null,
            [Description("Description.")] string description = null,
            [Description("Solution unique name (defaults to D365_DEFAULT_SOLUTION).")] string solutionUniqueName = null,
            [Description("Publish after saving.")] bool publish = true)
        {
            return Write("upsert_web_resource", () =>
            {
                byte[] bytes;
                if (!string.IsNullOrWhiteSpace(filePath)) bytes = File.ReadAllBytes(FullPath(filePath));
                else if (content != null) bytes = new UTF8Encoding(false).GetBytes(content);
                else throw new ArgumentException("Provide filePath or content.");
                var solution = Conn.ResolveSolution(solutionUniqueName);
                var result = Upsert(name.Trim(), bytes, displayName, type ?? InferType(name, filePath), description, solution);
                if (publish) Publish(new[] { (Guid)result["Id"] });
                result["Published"] = publish;
                return result;
            });
        }

        [McpServerTool(Name = "upsert_web_resources_from_folder")]
        [Description("Bulk create/update web resources from a local folder. Each file's relative path is appended to namePrefix, e.g. folder 'webresources' + prefix 'new_/' -> 'new_/js/app.js'.")]
        public string UpsertWebResourcesFromFolder(
            [Description("Local folder path.")] string folder,
            [Description("Name prefix including publisher prefix, e.g. 'new_/'.")] string namePrefix,
            [Description("File search pattern, e.g. '*.js'. Default all supported types.")] string searchPattern = "*",
            [Description("Include subfolders.")] bool recursive = true,
            [Description("Only upload files whose content differs from the server.")] bool onlyChanged = true,
            [Description("Solution unique name (defaults to D365_DEFAULT_SOLUTION).")] string solutionUniqueName = null,
            [Description("Publish after saving.")] bool publish = true)
        {
            return Write("upsert_web_resources_from_folder", () =>
            {
                var root = FullPath(folder);
                if (!Directory.Exists(root)) throw new ArgumentException($"Folder '{root}' not found.");
                var solution = Conn.ResolveSolution(solutionUniqueName);
                var results = new JArray();
                var changed = new List<Guid>();
                foreach (var file in Directory.EnumerateFiles(root, searchPattern ?? "*", recursive ? SearchOption.AllDirectories : SearchOption.TopDirectoryOnly).OrderBy(f => f))
                {
                    if (!WebResourceTypes.ContainsKey(Path.GetExtension(file))) continue;
                    var relative = file.Substring(root.Length).TrimStart('\\', '/').Replace('\\', '/');
                    var name = (namePrefix ?? string.Empty) + relative;
                    var bytes = File.ReadAllBytes(file);
                    var r = Upsert(name, bytes, null, InferType(name, file), null, solution, onlyChanged);
                    results.Add(r);
                    if ((string)r["Action"] != "Unchanged") changed.Add((Guid)r["Id"]);
                }
                if (publish && changed.Count > 0) Publish(changed);
                return new JObject { ["Processed"] = results.Count, ["Changed"] = changed.Count, ["Published"] = publish && changed.Count > 0, ["Items"] = results };
            });
        }

        [McpServerTool(Name = "delete_web_resource", Destructive = true)]
        [Description("Delete a web resource. Check get_dependencies kind=ForDelete first.")]
        public string DeleteWebResource([Description("Web resource name or GUID.")] string webResource)
        {
            return Write("delete_web_resource", () =>
            {
                var id = SolutionComponents.ResolveId(Conn, 61, webResource);
                Conn.Delete("webresource", id);
                return new JObject { ["Deleted"] = id };
            });
        }

        // ---------------- helpers ----------------

        private JObject Upsert(string name, byte[] bytes, string displayName, int type, string description, string solution, bool onlyChanged = false)
        {
            var q = new QueryExpression("webresource") { ColumnSet = new ColumnSet("webresourceid", "content"), TopCount = 1 };
            q.Criteria.AddCondition("name", ConditionOperator.Equal, name);
            var existing = Conn.RetrieveMultiple(q).Entities.FirstOrDefault();
            var content = Convert.ToBase64String(bytes);
            if (existing != null)
            {
                if (onlyChanged && existing.GetAttributeValue<string>("content") == content)
                {
                    AddToSolution(solution, 61, existing.Id);
                    return new JObject { ["Name"] = name, ["Id"] = existing.Id, ["Action"] = "Unchanged" };
                }
                var update = new Entity("webresource", existing.Id) { ["content"] = content };
                if (displayName != null) update["displayname"] = displayName;
                if (description != null) update["description"] = description;
                Conn.Update(update, solution);
                AddToSolution(solution, 61, existing.Id);
                return new JObject { ["Name"] = name, ["Id"] = existing.Id, ["Action"] = "Updated", ["Bytes"] = bytes.Length };
            }
            var wr = new Entity("webresource")
            {
                ["name"] = name,
                ["displayname"] = displayName ?? name,
                ["webresourcetype"] = new OptionSetValue(type),
                ["content"] = content
            };
            if (description != null) wr["description"] = description;
            var id = Conn.Create(wr, solution);
            return new JObject { ["Name"] = name, ["Id"] = id, ["Action"] = "Created", ["Bytes"] = bytes.Length };
        }

        private void Publish(IEnumerable<Guid> webResourceIds)
        {
            var xml = PublishXmlBuilder.Build(Conn, null, webResourceIds.Select(i => i.ToString()).ToArray(), null, null, null, null);
            Conn.Execute(new PublishXmlRequest { ParameterXml = xml });
        }

        private void PublishEntityOrDashboard(string entity, Guid? formId)
        {
            string xml = string.IsNullOrEmpty(entity) || entity == "none"
                ? (formId.HasValue ? PublishXmlBuilder.Build(Conn, null, null, null, new[] { formId.Value.ToString() }, null, null) : null)
                : PublishXmlBuilder.Build(Conn, new[] { entity }, null, null, null, null, null);
            if (xml != null) Conn.Execute(new PublishXmlRequest { ParameterXml = xml });
            if (!string.IsNullOrEmpty(entity)) Conn.InvalidateMetadata(entity);
        }

        private void AddToSolution(string solution, int componentType, Guid id)
        {
            if (string.IsNullOrEmpty(solution)) return;
            Conn.Execute(new AddSolutionComponentRequest { SolutionUniqueName = solution, ComponentType = componentType, ComponentId = id, AddRequiredComponents = false });
        }

        /// <summary>Retrieves the latest (unpublished) version of a customization record, falling back to the published one.</summary>
        private Entity RetrieveUnpublished(string entity, Guid id, params string[] columns)
        {
            try
            {
                var resp = Conn.Execute<RetrieveUnpublishedResponse>(new RetrieveUnpublishedRequest { Target = new EntityReference(entity, id), ColumnSet = new ColumnSet(columns) });
                return resp.Entity;
            }
            catch
            {
                return Conn.Retrieve(entity, id, new ColumnSet(columns));
            }
        }

        private List<Entity> RetrieveAll(QueryExpression q)
        {
            var all = new List<Entity>();
            q.PageInfo = new PagingInfo { Count = 5000, PageNumber = 1 };
            while (true)
            {
                var page = Conn.RetrieveMultiple(q);
                all.AddRange(page.Entities);
                if (!page.MoreRecords) break;
                q.PageInfo.PageNumber++;
                q.PageInfo.PagingCookie = page.PagingCookie;
            }
            return all;
        }

        private static int InferType(string name, string filePath)
        {
            var ext = Path.GetExtension(filePath ?? name);
            if (!string.IsNullOrEmpty(ext) && WebResourceTypes.TryGetValue(ext, out var t)) return t;
            ext = Path.GetExtension(name);
            if (!string.IsNullOrEmpty(ext) && WebResourceTypes.TryGetValue(ext, out t)) return t;
            throw new ArgumentException($"Cannot infer web resource type for '{name}'; pass 'type'.");
        }

        private static int ParseCode(string value, Dictionary<int, string> map, string what)
        {
            if (int.TryParse(value, out var code)) return code;
            var match = map.FirstOrDefault(kv => kv.Value.Equals(value.Trim(), StringComparison.OrdinalIgnoreCase));
            if (match.Value == null) throw new ArgumentException($"Unknown {what} '{value}'. Valid: {string.Join(", ", map.Values)}.");
            return match.Key;
        }

        private static string Name(Dictionary<int, string> map, int? code) =>
            code == null ? null : map.TryGetValue(code.Value, out var n) ? n : code.Value.ToString();

        private static string ReadTextOrFile(string value)
        {
            if (value == null) return null;
            var trimmed = value.Trim();
            if (!trimmed.StartsWith("<") && trimmed.Length < 260)
            {
                var path = FullPath(trimmed);
                if (File.Exists(path)) return File.ReadAllText(path);
            }
            return value;
        }

        private static string WriteText(string file, string text)
        {
            var path = FullPath(file);
            Directory.CreateDirectory(Path.GetDirectoryName(path));
            File.WriteAllText(path, text ?? string.Empty, new UTF8Encoding(false));
            return path;
        }

        private static string DecodeText(byte[] bytes)
        {
            var text = Encoding.UTF8.GetString(bytes);
            return text.Length > 0 && text[0] == '\uFEFF' ? text.Substring(1) : text;
        }

        private static string FullPath(string path) => Path.GetFullPath(Environment.ExpandEnvironmentVariables(path.Trim().Trim('"')));
    }
}
