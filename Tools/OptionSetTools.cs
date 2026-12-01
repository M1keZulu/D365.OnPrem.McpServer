using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Globalization;
using System.Linq;
using System.Text.Json;
using D365.OnPrem.McpServer.Crm;
using D365.OnPrem.McpServer.Json;
using Microsoft.Xrm.Sdk;
using Microsoft.Xrm.Sdk.Messages;
using Microsoft.Xrm.Sdk.Metadata;
using Microsoft.Xrm.Sdk.Query;
using ModelContextProtocol.Server;
using Newtonsoft.Json.Linq;

namespace D365.OnPrem.McpServer.Tools
{
    [McpServerToolType]
    public sealed class OptionSetTools : CrmToolBase
    {
        public OptionSetTools(CrmConnection conn, SdkJson json) : base(conn, json) { }

        [McpServerTool(Name = "list_global_option_sets", ReadOnly = true, Idempotent = true)]
        [Description("List global option sets (choices) with their option count.")]
        public string ListGlobalOptionSets(
            [Description("Optional substring filter on name or display name.")] string filter = null,
            [Description("Only custom option sets.")] bool customOnly = false)
        {
            return Run(() =>
            {
                var resp = Conn.Execute<RetrieveAllOptionSetsResponse>(new RetrieveAllOptionSetsRequest { RetrieveAsIfPublished = true });
                var f = filter?.Trim();
                return resp.OptionSetMetadata
                    .Where(o => !customOnly || o.IsCustomOptionSet == true)
                    .Where(o => string.IsNullOrEmpty(f) || o.Name.IndexOf(f, StringComparison.OrdinalIgnoreCase) >= 0
                                || (MetadataTools.LabelText(o.DisplayName) ?? string.Empty).IndexOf(f, StringComparison.OrdinalIgnoreCase) >= 0)
                    .OrderBy(o => o.Name)
                    .Select(o => new JObject
                    {
                        ["Name"] = o.Name,
                        ["DisplayName"] = MetadataTools.LabelText(o.DisplayName),
                        ["Type"] = o.OptionSetType?.ToString(),
                        ["IsCustom"] = o.IsCustomOptionSet,
                        ["IsManaged"] = o.IsManaged,
                        ["MetadataId"] = o.MetadataId,
                        ["OptionCount"] = (o as OptionSetMetadata)?.Options.Count ?? 2
                    }).ToList();
            });
        }

        [McpServerTool(Name = "get_option_set", ReadOnly = true, Idempotent = true)]
        [Description("Get options (value, labels in all languages, description, color) of a global option set, or of a local option set on an entity attribute " +
                     "(Picklist, MultiSelectPicklist, Status, State, Boolean).")]
        public string GetOptionSet(
            [Description("Global option set name. Omit when using entityLogicalName + attributeLogicalName.")] string optionSetName = null,
            [Description("Entity logical name (local option set).")] string entityLogicalName = null,
            [Description("Attribute logical name (local option set).")] string attributeLogicalName = null)
        {
            return Run(() =>
            {
                OptionSetMetadataBase set;
                if (!string.IsNullOrWhiteSpace(optionSetName))
                {
                    set = Conn.Execute<RetrieveOptionSetResponse>(new RetrieveOptionSetRequest { Name = optionSetName.Trim(), RetrieveAsIfPublished = true }).OptionSetMetadata;
                }
                else
                {
                    if (string.IsNullOrWhiteSpace(entityLogicalName) || string.IsNullOrWhiteSpace(attributeLogicalName))
                        throw new ArgumentException("Provide optionSetName, or entityLogicalName and attributeLogicalName.");
                    var attr = Conn.Execute<RetrieveAttributeResponse>(new RetrieveAttributeRequest
                    {
                        EntityLogicalName = entityLogicalName.Trim().ToLowerInvariant(),
                        LogicalName = attributeLogicalName.Trim().ToLowerInvariant(),
                        RetrieveAsIfPublished = true
                    }).AttributeMetadata;
                    set = attr is EnumAttributeMetadata en ? (OptionSetMetadataBase)en.OptionSet
                        : attr is BooleanAttributeMetadata b ? b.OptionSet
                        : throw new ArgumentException($"Attribute '{attr.LogicalName}' ({attr.AttributeType}) has no option set.");
                }

                var result = new JObject
                {
                    ["Name"] = set.Name,
                    ["IsGlobal"] = set.IsGlobal,
                    ["Type"] = set.OptionSetType?.ToString(),
                    ["DisplayName"] = Json.ToJToken(set.DisplayName),
                    ["MetadataId"] = set.MetadataId
                };
                IEnumerable<OptionMetadata> options = set is OptionSetMetadata os ? os.Options
                    : set is BooleanOptionSetMetadata bs ? new[] { bs.FalseOption, bs.TrueOption }
                    : Enumerable.Empty<OptionMetadata>();
                result["Options"] = new JArray(options.Where(o => o != null).Select(o =>
                {
                    var j = new JObject
                    {
                        ["Value"] = o.Value,
                        ["Label"] = Json.ToJToken(o.Label),
                        ["Description"] = Json.ToJToken(o.Description)
                    };
                    var color = typeof(OptionMetadata).GetProperty("Color")?.GetValue(o) as string;
                    if (color != null) j["Color"] = color;
                    if (o is StatusOptionMetadata st) j["State"] = st.State;
                    if (o is StateOptionMetadata so) { j["DefaultStatus"] = so.DefaultStatus; j["InvariantName"] = so.InvariantName; }
                    return j;
                }));
                return result;
            });
        }

        [McpServerTool(Name = "create_global_option_set")]
        [Description("Create a global option set (choice). Use it from create_attribute via globalOptionSetName.")]
        public string CreateGlobalOptionSet(
            [Description("Option set name with publisher prefix, e.g. 'new_loanstatus'.")] string name,
            [Description("Display name.")] string displayName,
            [Description("Options: [\"Draft\",\"Submitted\"] or [{\"value\":100000000,\"label\":\"Draft\",\"labels\":{\"1025\":\"مسودة\"},\"description\":\"...\",\"color\":\"#0000ff\"}]. " +
                         "Missing values are assigned from the solution publisher's option value prefix.")] JsonElement options,
            [Description("Description.")] string description = null,
            [Description("Translations for displayName, e.g. {\"1025\":\"حالة القرض\"}.")] JsonElement? displayNameTranslations = null,
            [Description("Solution unique name (defaults to D365_DEFAULT_SOLUTION).")] string solutionUniqueName = null)
        {
            return Write("create_global_option_set", () =>
            {
                var solution = Conn.ResolveSolution(solutionUniqueName);
                var set = new OptionSetMetadata
                {
                    Name = name.Trim(),
                    DisplayName = Label(displayName, displayNameTranslations),
                    Description = Label(description ?? string.Empty),
                    IsGlobal = true,
                    OptionSetType = OptionSetType.Picklist
                };
                foreach (var o in ParseOptions(Json, options, () => OptionValueBase(Conn, solution))) set.Options.Add(o);
                if (set.Options.Count == 0) throw new ArgumentException("At least one option is required.");
                var resp = Conn.Execute<CreateOptionSetResponse>(new CreateOptionSetRequest { OptionSet = set, SolutionUniqueName = solution });
                return new JObject { ["OptionSetId"] = resp.OptionSetId, ["Name"] = set.Name, ["Values"] = new JArray(set.Options.Select(o => o.Value)) };
            });
        }

        [McpServerTool(Name = "update_global_option_set")]
        [Description("Update global option set properties (e.g. DisplayName, Description) as JSON. Use insert/update/delete_option_value for options.")]
        public string UpdateGlobalOptionSet(
            [Description("Option set name.")] string name,
            [Description("OptionSetMetadata properties to change (JSON), e.g. {\"DisplayName\":{\"Labels\":{\"1033\":\"Loan Status\",\"1025\":\"حالة القرض\"}}}.")] JsonElement properties,
            [Description("Merge labels with existing translations.")] bool mergeLabels = true,
            [Description("Solution unique name (defaults to D365_DEFAULT_SOLUTION).")] string solutionUniqueName = null)
        {
            return Write("update_global_option_set", () =>
            {
                var set = Conn.Execute<RetrieveOptionSetResponse>(new RetrieveOptionSetRequest { Name = name.Trim(), RetrieveAsIfPublished = true }).OptionSetMetadata;
                var changes = JsonArg.ToObject(properties, nameof(properties)) ?? throw new ArgumentException("properties is required.");
                changes.Remove("$type");
                changes.Remove("Options");
                Json.Populate(changes, set);
                if (set is OptionSetMetadata os) os.Options.Clear();
                Conn.Execute(new UpdateOptionSetRequest { OptionSet = set, MergeLabels = mergeLabels, SolutionUniqueName = Conn.ResolveSolution(solutionUniqueName) });
                return new JObject { ["Updated"] = set.Name };
            });
        }

        [McpServerTool(Name = "delete_global_option_set", Destructive = true)]
        [Description("Delete a global option set. It must not be used by any attribute.")]
        public string DeleteGlobalOptionSet([Description("Option set name.")] string name)
        {
            return Write("delete_global_option_set", () =>
            {
                Conn.Execute(new DeleteOptionSetRequest { Name = name.Trim() });
                return new JObject { ["Deleted"] = name };
            });
        }

        [McpServerTool(Name = "insert_option_value")]
        [Description("Add an option to a global option set or to a local option set (entity + attribute). For status reason (statuscode) options use execute_sdk_message InsertStatusValue.")]
        public string InsertOptionValue(
            [Description("Option label (base language).")] string label,
            [Description("Global option set name. Omit when using entity + attribute.")] string optionSetName = null,
            [Description("Entity logical name (local option set).")] string entityLogicalName = null,
            [Description("Attribute logical name (local option set).")] string attributeLogicalName = null,
            [Description("Option value. Omit to let the server assign one from the publisher prefix.")] int? value = null,
            [Description("Translations for label, e.g. {\"1025\":\"معتمد\"}.")] JsonElement? labelTranslations = null,
            [Description("Description.")] string description = null,
            [Description("Solution unique name (defaults to D365_DEFAULT_SOLUTION).")] string solutionUniqueName = null)
        {
            return Write("insert_option_value", () =>
            {
                var req = new InsertOptionValueRequest
                {
                    Label = Label(label, labelTranslations),
                    Description = description == null ? null : Label(description),
                    Value = value,
                    SolutionUniqueName = Conn.ResolveSolution(solutionUniqueName)
                };
                Target(req, optionSetName, entityLogicalName, attributeLogicalName);
                var resp = Conn.Execute<InsertOptionValueResponse>(req);
                return new JObject { ["NewOptionValue"] = resp.NewOptionValue, ["Note"] = "Publish to apply." };
            });
        }

        [McpServerTool(Name = "update_option_value")]
        [Description("Change the label/description of an existing option (global or local option set).")]
        public string UpdateOptionValue(
            [Description("Option value to update.")] int value,
            [Description("New label (base language). Omit to keep.")] string label = null,
            [Description("Global option set name. Omit when using entity + attribute.")] string optionSetName = null,
            [Description("Entity logical name (local option set).")] string entityLogicalName = null,
            [Description("Attribute logical name (local option set).")] string attributeLogicalName = null,
            [Description("Translations for label, e.g. {\"1025\":\"معتمد\"}.")] JsonElement? labelTranslations = null,
            [Description("New description.")] string description = null,
            [Description("Merge labels with existing translations.")] bool mergeLabels = true,
            [Description("Solution unique name (defaults to D365_DEFAULT_SOLUTION).")] string solutionUniqueName = null)
        {
            return Write("update_option_value", () =>
            {
                var req = new UpdateOptionValueRequest
                {
                    Value = value,
                    Label = Label(label, labelTranslations),
                    Description = description == null ? null : Label(description),
                    MergeLabels = mergeLabels,
                    SolutionUniqueName = Conn.ResolveSolution(solutionUniqueName)
                };
                Target(req, optionSetName, entityLogicalName, attributeLogicalName);
                Conn.Execute(req);
                return new JObject { ["Updated"] = value, ["Note"] = "Publish to apply." };
            });
        }

        [McpServerTool(Name = "delete_option_value", Destructive = true)]
        [Description("Delete an option from a global or local option set. Records using the value keep an orphaned value.")]
        public string DeleteOptionValue(
            [Description("Option value to delete.")] int value,
            [Description("Global option set name. Omit when using entity + attribute.")] string optionSetName = null,
            [Description("Entity logical name (local option set).")] string entityLogicalName = null,
            [Description("Attribute logical name (local option set).")] string attributeLogicalName = null,
            [Description("Solution unique name (defaults to D365_DEFAULT_SOLUTION).")] string solutionUniqueName = null)
        {
            return Write("delete_option_value", () =>
            {
                var req = new DeleteOptionValueRequest { Value = value, SolutionUniqueName = Conn.ResolveSolution(solutionUniqueName) };
                Target(req, optionSetName, entityLogicalName, attributeLogicalName);
                Conn.Execute(req);
                return new JObject { ["Deleted"] = value };
            });
        }

        [McpServerTool(Name = "order_options")]
        [Description("Set the display order of options in a global or local option set. Provide all option values in the desired order.")]
        public string OrderOptions(
            [Description("Option values in display order, e.g. [100000002,100000000,100000001].")] int[] values,
            [Description("Global option set name. Omit when using entity + attribute.")] string optionSetName = null,
            [Description("Entity logical name (local option set).")] string entityLogicalName = null,
            [Description("Attribute logical name (local option set).")] string attributeLogicalName = null,
            [Description("Solution unique name (defaults to D365_DEFAULT_SOLUTION).")] string solutionUniqueName = null)
        {
            return Write("order_options", () =>
            {
                var req = new OrderOptionRequest { Values = values, SolutionUniqueName = Conn.ResolveSolution(solutionUniqueName) };
                Target(req, optionSetName, entityLogicalName, attributeLogicalName);
                Conn.Execute(req);
                return new JObject { ["Ordered"] = new JArray(values), ["Note"] = "Publish to apply." };
            });
        }

        // ---------------- helpers ----------------

        private static void Target(OrganizationRequest req, string optionSetName, string entity, string attribute)
        {
            if (!string.IsNullOrWhiteSpace(optionSetName))
            {
                req["OptionSetName"] = optionSetName.Trim();
                return;
            }
            if (string.IsNullOrWhiteSpace(entity) || string.IsNullOrWhiteSpace(attribute))
                throw new ArgumentException("Provide optionSetName (global) or entityLogicalName and attributeLogicalName (local).");
            req["EntityLogicalName"] = entity.Trim().ToLowerInvariant();
            req["AttributeLogicalName"] = attribute.Trim().ToLowerInvariant();
        }

        /// <summary>Base option value for a solution's publisher (CustomizationOptionValuePrefix * 10000).</summary>
        internal static int OptionValueBase(CrmConnection conn, string solutionUniqueName)
        {
            var q = new QueryExpression("solution") { ColumnSet = new ColumnSet("uniquename"), TopCount = 1 };
            q.Criteria.AddCondition("uniquename", ConditionOperator.Equal, string.IsNullOrWhiteSpace(solutionUniqueName) ? "Default" : solutionUniqueName);
            var link = q.AddLink("publisher", "publisherid", "publisherid");
            link.EntityAlias = "p";
            link.Columns = new ColumnSet("customizationoptionvalueprefix");
            var row = conn.RetrieveMultiple(q).Entities.FirstOrDefault();
            var prefix = (row?.GetAttributeValue<AliasedValue>("p.customizationoptionvalueprefix")?.Value as int?) ?? 10000;
            return prefix * 10000;
        }

        /// <summary>Parses options given as strings or objects {value,label,labels,description,color}.</summary>
        internal static List<OptionMetadata> ParseOptions(SdkJson json, JsonElement? options, Func<int> valueBase)
        {
            var token = JsonArg.ToToken(options);
            var list = new List<OptionMetadata>();
            if (token == null) return list;
            var items = token is JArray arr ? arr.ToList()
                : token.Type == JTokenType.String ? token.ToString().Split(new[] { ',', ';' }, StringSplitOptions.RemoveEmptyEntries).Select(s => (JToken)new JValue(s.Trim())).ToList()
                : throw new ArgumentException("options must be a JSON array.");

            var parsed = new List<(int? Value, Label Label, Label Description, string Color)>();
            foreach (var item in items)
            {
                if (item is JObject o)
                {
                    var text = SdkJson.GetString(o, "label", "text", "name");
                    var labelsToken = SdkJson.Get(o, "labels", "translations");
                    IDictionary<int, string> translations = labelsToken is JObject lo
                        ? lo.Properties().ToDictionary(p => int.Parse(p.Name, CultureInfo.InvariantCulture), p => p.Value.ToString())
                        : null;
                    var valueToken = SdkJson.Get(o, "value");
                    var desc = SdkJson.GetString(o, "description");
                    parsed.Add((valueToken == null || valueToken.Type == JTokenType.Null ? (int?)null : valueToken.Value<int>(),
                                json.MakeLabel(text, translations),
                                desc == null ? null : json.MakeLabel(desc),
                                SdkJson.GetString(o, "color")));
                }
                else
                {
                    parsed.Add((null, json.MakeLabel(item.ToString()), null, null));
                }
            }

            int? next = null;
            var used = new HashSet<int>(parsed.Where(p => p.Value.HasValue).Select(p => p.Value.Value));
            var colorProp = typeof(OptionMetadata).GetProperty("Color");
            foreach (var p in parsed)
            {
                var v = p.Value;
                if (!v.HasValue)
                {
                    if (next == null) next = valueBase();
                    while (used.Contains(next.Value)) next++;
                    v = next++;
                    used.Add(v.Value);
                }
                var option = new OptionMetadata(p.Label, v);
                if (p.Description != null) option.Description = p.Description;
                if (p.Color != null) colorProp?.SetValue(option, p.Color);
                list.Add(option);
            }
            return list;
        }
    }
}
