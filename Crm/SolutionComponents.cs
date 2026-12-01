using System;
using System.Collections.Generic;
using System.Linq;
using Microsoft.Xrm.Sdk;
using Microsoft.Xrm.Sdk.Messages;
using Microsoft.Xrm.Sdk.Metadata;
using Microsoft.Xrm.Sdk.Query;

namespace D365.OnPrem.McpServer.Crm
{
    /// <summary>Solution component type codes and name &lt;-&gt; id resolution.</summary>
    public static class SolutionComponents
    {
        public static readonly IReadOnlyDictionary<int, string> TypeNames = new Dictionary<int, string>
        {
            [1] = "Entity", [2] = "Attribute", [3] = "Relationship", [4] = "AttributePicklistValue", [5] = "AttributeLookupValue",
            [6] = "ViewAttribute", [7] = "LocalizedLabel", [8] = "RelationshipExtraCondition", [9] = "OptionSet", [10] = "EntityRelationship",
            [11] = "EntityRelationshipRole", [12] = "EntityRelationshipRelationships", [13] = "ManagedProperty", [14] = "EntityKey",
            [16] = "Privilege", [17] = "PrivilegeObjectTypeCode", [20] = "Role", [21] = "RolePrivilege", [22] = "DisplayString",
            [23] = "DisplayStringMap", [24] = "Form", [25] = "Organization", [26] = "SavedQuery", [29] = "Workflow", [31] = "Report",
            [32] = "ReportEntity", [33] = "ReportCategory", [34] = "ReportVisibility", [35] = "Attachment", [36] = "EmailTemplate",
            [37] = "ContractTemplate", [38] = "KBArticleTemplate", [39] = "MailMergeTemplate", [44] = "DuplicateRule",
            [45] = "DuplicateRuleCondition", [46] = "EntityMap", [47] = "AttributeMap", [48] = "RibbonCommand", [49] = "RibbonContextGroup",
            [50] = "RibbonCustomization", [52] = "RibbonRule", [53] = "RibbonTabToCommandMap", [55] = "RibbonDiff",
            [59] = "SavedQueryVisualization", [60] = "SystemForm", [61] = "WebResource", [62] = "SiteMap", [63] = "ConnectionRole",
            [64] = "ComplexControl", [65] = "HierarchyRule", [66] = "CustomControl", [68] = "CustomControlDefaultConfig",
            [70] = "FieldSecurityProfile", [71] = "FieldPermission", [80] = "AppModule", [90] = "PluginType", [91] = "PluginAssembly",
            [92] = "SDKMessageProcessingStep", [93] = "SDKMessageProcessingStepImage", [95] = "ServiceEndpoint", [150] = "RoutingRule",
            [151] = "RoutingRuleItem", [152] = "SLA", [153] = "SLAItem", [154] = "ConvertRule", [155] = "ConvertRuleItem",
            [161] = "MobileOfflineProfile", [162] = "MobileOfflineProfileItem", [165] = "SimilarityRule", [166] = "DataSourceMapping",
            [201] = "SDKMessage", [202] = "SDKMessageFilter", [203] = "SdkMessagePair", [204] = "SdkMessageRequest",
            [205] = "SdkMessageRequestField", [206] = "SdkMessageResponse", [207] = "SdkMessageResponseField", [208] = "ImportMap",
            [210] = "WebWizard", [300] = "CanvasApp", [371] = "Connector", [372] = "Connector", [380] = "EnvironmentVariableDefinition",
            [381] = "EnvironmentVariableValue"
        };

        private sealed class RecordComponent
        {
            public string Entity;
            public string IdAttribute;
            public string NameAttribute;
            public Action<QueryExpression> Filter;
            public string EntityFilterAttribute;
        }

        /// <summary>Component types stored as records, resolvable by a name column.</summary>
        private static readonly Dictionary<int, RecordComponent> RecordComponents = new Dictionary<int, RecordComponent>
        {
            [20] = new RecordComponent { Entity = "role", IdAttribute = "roleid", NameAttribute = "name", Filter = q => q.Criteria.AddCondition("parentroleid", ConditionOperator.Null) },
            [24] = new RecordComponent { Entity = "systemform", IdAttribute = "formid", NameAttribute = "name", EntityFilterAttribute = "objecttypecode" },
            [26] = new RecordComponent { Entity = "savedquery", IdAttribute = "savedqueryid", NameAttribute = "name", EntityFilterAttribute = "returnedtypecode" },
            [29] = new RecordComponent { Entity = "workflow", IdAttribute = "workflowid", NameAttribute = "name", Filter = q => q.Criteria.AddCondition("type", ConditionOperator.Equal, 1) },
            [31] = new RecordComponent { Entity = "report", IdAttribute = "reportid", NameAttribute = "name" },
            [36] = new RecordComponent { Entity = "template", IdAttribute = "templateid", NameAttribute = "title" },
            [44] = new RecordComponent { Entity = "duplicaterule", IdAttribute = "duplicateruleid", NameAttribute = "name" },
            [59] = new RecordComponent { Entity = "savedqueryvisualization", IdAttribute = "savedqueryvisualizationid", NameAttribute = "name", EntityFilterAttribute = "primaryentitytypecode" },
            [60] = new RecordComponent { Entity = "systemform", IdAttribute = "formid", NameAttribute = "name", EntityFilterAttribute = "objecttypecode" },
            [61] = new RecordComponent { Entity = "webresource", IdAttribute = "webresourceid", NameAttribute = "name" },
            [62] = new RecordComponent { Entity = "sitemap", IdAttribute = "sitemapid", NameAttribute = "sitemapuniquename" },
            [63] = new RecordComponent { Entity = "connectionrole", IdAttribute = "connectionroleid", NameAttribute = "name" },
            [65] = new RecordComponent { Entity = "hierarchyrule", IdAttribute = "hierarchyruleid", NameAttribute = "name" },
            [66] = new RecordComponent { Entity = "customcontrol", IdAttribute = "customcontrolid", NameAttribute = "name" },
            [70] = new RecordComponent { Entity = "fieldsecurityprofile", IdAttribute = "fieldsecurityprofileid", NameAttribute = "name" },
            [80] = new RecordComponent { Entity = "appmodule", IdAttribute = "appmoduleid", NameAttribute = "uniquename" },
            [90] = new RecordComponent { Entity = "plugintype", IdAttribute = "plugintypeid", NameAttribute = "typename" },
            [91] = new RecordComponent { Entity = "pluginassembly", IdAttribute = "pluginassemblyid", NameAttribute = "name" },
            [92] = new RecordComponent { Entity = "sdkmessageprocessingstep", IdAttribute = "sdkmessageprocessingstepid", NameAttribute = "name" },
            [93] = new RecordComponent { Entity = "sdkmessageprocessingstepimage", IdAttribute = "sdkmessageprocessingstepimageid", NameAttribute = "name" },
            [95] = new RecordComponent { Entity = "serviceendpoint", IdAttribute = "serviceendpointid", NameAttribute = "name" },
            [150] = new RecordComponent { Entity = "routingrule", IdAttribute = "routingruleid", NameAttribute = "name" },
            [152] = new RecordComponent { Entity = "sla", IdAttribute = "slaid", NameAttribute = "name" },
            [154] = new RecordComponent { Entity = "convertrule", IdAttribute = "convertruleid", NameAttribute = "name" },
            [161] = new RecordComponent { Entity = "mobileofflineprofile", IdAttribute = "mobileofflineprofileid", NameAttribute = "name" },
            [165] = new RecordComponent { Entity = "similarityrule", IdAttribute = "similarityruleid", NameAttribute = "name" },
            [300] = new RecordComponent { Entity = "canvasapp", IdAttribute = "canvasappid", NameAttribute = "name" },
            [380] = new RecordComponent { Entity = "environmentvariabledefinition", IdAttribute = "environmentvariabledefinitionid", NameAttribute = "schemaname" },
        };

        public static int ParseType(string componentType)
        {
            if (string.IsNullOrWhiteSpace(componentType)) throw new ArgumentException("componentType is required.");
            componentType = componentType.Trim();
            if (int.TryParse(componentType, out var code)) return code;
            var aliases = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase)
            {
                ["Table"] = 1, ["Column"] = 2, ["Field"] = 2, ["Choice"] = 9, ["GlobalOptionSet"] = 9, ["View"] = 26, ["Process"] = 29,
                ["Form"] = 60, ["Relationship"] = 10, ["Key"] = 14, ["App"] = 80, ["ModelDrivenApp"] = 80, ["PluginStep"] = 92,
                ["Step"] = 92, ["SecurityRole"] = 20, ["Chart"] = 59, ["Template"] = 36, ["EnvironmentVariable"] = 380
            };
            if (aliases.TryGetValue(componentType, out code)) return code;
            var match = TypeNames.FirstOrDefault(kv => string.Equals(kv.Value, componentType, StringComparison.OrdinalIgnoreCase));
            if (match.Value != null) return match.Key;
            throw new ArgumentException($"Unknown component type '{componentType}'. Use a numeric code or one of: {string.Join(", ", TypeNames.Values.Distinct())}");
        }

        public static string TypeName(int code) => TypeNames.TryGetValue(code, out var n) ? n : code.ToString();

        /// <summary>
        /// Resolves a component id from a name. Formats:
        /// Entity "account"; Attribute "account.name"; Relationship/OptionSet schema name; EntityKey "account.keyname";
        /// Forms/views/charts "entity/Name" (entity optional); other record components by their name column. GUIDs pass through.
        /// </summary>
        public static Guid ResolveId(CrmConnection conn, int type, string name)
        {
            if (string.IsNullOrWhiteSpace(name)) throw new ArgumentException("componentName or componentId is required.");
            name = name.Trim();
            if (Guid.TryParse(name, out var id)) return id;

            switch (type)
            {
                case 1:
                    return conn.Execute<RetrieveEntityResponse>(new RetrieveEntityRequest { LogicalName = name.ToLowerInvariant(), EntityFilters = EntityFilters.Entity, RetrieveAsIfPublished = true })
                        .EntityMetadata.MetadataId.Value;
                case 2:
                {
                    var (entity, attr) = SplitPair(name, "entity.attribute");
                    return conn.Execute<RetrieveAttributeResponse>(new RetrieveAttributeRequest { EntityLogicalName = entity, LogicalName = attr, RetrieveAsIfPublished = true })
                        .AttributeMetadata.MetadataId.Value;
                }
                case 3:
                case 10:
                    return conn.Execute<RetrieveRelationshipResponse>(new RetrieveRelationshipRequest { Name = name, RetrieveAsIfPublished = true })
                        .RelationshipMetadata.MetadataId.Value;
                case 9:
                    return conn.Execute<RetrieveOptionSetResponse>(new RetrieveOptionSetRequest { Name = name, RetrieveAsIfPublished = true })
                        .OptionSetMetadata.MetadataId.Value;
                case 14:
                {
                    var (entity, key) = SplitPair(name, "entity.keyname");
                    return conn.Execute<RetrieveEntityKeyResponse>(new RetrieveEntityKeyRequest { EntityLogicalName = entity, LogicalName = key, RetrieveAsIfPublished = true })
                        .EntityKeyMetadata.MetadataId.Value;
                }
            }

            if (!RecordComponents.TryGetValue(type, out var rc))
                throw new ArgumentException($"Cannot resolve component type {TypeName(type)} by name; pass its GUID as componentId.");

            string entityFilter = null;
            var recordName = name;
            if (rc.EntityFilterAttribute != null && name.Contains("/"))
            {
                var idx = name.IndexOf('/');
                entityFilter = name.Substring(0, idx).Trim();
                recordName = name.Substring(idx + 1).Trim();
            }

            var q = new QueryExpression(rc.Entity) { ColumnSet = new ColumnSet(rc.IdAttribute, rc.NameAttribute), TopCount = 5 };
            q.Criteria.AddCondition(rc.NameAttribute, ConditionOperator.Equal, recordName);
            if (entityFilter != null) q.Criteria.AddCondition(rc.EntityFilterAttribute, ConditionOperator.Equal, entityFilter.ToLowerInvariant());
            rc.Filter?.Invoke(q);
            var results = conn.RetrieveMultiple(q).Entities;
            if (results.Count == 0) throw new ArgumentException($"No {TypeName(type)} named '{name}' was found.");
            if (results.Count > 1)
                throw new ArgumentException($"Multiple {TypeName(type)} components named '{recordName}' were found ({string.Join(", ", results.Select(r => r.Id))}). " +
                                            (rc.EntityFilterAttribute != null ? "Use 'entity/Name' or " : "Use ") + "componentId.");
            return results[0].Id;
        }

        /// <summary>Best-effort friendly names for solution components (batched per type).</summary>
        public static Dictionary<Guid, string> ResolveNames(CrmConnection conn, int type, IList<Guid> ids, int maxMetadataLookups = 300)
        {
            var map = new Dictionary<Guid, string>();
            if (ids.Count == 0) return map;
            try
            {
                switch (type)
                {
                    case 1:
                    {
                        var all = conn.Execute<RetrieveAllEntitiesResponse>(new RetrieveAllEntitiesRequest { EntityFilters = EntityFilters.Entity, RetrieveAsIfPublished = true });
                        foreach (var e in all.EntityMetadata.Where(e => e.MetadataId.HasValue && ids.Contains(e.MetadataId.Value)))
                            map[e.MetadataId.Value] = e.LogicalName;
                        return map;
                    }
                    case 9:
                    {
                        var all = conn.Execute<RetrieveAllOptionSetsResponse>(new RetrieveAllOptionSetsRequest { RetrieveAsIfPublished = true });
                        foreach (var o in all.OptionSetMetadata.Where(o => o.MetadataId.HasValue && ids.Contains(o.MetadataId.Value)))
                            map[o.MetadataId.Value] = o.Name;
                        return map;
                    }
                    case 2:
                        foreach (var id in ids.Take(maxMetadataLookups))
                        {
                            try
                            {
                                var a = conn.Execute<RetrieveAttributeResponse>(new RetrieveAttributeRequest { MetadataId = id, RetrieveAsIfPublished = true }).AttributeMetadata;
                                map[id] = a.EntityLogicalName + "." + a.LogicalName;
                            }
                            catch { /* skip */ }
                        }
                        return map;
                    case 3:
                    case 10:
                        foreach (var id in ids.Take(maxMetadataLookups))
                        {
                            try { map[id] = conn.Execute<RetrieveRelationshipResponse>(new RetrieveRelationshipRequest { MetadataId = id, RetrieveAsIfPublished = true }).RelationshipMetadata.SchemaName; }
                            catch { /* skip */ }
                        }
                        return map;
                }

                if (!RecordComponents.TryGetValue(type, out var rc)) return map;
                foreach (var batch in ids.Select((id, i) => new { id, i }).GroupBy(x => x.i / 200, x => x.id))
                {
                    var q = new QueryExpression(rc.Entity) { ColumnSet = new ColumnSet(rc.IdAttribute, rc.NameAttribute) };
                    if (rc.EntityFilterAttribute != null) q.ColumnSet.AddColumn(rc.EntityFilterAttribute);
                    q.Criteria.AddCondition(rc.IdAttribute, ConditionOperator.In, batch.Cast<object>().ToArray());
                    foreach (var e in conn.RetrieveMultiple(q).Entities)
                    {
                        var n = e.GetAttributeValue<string>(rc.NameAttribute);
                        if (rc.EntityFilterAttribute != null && e.Contains(rc.EntityFilterAttribute))
                            n = e[rc.EntityFilterAttribute] + "/" + n;
                        map[e.Id] = n;
                    }
                }
            }
            catch
            {
                // Name resolution is best-effort.
            }
            return map;
        }

        private static (string, string) SplitPair(string value, string format)
        {
            var idx = value.IndexOf('.');
            if (idx <= 0 || idx == value.Length - 1) throw new ArgumentException($"Expected '{format}' but got '{value}'.");
            return (value.Substring(0, idx).Trim().ToLowerInvariant(), value.Substring(idx + 1).Trim().ToLowerInvariant());
        }
    }
}
