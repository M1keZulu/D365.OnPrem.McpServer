using System;
using System.ComponentModel;
using System.Text.Json;
using D365.OnPrem.McpServer.Crm;
using D365.OnPrem.McpServer.Json;
using Microsoft.Xrm.Sdk.Messages;
using Microsoft.Xrm.Sdk.Metadata;
using ModelContextProtocol.Server;
using Newtonsoft.Json.Linq;

namespace D365.OnPrem.McpServer.Tools
{
    [McpServerToolType]
    public sealed class RelationshipTools : CrmToolBase
    {
        public RelationshipTools(CrmConnection conn, SdkJson json) : base(conn, json) { }

        [McpServerTool(Name = "get_relationship", ReadOnly = true, Idempotent = true)]
        [Description("Get full metadata for a relationship by schema name.")]
        public string GetRelationship([Description("Relationship schema name.")] string schemaName)
        {
            return Run(() => Conn.Execute<RetrieveRelationshipResponse>(new RetrieveRelationshipRequest { Name = schemaName.Trim(), RetrieveAsIfPublished = true }).RelationshipMetadata);
        }

        [McpServerTool(Name = "create_one_to_many_relationship")]
        [Description("Create a 1:N relationship and its lookup column on the referencing (child) entity.")]
        public string CreateOneToMany(
            [Description("Relationship schema name, e.g. 'new_account_new_loanapplication'.")] string schemaName,
            [Description("Referenced (parent / 1-side) entity logical name, e.g. 'account'.")] string referencedEntity,
            [Description("Referencing (child / N-side) entity logical name, e.g. 'new_loanapplication'.")] string referencingEntity,
            [Description("Lookup attribute schema name, e.g. 'new_AccountId'.")] string lookupSchemaName,
            [Description("Lookup display name.")] string lookupDisplayName,
            [Description("Lookup description.")] string lookupDescription = null,
            [Description("None | Recommended | ApplicationRequired")] string requiredLevel = "None",
            [Description("Translations for lookupDisplayName, e.g. {\"1025\":\"الحساب\"}.")] JsonElement? lookupDisplayNameTranslations = null,
            [Description("Cascade configuration JSON. Keys: Assign, Delete, Merge, Reparent, Share, Unshare, RollupView; values: Cascade, Active, NoCascade, UserOwned, RemoveLink, Restrict. " +
                         "Defaults: Delete=RemoveLink, others NoCascade.")] JsonElement? cascade = null,
            [Description("Associated menu behavior: UseCollectionName | UseLabel | DoNotDisplay.")] string menuBehavior = "UseCollectionName",
            [Description("Associated menu group: Details | Sales | Service | Marketing.")] string menuGroup = "Details",
            [Description("Custom menu label (when menuBehavior=UseLabel).")] string menuLabel = null,
            [Description("Associated menu display order.")] int? menuOrder = null,
            [Description("Mark the relationship as hierarchical (self-referencing only).")] bool isHierarchical = false,
            [Description("Solution unique name (defaults to D365_DEFAULT_SOLUTION).")] string solutionUniqueName = null)
        {
            return Write("create_one_to_many_relationship", () =>
            {
                var cascadeCfg = new CascadeConfiguration
                {
                    Assign = CascadeType.NoCascade,
                    Delete = CascadeType.RemoveLink,
                    Merge = CascadeType.NoCascade,
                    Reparent = CascadeType.NoCascade,
                    Share = CascadeType.NoCascade,
                    Unshare = CascadeType.NoCascade
                };
                var c = JsonArg.ToObject(cascade, nameof(cascade));
                if (c != null) Json.Populate(c, cascadeCfg);

                var rel = new OneToManyRelationshipMetadata
                {
                    SchemaName = schemaName.Trim(),
                    ReferencedEntity = referencedEntity.Trim().ToLowerInvariant(),
                    ReferencingEntity = referencingEntity.Trim().ToLowerInvariant(),
                    CascadeConfiguration = cascadeCfg,
                    IsHierarchical = isHierarchical,
                    AssociatedMenuConfiguration = new AssociatedMenuConfiguration
                    {
                        Behavior = (AssociatedMenuBehavior)Enum.Parse(typeof(AssociatedMenuBehavior), menuBehavior ?? "UseCollectionName", true),
                        Group = (AssociatedMenuGroup)Enum.Parse(typeof(AssociatedMenuGroup), menuGroup ?? "Details", true),
                        Label = menuLabel == null ? new Microsoft.Xrm.Sdk.Label() : Label(menuLabel),
                        Order = menuOrder ?? 10000
                    }
                };
                var lookup = new LookupAttributeMetadata
                {
                    SchemaName = lookupSchemaName.Trim(),
                    DisplayName = Label(lookupDisplayName, lookupDisplayNameTranslations),
                    Description = Label(lookupDescription ?? string.Empty),
                    RequiredLevel = new AttributeRequiredLevelManagedProperty((AttributeRequiredLevel)Enum.Parse(typeof(AttributeRequiredLevel), requiredLevel ?? "None", true))
                };
                var resp = Conn.Execute<CreateOneToManyResponse>(new CreateOneToManyRequest
                {
                    OneToManyRelationship = rel,
                    Lookup = lookup,
                    SolutionUniqueName = Conn.ResolveSolution(solutionUniqueName)
                });
                Conn.InvalidateMetadata(rel.ReferencedEntity);
                Conn.InvalidateMetadata(rel.ReferencingEntity);
                return new JObject { ["RelationshipId"] = resp.RelationshipId, ["LookupAttributeId"] = resp.AttributeId, ["LookupLogicalName"] = lookup.SchemaName.ToLowerInvariant() };
            });
        }

        [McpServerTool(Name = "create_many_to_many_relationship")]
        [Description("Create an N:N relationship between two entities.")]
        public string CreateManyToMany(
            [Description("Relationship schema name, e.g. 'new_contact_new_product'.")] string schemaName,
            [Description("First entity logical name.")] string entity1,
            [Description("Second entity logical name.")] string entity2,
            [Description("Intersect entity name (defaults to the schema name lower-cased).")] string intersectEntityName = null,
            [Description("Associated menu behavior on entity1: UseCollectionName | UseLabel | DoNotDisplay.")] string entity1MenuBehavior = "UseCollectionName",
            [Description("Associated menu behavior on entity2.")] string entity2MenuBehavior = "UseCollectionName",
            [Description("Associated menu group: Details | Sales | Service | Marketing.")] string menuGroup = "Details",
            [Description("Solution unique name (defaults to D365_DEFAULT_SOLUTION).")] string solutionUniqueName = null)
        {
            return Write("create_many_to_many_relationship", () =>
            {
                var group = (AssociatedMenuGroup)Enum.Parse(typeof(AssociatedMenuGroup), menuGroup ?? "Details", true);
                AssociatedMenuConfiguration Menu(string behavior) => new AssociatedMenuConfiguration
                {
                    Behavior = (AssociatedMenuBehavior)Enum.Parse(typeof(AssociatedMenuBehavior), behavior ?? "UseCollectionName", true),
                    Group = group,
                    Label = new Microsoft.Xrm.Sdk.Label(),
                    Order = 10000
                };
                var rel = new ManyToManyRelationshipMetadata
                {
                    SchemaName = schemaName.Trim(),
                    Entity1LogicalName = entity1.Trim().ToLowerInvariant(),
                    Entity2LogicalName = entity2.Trim().ToLowerInvariant(),
                    IntersectEntityName = string.IsNullOrWhiteSpace(intersectEntityName) ? schemaName.Trim().ToLowerInvariant() : intersectEntityName.Trim().ToLowerInvariant(),
                    Entity1AssociatedMenuConfiguration = Menu(entity1MenuBehavior),
                    Entity2AssociatedMenuConfiguration = Menu(entity2MenuBehavior)
                };
                var resp = Conn.Execute<CreateManyToManyResponse>(new CreateManyToManyRequest
                {
                    ManyToManyRelationship = rel,
                    IntersectEntitySchemaName = rel.IntersectEntityName,
                    SolutionUniqueName = Conn.ResolveSolution(solutionUniqueName)
                });
                Conn.InvalidateMetadata(rel.Entity1LogicalName);
                Conn.InvalidateMetadata(rel.Entity2LogicalName);
                return new JObject { ["RelationshipId"] = resp.ManyToManyRelationshipId, ["IntersectEntity"] = rel.IntersectEntityName };
            });
        }

        [McpServerTool(Name = "update_relationship")]
        [Description("Update relationship metadata, e.g. {\"CascadeConfiguration\":{\"Delete\":\"Restrict\"}} or {\"AssociatedMenuConfiguration\":{\"Behavior\":\"DoNotDisplay\"}}.")]
        public string UpdateRelationship(
            [Description("Relationship schema name.")] string schemaName,
            [Description("RelationshipMetadata properties to change (JSON object).")] JsonElement properties,
            [Description("Merge labels with existing translations.")] bool mergeLabels = true,
            [Description("Solution unique name (defaults to D365_DEFAULT_SOLUTION).")] string solutionUniqueName = null)
        {
            return Write("update_relationship", () =>
            {
                var rel = Conn.Execute<RetrieveRelationshipResponse>(new RetrieveRelationshipRequest { Name = schemaName.Trim(), RetrieveAsIfPublished = true }).RelationshipMetadata;
                var changes = JsonArg.ToObject(properties, nameof(properties)) ?? throw new ArgumentException("properties is required.");
                changes.Remove("$type");
                Json.Populate(changes, rel);
                Conn.Execute(new UpdateRelationshipRequest { Relationship = rel, MergeLabels = mergeLabels, SolutionUniqueName = Conn.ResolveSolution(solutionUniqueName) });
                Conn.InvalidateMetadata();
                return new JObject { ["Updated"] = rel.SchemaName };
            });
        }

        [McpServerTool(Name = "delete_relationship", Destructive = true)]
        [Description("Delete a custom relationship (and its lookup column / intersect entity).")]
        public string DeleteRelationship([Description("Relationship schema name.")] string schemaName)
        {
            return Write("delete_relationship", () =>
            {
                Conn.Execute(new DeleteRelationshipRequest { Name = schemaName.Trim() });
                Conn.InvalidateMetadata();
                return new JObject { ["Deleted"] = schemaName };
            });
        }
    }
}
