using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using Microsoft.Crm.Sdk.Messages;
using Microsoft.Xrm.Sdk;
using Newtonsoft.Json.Linq;

namespace D365.OnPrem.McpServer.Sdk
{
    /// <summary>
    /// Reflection index over the Dynamics 365 SDK assemblies (Microsoft.Xrm.Sdk + Microsoft.Crm.Sdk.Proxy):
    /// request/response messages, data contract types and their XML documentation.
    /// </summary>
    public static class SdkCatalog
    {
        private static readonly Lazy<Index> _index = new Lazy<Index>(Build);

        private static readonly HashSet<string> BaseRequestMembers =
            new HashSet<string>(typeof(OrganizationRequest).GetProperties().Select(p => p.Name));
        private static readonly HashSet<string> BaseResponseMembers =
            new HashSet<string>(typeof(OrganizationResponse).GetProperties().Select(p => p.Name));

        public static IReadOnlyList<Assembly> Assemblies { get; } = new[]
        {
            typeof(OrganizationRequest).Assembly,
            typeof(WhoAmIRequest).Assembly
        };

        private sealed class Index
        {
            public Dictionary<string, Type> Requests = new Dictionary<string, Type>(StringComparer.OrdinalIgnoreCase);
            public Dictionary<string, List<Type>> TypesByName = new Dictionary<string, List<Type>>(StringComparer.OrdinalIgnoreCase);
            public Dictionary<string, string> Docs = new Dictionary<string, string>(StringComparer.Ordinal);
        }

        private static Index Build()
        {
            var idx = new Index();
            foreach (var asm in Assemblies)
            {
                Type[] types;
                try { types = asm.GetExportedTypes(); }
                catch (ReflectionTypeLoadException ex) { types = ex.Types.Where(t => t != null && t.IsPublic).ToArray(); }

                foreach (var t in types)
                {
                    if (t.IsGenericTypeDefinition || t.IsNested && !t.IsNestedPublic) continue;
                    if (!idx.TypesByName.TryGetValue(t.Name, out var list)) idx.TypesByName[t.Name] = list = new List<Type>();
                    list.Add(t);
                    if (t.FullName != null) idx.TypesByName[t.FullName] = new List<Type> { t };

                    if (!t.IsAbstract && typeof(OrganizationRequest).IsAssignableFrom(t) && t != typeof(OrganizationRequest))
                    {
                        var msg = MessageName(t);
                        if (!idx.Requests.ContainsKey(msg)) idx.Requests[msg] = t;
                    }
                }

                LoadDocs(asm, idx.Docs);
            }
            return idx;
        }

        private static void LoadDocs(Assembly asm, Dictionary<string, string> docs)
        {
            try
            {
                var file = Path.ChangeExtension(asm.Location, ".xml");
                if (!File.Exists(file)) file = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, Path.GetFileNameWithoutExtension(asm.Location) + ".xml");
                if (!File.Exists(file)) return;
                var xdoc = XDocument.Load(file);
                foreach (var m in xdoc.Descendants("member"))
                {
                    var name = (string)m.Attribute("name");
                    var summary = m.Element("summary");
                    if (name == null || summary == null) continue;
                    docs[name] = CleanDoc(summary);
                }
            }
            catch
            {
                // Docs are best-effort.
            }
        }

        private static string CleanDoc(XElement e)
        {
            foreach (var see in e.Descendants().Where(d => d.Name == "see" || d.Name == "seealso" || d.Name == "paramref" || d.Name == "typeparamref").ToList())
            {
                var cref = (string)see.Attribute("cref") ?? (string)see.Attribute("name") ?? (string)see.Attribute("langword") ?? see.Value;
                if (cref != null && cref.Length > 2 && cref[1] == ':') cref = cref.Substring(2);
                if (cref != null && cref.Contains('.')) cref = cref.Substring(cref.LastIndexOf('.') + 1);
                see.ReplaceWith(new XText(cref ?? string.Empty));
            }
            var text = string.Concat(e.Nodes().Select(n => n is XElement x ? x.Value : n.ToString()));
            text = System.Net.WebUtility.HtmlDecode(text);
            return Regex.Replace(text, @"\s+", " ").Trim();
        }

        public static string MessageName(Type requestType)
        {
            var n = requestType.Name;
            return n.EndsWith("Request", StringComparison.Ordinal) ? n.Substring(0, n.Length - "Request".Length) : n;
        }

        public static IEnumerable<KeyValuePair<string, Type>> Requests => _index.Value.Requests.OrderBy(k => k.Key);

        public static Type FindRequest(string name)
        {
            if (string.IsNullOrWhiteSpace(name)) return null;
            name = name.Trim();
            var idx = _index.Value;
            if (idx.Requests.TryGetValue(name, out var t)) return t;
            if (name.EndsWith("Request", StringComparison.OrdinalIgnoreCase) && idx.Requests.TryGetValue(name.Substring(0, name.Length - 7), out t)) return t;
            if (idx.TypesByName.TryGetValue(name, out var list))
                return list.FirstOrDefault(x => typeof(OrganizationRequest).IsAssignableFrom(x) && !x.IsAbstract);
            return null;
        }

        public static Type FindResponse(Type requestType)
        {
            var name = requestType.FullName;
            if (name == null || !name.EndsWith("Request", StringComparison.Ordinal)) return null;
            var responseName = name.Substring(0, name.Length - 7) + "Response";
            return requestType.Assembly.GetType(responseName);
        }

        /// <summary>Resolves an SDK (or a few well-known System) type by short or full name.</summary>
        public static Type FindType(string name)
        {
            if (string.IsNullOrWhiteSpace(name)) return null;
            name = name.Trim();
            switch (name.ToLowerInvariant())
            {
                case "string": return typeof(string);
                case "int": case "int32": return typeof(int);
                case "long": case "int64": return typeof(long);
                case "decimal": return typeof(decimal);
                case "double": return typeof(double);
                case "float": case "single": return typeof(float);
                case "bool": case "boolean": return typeof(bool);
                case "guid": return typeof(Guid);
                case "datetime": return typeof(DateTime);
                case "byte[]": case "bytes": return typeof(byte[]);
                case "string[]": return typeof(string[]);
                case "guid[]": return typeof(Guid[]);
                case "int[]": return typeof(int[]);
            }
            if (_index.Value.TypesByName.TryGetValue(name, out var list) && list.Count > 0) return list[0];
            return null;
        }

        public static IEnumerable<Type> ConcreteSubtypes(Type baseType)
        {
            return _index.Value.TypesByName.Values.SelectMany(l => l).Distinct()
                .Where(t => !t.IsAbstract && t.IsClass && baseType.IsAssignableFrom(t) && t != baseType)
                .OrderBy(t => t.Name);
        }

        public static string Doc(string memberId) => _index.Value.Docs.TryGetValue(memberId, out var d) ? d : null;

        public static string TypeDoc(Type t) => t.FullName == null ? null : Doc("T:" + t.FullName);

        public static string PropertyDoc(PropertyInfo p)
        {
            for (var t = p.DeclaringType; t != null && t != typeof(object); t = t.BaseType)
            {
                var d = Doc("P:" + t.FullName + "." + p.Name);
                if (d != null) return d;
            }
            return null;
        }

        public static string FriendlyName(Type t)
        {
            if (t == null) return "null";
            var u = Nullable.GetUnderlyingType(t);
            if (u != null) return FriendlyName(u) + "?";
            if (t.IsArray) return FriendlyName(t.GetElementType()) + "[]";
            if (t == typeof(string)) return "string";
            if (t == typeof(int)) return "int";
            if (t == typeof(long)) return "long";
            if (t == typeof(bool)) return "bool";
            if (t == typeof(object)) return "object";
            if (t == typeof(decimal)) return "decimal";
            if (t == typeof(double)) return "double";
            if (t.IsGenericType)
            {
                var n = t.Name.Substring(0, t.Name.IndexOf('`'));
                return n + "<" + string.Join(", ", t.GetGenericArguments().Select(FriendlyName)) + ">";
            }
            return t.Name;
        }

        public static IEnumerable<PropertyInfo> RequestParameters(Type requestType) =>
            requestType.GetProperties(BindingFlags.Public | BindingFlags.Instance)
                .Where(p => !BaseRequestMembers.Contains(p.Name) && p.GetIndexParameters().Length == 0);

        public static IEnumerable<PropertyInfo> ResponseProperties(Type responseType) =>
            responseType.GetProperties(BindingFlags.Public | BindingFlags.Instance)
                .Where(p => !BaseResponseMembers.Contains(p.Name) && p.GetIndexParameters().Length == 0);

        public static JObject DescribeMessage(Type requestType)
        {
            var result = new JObject
            {
                ["Message"] = MessageName(requestType),
                ["RequestType"] = requestType.FullName,
            };
            var summary = TypeDoc(requestType);
            if (summary != null) result["Summary"] = summary;

            var parameters = new JArray();
            foreach (var p in RequestParameters(requestType).OrderBy(p => p.Name))
            {
                parameters.Add(DescribeProperty(p, includeWritable: false));
            }
            result["Parameters"] = parameters;

            var responseType = FindResponse(requestType);
            if (responseType != null)
            {
                result["Response"] = new JObject
                {
                    ["Type"] = responseType.FullName,
                    ["Properties"] = new JArray(ResponseProperties(responseType).Select(p => DescribeProperty(p, includeWritable: false)))
                };
            }
            result["Notes"] = "Pass parameters as a JSON object to execute_sdk_message. Additional optional request parameters not listed " +
                              "(e.g. SolutionUniqueName, BypassCustomPluginExecution, tag) are passed through to request.Parameters. " +
                              "Use describe_sdk_type for complex parameter types; use \"$type\" to choose a concrete subtype.";
            return result;
        }

        public static JObject DescribeType(Type t)
        {
            var result = new JObject { ["Type"] = t.FullName, ["Kind"] = t.IsEnum ? "enum" : t.IsInterface ? "interface" : t.IsAbstract ? "abstract class" : t.IsValueType ? "struct" : "class" };
            var summary = TypeDoc(t);
            if (summary != null) result["Summary"] = summary;

            if (t.IsEnum)
            {
                var values = new JArray();
                foreach (var name in Enum.GetNames(t))
                {
                    var v = new JObject { ["Name"] = name, ["Value"] = Convert.ToInt64(Enum.Parse(t, name)) };
                    var d = Doc("F:" + t.FullName + "." + name);
                    if (d != null) v["Summary"] = d;
                    values.Add(v);
                }
                result["Values"] = values;
                return result;
            }

            if (t.BaseType != null && t.BaseType != typeof(object)) result["BaseType"] = t.BaseType.Name;
            var subtypes = ConcreteSubtypes(t).Select(s => s.Name).ToArray();
            if (subtypes.Length > 0) result["ConcreteSubtypes"] = new JArray(subtypes);

            result["Properties"] = new JArray(t.GetProperties(BindingFlags.Public | BindingFlags.Instance)
                .Where(p => p.GetIndexParameters().Length == 0 && p.Name != "ExtensionData")
                .OrderBy(p => p.Name)
                .Select(p => DescribeProperty(p, includeWritable: true)));

            var hint = InputHint(t);
            if (hint != null) result["JsonInput"] = hint;
            return result;
        }

        private static JObject DescribeProperty(PropertyInfo p, bool includeWritable)
        {
            var o = new JObject { ["Name"] = p.Name, ["Type"] = FriendlyName(p.PropertyType) };
            if (includeWritable && p.GetSetMethod() == null && !IsPopulatableCollection(p.PropertyType)) o["ReadOnly"] = true;
            var d = PropertyDoc(p);
            if (d != null) o["Summary"] = d;
            var et = Nullable.GetUnderlyingType(p.PropertyType) ?? p.PropertyType;
            if (et.IsEnum) o["EnumValues"] = new JArray(Enum.GetNames(et));
            var hint = InputHint(et);
            if (hint != null) o["JsonInput"] = hint;
            else if (et.IsClass && et != typeof(string) && SdkCatalog.Assemblies.Contains(et.Assembly))
            {
                var subs = et.IsAbstract || HasPolymorphicSubtypes(et) ? ConcreteSubtypes(et).Select(s => s.Name).Take(40).ToArray() : Array.Empty<string>();
                if (subs.Length > 0) o["ConcreteSubtypes"] = new JArray(subs);
            }
            return o;
        }

        private static bool IsPopulatableCollection(Type t) =>
            t != typeof(string) && typeof(System.Collections.IEnumerable).IsAssignableFrom(t);

        private static bool HasPolymorphicSubtypes(Type t) =>
            t == typeof(Microsoft.Xrm.Sdk.Metadata.AttributeMetadata) || t == typeof(OrganizationRequest) ||
            t == typeof(Microsoft.Xrm.Sdk.Metadata.MetadataBase);

        /// <summary>Short JSON input guidance for types handled by custom converters.</summary>
        public static string InputHint(Type t)
        {
            if (t == typeof(Label)) return "string (base language) or {\"Labels\":{\"1033\":\"English\",\"1025\":\"Arabic\"}}";
            if (t == typeof(BooleanManagedProperty)) return "bool or {\"Value\":true,\"CanBeChanged\":true}";
            if (t == typeof(Microsoft.Xrm.Sdk.Metadata.AttributeRequiredLevelManagedProperty)) return "\"None\" | \"SystemRequired\" | \"ApplicationRequired\" | \"Recommended\"";
            if (t == typeof(EntityReference)) return "{\"LogicalName\":\"account\",\"Id\":\"<guid>\"} or \"account:<guid>\"";
            if (t == typeof(OptionSetValue)) return "int";
            if (t == typeof(OptionSetValueCollection)) return "int[]";
            if (t == typeof(Money)) return "number";
            if (t == typeof(Entity)) return "{\"LogicalName\":\"account\",\"Id\":\"<guid optional>\",\"Attributes\":{\"name\":\"x\",\"primarycontactid\":{\"LogicalName\":\"contact\",\"Id\":\"<guid>\"}}} (values are coerced using entity metadata)";
            if (t == typeof(EntityCollection)) return "array of Entity objects";
            if (t == typeof(EntityReferenceCollection)) return "array of EntityReference";
            if (t == typeof(Microsoft.Xrm.Sdk.Query.ColumnSet)) return "true (all columns) or [\"col1\",\"col2\"]";
            if (t == typeof(Microsoft.Xrm.Sdk.Query.QueryBase)) return "FetchXML string, or {\"$type\":\"QueryExpression\",...}";
            if (t == typeof(byte[])) return "base64 string, or a local file path (e.g. \"C:\\\\path\\\\solution.zip\"), or {\"$file\":\"path\"}";
            if (t == typeof(Relationship)) return "\"relationship_schema_name\" or {\"SchemaName\":\"...\",\"PrimaryEntityRole\":\"Referencing\"}";
            if (t == typeof(OrganizationRequest)) return "{\"$type\":\"CreateRequest\", ...request parameters...} or {\"RequestName\":\"custom_action\",\"Parameters\":{...}}";
            if (t == typeof(Guid)) return "GUID string";
            if (t == typeof(DateTime)) return "ISO-8601 string";
            return null;
        }
    }
}
