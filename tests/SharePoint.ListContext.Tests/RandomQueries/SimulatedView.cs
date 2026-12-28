using System.Globalization;
using System.Xml.Linq;
using PnP.Core;
using PnP.Core.Model.SharePoint;
using SharePoint.Lists.Gateway;
using SharePoint.Lists.Modeling;
using SharePoint.Lists.Planning;

namespace SharePoint.Lists.Tests.RandomQueries;

/// <summary>
/// A CAML view, answered from the items of a List and of those it joins. It holds what the library's own comments say was verified on
/// a tenant. Where SharePoint refuses a view, or answers it wrongly without an error, it throws, so a query sent that way fails.
/// </summary>
internal sealed class SimulatedView
{
    private readonly SimulatedList _list;
    private readonly XElement _view;
    private readonly Dictionary<string, Join> _joins = new(StringComparer.Ordinal);
    private readonly Dictionary<string, ProjectedField> _projected = new(StringComparer.Ordinal);

    /// <summary>The fields it reads by their id.</summary>
    private readonly HashSet<string> _byId;

    public SimulatedView(SimulatedList list, string viewXml)
    {
        _list = list;
        _view = XElement.Parse(viewXml);
        foreach (var join in _view.Elements("Joins").Elements("Join"))
        {
            var column = join.Elements("Eq").Elements("FieldRef").First();
            var parent = column.Attribute("List")?.Value;
            var from = parent is null ? list : _joins[parent].To;
            _joins.Add(Text(join, "ListAlias"), new Join(parent, Text(column, "Name"), from.LookupTargets[Text(column, "Name")]));
        }

        foreach (var field in _view.Elements("ProjectedFields").Elements("Field"))
        {
            _projected.Add(Text(field, "Name"), new ProjectedField(Text(field, "List"), Text(field, "ShowField")));
        }

        // Only when it goes first does SharePoint heed AllowIncrementalResults.
        if (_view.Element("Query") is { } query && query.ElementsBeforeSelf().Any())
        {
            throw Refused(query);
        }

        var where = _view.Elements("Query").Elements("Where").ToList();
        if (where.Descendants("Value").Count() > MostValues)
        {
            throw new SharePointRestServiceException(ErrorType.SharePointRestServiceError, 500, "It specified too many values.", []);
        }

        if (where.Descendants("FieldRef").Any(field => field.Ancestors().Count(above => above.Name.LocalName is "And" or "Or") > Deepest))
        {
            throw new InvalidOperationException("SharePoint refuses a view with conditions nested so deep.");
        }

        _byId = _view.Elements("ViewFields").Elements("FieldRef").Where(IsById).Select(field => Text(field, "Name")).ToHashSet(StringComparer.Ordinal);

        if (SharePointLookups.LookedUpFor(_view, _list.Columns, (alias, column) => _joins[alias].To.PlaceOf(column)) is > SharePointLookups.Limit and var lookedUp)
        {
            throw new SharePointLookupColumnThresholdException(new InvalidOperationException($"It has {lookedUp} columns looked up: {_view}"));
        }
    }

    /// <summary>How deep conditions may be nested by And and Or: SharePoint answers 158, and refuses 160 (verified on a tenant).</summary>
    private const int Deepest = 158;

    /// <summary>How many values a view may have in all: SharePoint answers with 2,050, and refuses 2,100 (verified on a tenant).</summary>
    private const int MostValues = 2050;

    /// <summary>The most rows the view asks for at a time.</summary>
    public int RowLimit => int.Parse(_view.Element("RowLimit")!.Value, CultureInfo.InvariantCulture);

    /// <summary>Every item of the List, in the view's order, and by id among those that come out equal.</summary>
    public IReadOnlyList<SimulatedItem> Items()
    {
        var order = new FieldOrder(_list.Language);
        var items = _list.Items.OrderBy(_ => 0);
        foreach (var field in _view.Elements("Query").Elements("OrderBy").Elements("FieldRef"))
        {
            items = field.Attribute("Ascending")?.Value == "FALSE"
                ? items.ThenByDescending(item => Held(item, field), order)
                : items.ThenBy(item => Held(item, field), order);
        }

        return items.ThenBy(item => item.Id).ToList();
    }

    /// <summary>Whether the view finds an item.</summary>
    public bool Finds(SimulatedItem item) =>
        _view.Elements("Query").Elements("Where").Elements().SingleOrDefault() is not { } condition || Matches(item, condition);

    private bool Matches(SimulatedItem item, XElement condition)
    {
        var name = condition.Name.LocalName;
        if (name is "And" or "Or")
        {
            var (left, right) = condition.Elements().ToList() is [var one, var other] ? (one, other) : throw Refused(condition);
            return name == "And" ? Matches(item, left) && Matches(item, right) : Matches(item, left) || Matches(item, right);
        }

        // It leaves out the items that only the other side of an Or finds, gives no page after the first for two, and finds nothing unless it goes by id.
        if (name == "In" && HoldsSeveral(condition.Element("FieldRef")!) &&
            (condition.Ancestors("Or").Any() || !IsById(condition.Element("FieldRef")!) || _view.Descendants("In").Count(@in => HoldsSeveral(@in.Element("FieldRef")!)) > 1))
        {
            throw Refused(condition);
        }

        var field = condition.Element("FieldRef")!;
        var held = Held(item, field);
        var values = condition.Descendants("Value").ToList();
        if (_list.Columns.Any(column => column.InternalName == Text(field, "Name") && column.Type is FieldType.Calculated))
        {
            return IsMetBy(held!, condition, values);
        }

        return name switch
        {
            "IsNull" => held is null || ShowsNothing(field, held),
            "IsNotNull" => held is not null && !ShowsNothing(field, held),
            "In" when values.Count is > 0 and <= CamlWhere.MaxInValues => values.Exists(value => Holds(held, value)),
            "Eq" => Holds(held, values.Single()),

            // It leaves out empty items, but not those of a lookup or a person, or of a column that holds several values.
            "Neq" => held is null ? HoldsSeveral(field) || IsById(field) : !Holds(held, values.Single()),
            "Lt" => held is not null && Compare(held, values.Single()) < 0,
            "Leq" => held is not null && Compare(held, values.Single()) <= 0,
            "Gt" => held is not null && Compare(held, values.Single()) > 0,
            "Geq" => held is not null && Compare(held, values.Single()) >= 0,

            // No text has an empty one in it, and a value of white space that is not CDATA is one: as here, the XML reader passes over it.
            "BeginsWith" or "Contains" when values.Single().Value.Length == 0 => throw Refused(condition),
            "BeginsWith" => held is string text && text.StartsWith(values.Single().Value, StringComparison.OrdinalIgnoreCase),
            "Contains" => held is string text && text.Contains(values.Single().Value, StringComparison.OrdinalIgnoreCase),
            _ => throw Refused(condition),
        };
    }

    /// <summary>
    /// Whether what a formula gives meets a condition. SharePoint keeps it as what it is, whatever type the column has been given, and compares it with a value of that type alone: with any
    /// other it is neither equal nor different. Only what is typed <c>Calculated</c> differs from everything but the texts that are equal. A text of no characters is empty, and one that
    /// fails is not (each verified on a tenant).
    /// </summary>
    private bool IsMetBy(object result, XElement condition, List<XElement> values)
    {
        var types = values.Select(value => Text(value, "Type")).Distinct().ToList();
        return (condition.Name.LocalName, types) switch
        {
            ("IsNull", _) => result is "",
            ("IsNotNull", _) => result is not "",
            ("In" or "Eq", ["Text"]) => result is string && values.Exists(value => Holds(result, value)),
            ("In" or "Eq", ["Number"]) => result is double && values.Exists(value => Holds(result, value)),
            ("In" or "Eq", ["Boolean"]) => result is bool && values.Exists(value => Holds(result, value)),
            ("Neq", ["Text"]) => result is string && !Holds(result, values.Single()),
            ("Neq", ["Number"]) => result is double && !Holds(result, values.Single()),
            ("Neq", ["Calculated"]) => result is not string text || _list.Language.Compare(text, values.Single().Value) != 0,
            ("BeginsWith", ["Text"]) when values.Single().Value.Length > 0 => result is string text && text.StartsWith(values.Single().Value, StringComparison.OrdinalIgnoreCase),
            ("Contains", ["Text"]) when values.Single().Value.Length > 0 => result is string text && text.Contains(values.Single().Value, StringComparison.OrdinalIgnoreCase),
            _ => throw Refused(condition), // Such as an In with values of two types, which goes by the first of them.
        };
    }

    /// <summary>What an item holds in a field: in a column of its own, or in one of the item a join leads to.</summary>
    private object? Held(SimulatedItem item, XElement field)
    {
        var name = Text(field, "Name");
        if (_projected.TryGetValue(name, out var projected))
        {
            var joined = Joined(item, projected.Alias);
            if (projected.Column == EntityModel.VersionColumnName && field.Parent!.Name.LocalName is "IsNull" or "IsNotNull")
            {
                return joined?.Version;
            }

            // SharePoint compares a projected number or date wrongly, without an error, and what a projected calculated column gives as if it were always text.
            return _joins[projected.Alias].To.Column(projected.Column).Type is FieldType.Text ? joined?.Values[projected.Column] : throw Refused(field);
        }

        if (name == EntityModel.KeyColumnName)
        {
            return item.Id;
        }

        // Without LookupId it means the text a lookup or a person is shown by.
        if (_list.Column(name).Type is FieldType.Lookup or FieldType.User && !IsById(field))
        {
            throw Refused(field);
        }

        return item.Values[name] is Array { Length: 0 } ? null : item.Values[name];
    }

    private bool HoldsSeveral(XElement field) => _list.Columns.Any(column => column.InternalName == Text(field, "Name") && (column.AllowsMultipleValues || column.Type is FieldType.MultiChoice));

    /// <summary>
    /// Whether a field is a lookup with nothing to show, since its item is gone or has no title. SharePoint takes one for empty though it
    /// holds an id, unless the view reads it by that.
    /// </summary>
    private bool ShowsNothing(XElement field, object held) =>
        held is int id && LookupTarget(field) is not null && !_byId.Contains(Text(field, "Name")) && Shown(Text(field, "Name"), id) is null;

    /// <summary>What a lookup of the List to an item shows: its Title; <c>null</c> for one that is gone or has none.</summary>
    private string? Shown(string lookup, int id) => (string?)_list.LookupTargets[lookup].Find(id)?.Values["Title"];

    private static bool IsById(XElement field) => field.Attribute("LookupId")?.Value == "TRUE";

    /// <summary>The List that a field of the List itself is a lookup to; <c>null</c> for any other field.</summary>
    private SimulatedList? LookupTarget(XElement field) =>
        _projected.ContainsKey(Text(field, "Name")) ? null : _list.LookupTargets.GetValueOrDefault(Text(field, "Name"));

    /// <summary>The item a join leads to from an item of the List; <c>null</c> for none, as the join is a LEFT one, or for one that is gone.</summary>
    private SimulatedItem? Joined(SimulatedItem item, string alias)
    {
        var join = _joins[alias];
        var from = join.Parent is null ? item : Joined(item, join.Parent);
        return from?.Values[join.Column] is int id ? join.To.Find(id) : null;
    }

    private bool Holds(object? held, XElement value) =>
        held switch
        {
            null => false,
            Array several => several.Cast<object>().Any(one => Compare(one, value) == 0),
            _ => Compare(held, value) == 0,
        };

    /// <summary>How a value held compares with one in the view. SharePoint finds nothing for one typed wrongly, without an error.</summary>
    private int Compare(object held, XElement value) =>
        (held, Text(value, "Type")) switch
        {
            (string text, "Text" or "Choice" or "Lookup") => _list.Language.Compare(text, value.Value),
            (double number, "Number") => number.CompareTo(double.Parse(value.Value, CultureInfo.InvariantCulture)),
            (int id, "Counter" or "Integer" or "Lookup") => id.CompareTo(int.Parse(value.Value, CultureInfo.InvariantCulture)),
            (bool flag, "Boolean") => flag.CompareTo(value.Value == "1"),
            (DateTime instant, "DateTime") when value.Attribute("IncludeTimeValue")?.Value == "TRUE" && Instants.Parse(value.Value) is { } other =>
                instant.CompareTo(other),
            _ => throw Refused(value),
        };

    /// <summary>The fields of an item that the view asks for, as PnP.Core gives them.</summary>
    public SharePointRow Read(SimulatedItem item) =>
        new(item.Id, _view.Elements("ViewFields").Elements("FieldRef").Select(field => Text(field, "Name")).ToDictionary(name => name, name => Read(item, name)));

    private object? Read(SimulatedItem item, string name)
    {
        if (_projected.TryGetValue(name, out var projected))
        {
            return Joined(item, projected.Alias) is { } joined
                ? new Projected(joined.Id, TextOf(joined, _joins[projected.Alias].To, projected.Column))
                : null;
        }

        return name switch
        {
            EntityModel.KeyColumnName => item.Id,
            EntityModel.VersionColumnName => item.Version,
            _ => (_list.Column(name).Type, item.Values[name]) switch
            {
                (FieldType.Lookup, int[] ids) => new FieldValueCollection(ids.Select(id => Looked(name, id))),
                (FieldType.Lookup, int id) => Looked(name, id),
                (FieldType.Lookup, _) => Relations.NoLookup(),
                (FieldType.User, int[] { Length: > 0 } ids) => new FieldValueCollection(ids.Select(id => new FieldUserValue(id))),
                (FieldType.MultiChoice, var choices) => (choices as string[])?.ToList(),
                (FieldType.User, var id) => new FieldUserValue(id as int? ?? -1),
                (FieldType.URL, var link) => new StubUrlValue((link as HyperlinkValue)?.Url, (link as HyperlinkValue)?.Description),
                (FieldType.Calculated, bool isSo) => isSo ? "1" : "0",
                (_, var value) => value,
            },
        };
    }

    /// <summary>An item that a lookup points at. One that is read by its id gives that in place of what it shows.</summary>
    private Projected Looked(string lookup, int id) => new(id, _byId.Contains(lookup) ? $"{id}" : Shown(lookup, id));

    /// <summary>
    /// The text a join projects a value of an item as; <c>null</c> for an empty one. SharePoint projects a calculated column that gives text too, but where the formula fails, or gives a
    /// number, as another text than a direct read gives (verified on a tenant). So the library must not ask for it.
    /// </summary>
    private static string? TextOf(SimulatedItem item, SimulatedList list, string column)
    {
        if (column is EntityModel.KeyColumnName or EntityModel.VersionColumnName)
        {
            return (column == EntityModel.KeyColumnName ? item.Id : item.Version).ToString(CultureInfo.InvariantCulture);
        }

        return (list.Column(column).Type, item.Values[column]) switch
        {
            (FieldType.Text or FieldType.Number or FieldType.Currency or FieldType.DateTime, null) => null,
            (FieldType.Text, string text) => text,
            (FieldType.Number or FieldType.Currency, double number) => number.ToString("0.00000000000", CultureInfo.InvariantCulture),
            (FieldType.DateTime, DateTime instant) => Instants.TextOf(instant),
            _ => throw new InvalidOperationException($"SharePoint projects no column like '{column}' of List {list.Identity}."),
        };
    }

    private static string Text(XElement element, string attribute) =>
        element.Attribute(attribute)?.Value ?? throw new InvalidOperationException($"{element} has no {attribute}.");

    private static InvalidOperationException Refused(XElement part) => new($"SharePoint refuses this, or answers it wrongly: {part}");

    /// <summary>A join, from the List of the view, or of the join it goes on from, by a lookup column of that List.</summary>
    private sealed record Join(string? Parent, string Column, SimulatedList To);

    private sealed record ProjectedField(string Alias, string Column);
}
