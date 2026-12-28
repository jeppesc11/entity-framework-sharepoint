using PnP.Core.Model.SharePoint;
using SharePoint.Lists.Gateway;

namespace SharePoint.Lists.Modeling;

/// <summary>
/// One of the library's own types for what PnP.Core reads as a field value (ADR 0014), as a property has it: one value, which is <c>null</c> where the column is empty, or a list
/// of several. Another of them, as for a person, takes an entry here, and a writer if it is saved.
/// </summary>
internal abstract class OwnValueType(bool isSeveral, Func<ColumnSchema, bool> isOnColumn)
{
    private static readonly OwnValueType[] All =
    [
        new One<HyperlinkValue, IFieldUrlValue>(IsHyperlink, HyperlinkOf),
        new One<TermValue, IFieldTaxonomyValue>(IsTerm, TermOf),
        new Several<TermValue, IFieldTaxonomyValue>(IsTerm, TermOf),
        new One<LookupItemValue, IFieldLookupValue>(IsLookup, ItemOf),
        new Several<LookupItemValue, IFieldLookupValue>(IsLookup, ItemOf),
    ];

    /// <summary>What the property holds one of, or several, such as <see cref="HyperlinkValue"/>.</summary>
    public abstract Type Held { get; }

    /// <summary>Whether the property holds a list of them.</summary>
    public bool IsSeveral { get; } = isSeveral;

    /// <summary>The one that a property has; <c>null</c> if its type is any other.</summary>
    public static OwnValueType? Of(Type propertyType) => Array.Find(All, own => own.IsHeldBy(propertyType));

    /// <summary>Whether a column holds what the property does: values of this kind, and several of them only if it holds a list.</summary>
    public bool IsFor(ColumnSchema column) => column.AllowsMultipleValues == IsSeveral && isOnColumn(column);

    /// <summary>Makes what the property holds of a value as PnP.Core reads it. Returns <c>false</c> if that is no value of this kind.</summary>
    public abstract bool TryMake(object fieldValue, out object? value);

    protected abstract bool IsHeldBy(Type propertyType);

    private static bool IsHyperlink(ColumnSchema column) => column.Type is FieldType.URL;

    private static bool IsTerm(ColumnSchema column) => column.IsTaxonomy;

    /// <summary>A Person column is a lookup to the Site's users, and shows their names.</summary>
    private static bool IsLookup(ColumnSchema column) => column.Type is FieldType.Lookup or FieldType.User;

    private static HyperlinkValue? HyperlinkOf(IFieldUrlValue link) => string.IsNullOrEmpty(link.Url) ? null : new HyperlinkValue(link.Url, link.Description);

    private static TermValue? TermOf(IFieldTaxonomyValue term) => term.TermId == Guid.Empty ? null : new TermValue(term.TermId, term.Label);

    /// <summary>What PnP.Core gives for an empty lookup has the id -1, and throws if it is asked what it shows.</summary>
    private static LookupItemValue? ItemOf(IFieldLookupValue lookup) => lookup.LookupId <= 0 ? null : new LookupItemValue(lookup.LookupId, lookup.LookupValue);

    /// <param name="isOnColumn">Whether a column holds values of this kind.</param>
    /// <param name="make">Makes one of PnP.Core's value; <c>null</c> of one that an empty column has.</param>
    private sealed class One<TValue, TField>(Func<ColumnSchema, bool> isOnColumn, Func<TField, TValue?> make) : OwnValueType(isSeveral: false, isOnColumn)
        where TValue : class
    {
        public override Type Held => typeof(TValue);

        public override bool TryMake(object fieldValue, out object? value)
        {
            value = fieldValue is TField one ? make(one) : null;
            return fieldValue is TField;
        }

        protected override bool IsHeldBy(Type propertyType) => propertyType == typeof(TValue);
    }

    /// <param name="isOnColumn">Whether a column holds values of this kind.</param>
    /// <param name="make">Makes one of PnP.Core's value; <c>null</c> of one that an empty column has.</param>
    private sealed class Several<TValue, TField>(Func<ColumnSchema, bool> isOnColumn, Func<TField, TValue?> make) : OwnValueType(isSeveral: true, isOnColumn)
        where TValue : class
    {
        public override Type Held => typeof(TValue);

        public override bool TryMake(object fieldValue, out object? value)
        {
            var several = fieldValue switch
            {
                IFieldValueCollection collection when collection.Values.All(one => one is TField) => collection.Values.Cast<TField>().Select(make).OfType<TValue>().ToList(),

                // PnP.Core gives an empty column that way too, as one for several people.
                TField one when make(one) is null => [],
                _ => null,
            };
            value = several;
            return several is not null;
        }

        /// <summary>By what it is a list of: an <c>IReadOnlyList&lt;object&gt;</c> could be given such a list as well.</summary>
        protected override bool IsHeldBy(Type propertyType) =>
            propertyType.GenericTypeArguments is [var one] && one == typeof(TValue) && propertyType.IsAssignableFrom(typeof(List<TValue>));
    }
}
