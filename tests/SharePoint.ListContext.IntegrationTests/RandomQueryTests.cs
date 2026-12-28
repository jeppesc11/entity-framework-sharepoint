using Microsoft.Extensions.DependencyInjection;
using PnP.Core.Model.SharePoint;
using PnP.Core.Services;
using SharePoint.Lists.Gateway;
using SharePoint.Lists.Modeling;
using SharePoint.Lists.Tests.RandomQueries;

namespace SharePoint.Lists.IntegrationTests;

/// <summary>
/// Random queries as the unit tests ask a simulated SharePoint, here asked of a real one, so that the simulation is held to what
/// SharePoint does.
/// </summary>
[Collection(CrossSitesCollection.Name)]
public sealed class RandomQueryTests(CrossSites sites) : IAsyncLifetime
{
    private const int Queries = 50;

    private readonly Tenant _tenant = new(output: null, services => services
        .AddListContext<AgencyContext>(options => options.BindSiteRole("Agency", sites.Customer1).BindSiteRole("Hub", sites.Hub)));

    public Task InitializeAsync() => Task.CompletedTask;

    public async Task DisposeAsync() => await _tenant.DisposeAsync();

    [TenantFact]
    public async Task Queries_and_Selects_return_what_they_do_in_memory()
    {
        await using var context = _tenant.Context<AgencyContext>();

        // An item with lookups is updated once after it is added, when the items they point at are there.
        var items = new RandomItems(
            context.Model,
            new Random(1),
            versionOf: (items, entity, original) => entity.Lookups.All(lookup => items.IdsIn(original, lookup).Count == 0) ? 1 : 2,
            someAreGone: true,
            namesPeople: false);
        using (var agency = await _tenant.PnPContextAsync(sites.Customer1))
        using (var hub = await _tenant.PnPContextAsync(sites.Hub))
        {
            var zones = new Dictionary<string, SiteTimeZone>();
            foreach (var siteRole in context.Model.Entities.Select(entity => entity.SiteRole).Distinct())
            {
                zones[siteRole] = await context.Gateway.GetTimeZoneAsync(context.SiteFor(siteRole), CancellationToken.None);
            }

            await AddItemsAsync(items, await AddListsAsync(context.Model, siteRole => siteRole == "Hub" ? hub : agency), zones);
        }

        await context.ValidateModelAsync();

        await RandomTrial.ForManyAsync(Queries, seed => new RandomTrial(seed, _tenant.Context<AgencyContext>(), items), trial => trial.QueryAsync());
        await RandomTrial.ForManyAsync(Queries, seed => new RandomTrial(seed, _tenant.Context<AgencyContext>(), items), trial => trial.SelectAsync());
    }

    private static async Task<IReadOnlyDictionary<EntityModel, IList>> AddListsAsync(ListModel model, Func<string, PnPContext> siteFor)
    {
        var lists = new Dictionary<EntityModel, IList>();
        foreach (var entity in model.Entities)
        {
            var web = siteFor(entity.SiteRole).Web;
            var title = entity.List.Value["Lists/".Length..];
            await web.Lists.AddAsync(title, ListTemplateType.GenericList);
            var list = await web.Lists.GetByTitleAsync(title, l => l.Id, l => l.Title);
            foreach (var column in RandomItems.OwnColumnsOf(entity).Where(column => column.ColumnName != "Title"))
            {
                await AddColumnAsync(list, column);
            }

            lists.Add(entity, list);
        }

        foreach (var lookup in model.Entities.SelectMany(entity => entity.Lookups))
        {
            var options = new FieldLookupOptions { LookupListId = lists[lookup.Referenced].Id, LookupFieldName = "Title" };
            var fields = lists[lookup.Referencing].Fields;
            await (lookup.HoldsSeveral ? fields.AddLookupMultiAsync(lookup.LookupColumn, options) : fields.AddLookupAsync(lookup.LookupColumn, options));
        }

        return lists;
    }

    private static Task<IField> AddColumnAsync(IList list, ColumnMapping column) =>
        RandomItems.TypeOf(column) switch
        {
            FieldType.Text => list.Fields.AddTextAsync(column.ColumnName, new FieldTextOptions()),
            FieldType.Choice => list.Fields.AddChoiceAsync(column.ColumnName, new FieldChoiceOptions { Choices = ["Any"], FillInChoice = true }),
            FieldType.Boolean => list.Fields.AddBooleanAsync(column.ColumnName, new FieldBooleanOptions()),
            FieldType.MultiChoice => list.Fields.AddChoiceMultiAsync(column.ColumnName, new FieldChoiceMultiOptions { Choices = ["Any"], FillInChoice = true }),
            FieldType.DateTime => list.Fields.AddDateTimeAsync(
                column.ColumnName,
                new FieldDateTimeOptions { DisplayFormat = PropertyTypes.IsDay(column.Property.PropertyType) ? DateTimeFieldFormatType.DateOnly : DateTimeFieldFormatType.DateTime }),
            FieldType.URL => list.Fields.AddUrlAsync(column.ColumnName, new FieldUrlOptions { DisplayFormat = UrlFieldFormatType.Hyperlink }),
            FieldType.Currency => list.Fields.AddCurrencyAsync(column.ColumnName, new FieldCurrencyOptions()),
            FieldType.Calculated => list.Fields.AddCalculatedAsync(column.ColumnName, new FieldCalculatedOptions { Formula = AgencyContext.LabelFormula, OutputType = FieldType.Text }),

            FieldType.User when PropertyTypes.IsIdList(column.Property.PropertyType) => list.Fields.AddUserMultiAsync(column.ColumnName, new FieldUserOptions()),

            // The ids of people too, who are made up.
            _ => list.Fields.AddNumberAsync(column.ColumnName, new FieldNumberOptions()),
        };

    private static async Task AddItemsAsync(RandomItems items, IReadOnlyDictionary<EntityModel, IList> lists, IReadOnlyDictionary<string, SiteTimeZone> zones)
    {
        var added = new List<(EntityModel Entity, object Original, IListItem Item)>();
        foreach (var (entity, list) in lists)
        {
            foreach (var original in items.Of(entity))
            {
                var values = RandomItems.OwnColumnsOf(entity).Where(column => RandomItems.TypeOf(column) is not FieldType.Calculated)
                    .Where(column => !PropertyTypes.IsIdList(column.Property.PropertyType)) // It names nobody.
                    .ToDictionary(column => column.ColumnName, column => Written(column.Property.GetValue(original), zones[entity.SiteRole]));
                added.Add((entity, original, await list.Items.AddBatchAsync(values.Where(value => value.Value is not null).ToDictionary(value => value.Key, value => value.Value!))));
            }

            foreach (var _ in Enumerable.Range(0, RandomItems.Gone))
            {
                await list.Items.AddBatchAsync(new Dictionary<string, object> { ["Title"] = "gone soon" });
            }

            await list.PnPContext.ExecuteAsync();
        }

        Assert.All(added, one => Assert.Equal(one.Entity.IdOf(one.Original), one.Item.Id));
        foreach (var (entity, original, item) in added)
        {
            foreach (var lookup in entity.Lookups)
            {
                if (items.IdsIn(original, lookup) is { Count: > 0 } ids)
                {
                    item[lookup.LookupColumn] = lookup.HoldsSeveral ? new FieldValueCollection(ids.Select(id => new FieldLookupValue(id))) : new FieldLookupValue(ids[0]);
                }
            }

            await item.UpdateBatchAsync();
        }

        foreach (var list in lists.Values)
        {
            await list.PnPContext.ExecuteAsync();
        }

        // An item is gone if it is deleted for good, and if it is in the recycle bin.
        foreach (var list in lists.Values)
        {
            await list.Items.DeleteByIdBatchAsync(RandomItems.Each + 1);
            for (var id = RandomItems.Each + 2; id <= RandomItems.Each + RandomItems.Gone; id++)
            {
                await list.Items.RecycleByIdBatchAsync(id);
            }

            await list.PnPContext.ExecuteAsync();
        }
    }

    /// <summary>A value as PnP.Core writes it.</summary>
    private static object? Written(object? value, SiteTimeZone zone) =>
        value switch
        {
            Enum choice => choice.ToString(),
            DateOnly day => zone.StartOf(day),
            decimal amount => (double)amount,
            HyperlinkValue link => new FieldUrlValue(link.Url, link.Description),
            _ => value,
        };
}
