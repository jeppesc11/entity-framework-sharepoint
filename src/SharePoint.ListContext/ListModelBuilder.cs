using SharePoint.Lists.Modeling;

namespace SharePoint.Lists;

/// <summary>
/// Configures the Entities of a <see cref="ListContext"/>: the List each Entity maps to and the Site Role it lives in.
/// </summary>
public sealed class ListModelBuilder
{
    private readonly Dictionary<Type, EntityDeclaration> _entities = [];

    internal ListModelBuilder()
    {
    }

    /// <summary>Returns the configuration of an Entity, adding it to the model if needed.</summary>
    public EntityTypeBuilder<TEntity> Entity<TEntity>()
        where TEntity : class
    {
        if (!_entities.TryGetValue(typeof(TEntity), out var declaration))
        {
            declaration = new EntityDeclaration(typeof(TEntity));
            _entities.Add(typeof(TEntity), declaration);
        }

        return new EntityTypeBuilder<TEntity>(declaration);
    }

    internal ListModel Build(IEnumerable<Type> setEntityTypes)
    {
        foreach (var type in setEntityTypes.Where(t => !_entities.ContainsKey(t)))
        {
            throw new InvalidOperationException(
                $"Entity '{type.Name}' has a ListSet but no configuration. Map it with model.Entity<{type.Name}>().ToList(...).InSiteRole(...).");
        }

        var built = new List<(EntityModelFactory Factory, EntityModel Entity)>();
        foreach (var declaration in _entities.Values)
        {
            var factory = new EntityModelFactory(declaration);
            built.Add((factory, factory.Build()));
        }

        // Relationships point at other Entities, so they are linked once every Entity is built.
        var entities = built.ToDictionary(b => b.Entity.ClrType, b => b.Entity);
        var relationships = built.SelectMany(b => b.Factory.RelationshipsOf(b.Entity, entities)).ToList();
        foreach (var (_, entity) in built)
        {
            entity.SetRelationships(relationships);
        }

        return new ListModel(entities);
    }
}
