using Microsoft.Extensions.DependencyInjection;
using PnP.Core.Services;

namespace SharePoint.Lists.Gateway;

/// <summary>
/// Keeps List Contexts from signing in as somebody else. An application may register what signs in for each scope, such as a web request. The root service provider
/// gives such a service too, but always the one that it made for whoever came first. .NET refuses that, but by default only in Development.
/// </summary>
/// <param name="root">The root service provider, which is the one that a singleton gets.</param>
/// <param name="registered">What the application has registered, which is complete by the time that a List Context is created.</param>
internal sealed class SignInGuard(IServiceProvider root, IServiceCollection registered)
{
    private readonly Lazy<Type?> _ofScope = new(() => OfScope(typeof(IPnPContextFactory), registered, seen: []));

    /// <summary>
    /// The object that the guard knows the root by. .NET's own container always gives this one. Others, such as Autofac, give another each time: there it knows the root
    /// only of a factory that is a singleton, which gets it from here.
    /// </summary>
    public IServiceProvider Root { get; } = root;

    /// <summary>The service that belongs to a scope, among those that sign in a List Context, if this is the root and would give its own; otherwise <c>null</c>.</summary>
    public Type? TakenFromRoot(IServiceProvider services) => ReferenceEquals(services, Root) ? _ofScope.Value : null;

    /// <summary>This service, or else the first of those that it is made with, that is registered as scoped; <c>null</c> if none is.</summary>
    private static Type? OfScope(Type service, IServiceCollection registered, HashSet<Type> seen)
    {
        if (!seen.Add(service))
        {
            return null;
        }

        return RegistrationOf(service, registered) switch
        {
            { Lifetime: ServiceLifetime.Scoped } => service,
            { Lifetime: ServiceLifetime.Transient, ImplementationType: { } type } =>
                type.GetConstructors().SelectMany(c => c.GetParameters()).Select(p => OfScope(p.ParameterType, registered, seen)).FirstOrDefault(found => found is not null),
            _ => null,
        };
    }

    /// <summary>The registration that .NET goes by: the last one, and one of the service itself before one of its generic type, such as <c>IOptions&lt;&gt;</c>.</summary>
    private static ServiceDescriptor? RegistrationOf(Type service, IServiceCollection registered) =>
        registered.LastOrDefault(r => r.ServiceType == service && !r.IsKeyedService)
        ?? (service.IsConstructedGenericType ? RegistrationOf(service.GetGenericTypeDefinition(), registered) : null);
}
