using Microsoft.CodeAnalysis;
using Microsoft.CodeAnalysis.FlowAnalysis;

namespace SharePoint.Lists.Analyzers;

/// <summary>Something that may be so at a place in the code.</summary>
internal abstract record Fact
{
    private Fact()
    {
    }

    /// <summary>A variable holds a value.</summary>
    public sealed record Holds(ISymbol Variable, Value Value) : Fact;

    /// <summary>A part of an expression has a value, which the compiler keeps while it goes on with the others.</summary>
    public sealed record Keeps(CaptureId Part, Value Value) : Fact;

    /// <summary>A property of an item was set.</summary>
    public sealed record IsChanged(Change Change) : Fact;
}

/// <summary>What the analyzer knows of the value of an expression.</summary>
internal abstract record Value
{
    private Value()
    {
    }

    /// <summary>A List, or a query on it.</summary>
    /// <param name="Context">The variable, or the member, that holds the List Context.</param>
    /// <param name="Entity">What the List's items are read as.</param>
    public sealed record Query(ISymbol Context, ITypeSymbol Entity) : Value;

    /// <summary>Items that were read, or what holds them, such as the task that reads them.</summary>
    public sealed record Items(ItemsRead Read) : Value;

    /// <summary>What was set on a property of an item, or something made of it, such as a text that has it.</summary>
    public sealed record Changed(Change Change) : Value;
}

/// <summary>What one call reads: an item, or several.</summary>
internal sealed record ItemsRead(SyntaxNode Call, ISymbol Context, ITypeSymbol Entity);

/// <summary>An assignment to a property of an item that was read.</summary>
internal sealed record Change(ItemsRead Items, string Property, SyntaxNode At);
