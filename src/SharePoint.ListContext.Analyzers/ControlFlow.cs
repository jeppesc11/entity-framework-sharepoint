using System.Collections.Immutable;
using Microsoft.CodeAnalysis;
using Microsoft.CodeAnalysis.FlowAnalysis;

namespace SharePoint.Lists.Analyzers;

/// <summary>Follows code by every way that it can take, with what may be so at each place. Where two ways meet, that is what may be so on either.</summary>
internal static class ControlFlow
{
    /// <summary>Follows the code of a function, and gives what may be so where it ends.</summary>
    /// <param name="function">The function.</param>
    /// <param name="start">What may be so where it starts.</param>
    /// <param name="after">What may be so after an operation, by what may be so before it.</param>
    /// <param name="cancellationToken">Stops it, as an editor does once the code is another.</param>
    public static ImmutableHashSet<Fact> Follow(
        ControlFlowGraph function,
        ImmutableHashSet<Fact> start,
        Func<ImmutableHashSet<Fact>, IOperation, ImmutableHashSet<Fact>> after,
        CancellationToken cancellationToken)
    {
        // What may be so where each block starts, as far as is known yet. More is found out when a way leads back to a block.
        var starts = new ImmutableHashSet<Fact>?[function.Blocks.Length];

        // In the order of the code, and each once. Else every assignment in a try would send its catch, and all that comes after that, through once more.
        var waiting = new SortedSet<int>();
        Reach(0, start);
        while (waiting.Count > 0)
        {
            cancellationToken.ThrowIfCancellationRequested();
            var block = function.Blocks[waiting.Min];
            waiting.Remove(block.Ordinal);
            var known = starts[block.Ordinal]!;
            ReachHandlers(block, known);
            foreach (var operation in OperationsOf(block))
            {
                known = after(known, operation);
                ReachHandlers(block, known);
            }

            foreach (var branch in new[] { block.ConditionalSuccessor, block.FallThroughSuccessor }.OfType<ControlFlowBranch>())
            {
                if (branch.Destination is { } next)
                {
                    Reach(next.Ordinal, Leave(branch.LeavingRegions, known));
                }
            }
        }

        return starts[function.Blocks.Length - 1] ?? ImmutableHashSet<Fact>.Empty;

        void Reach(int block, ImmutableHashSet<Fact> known)
        {
            var all = starts[block]?.Union(known) ?? known;
            if (all.Count != starts[block]?.Count)
            {
                starts[block] = all;
                waiting.Add(block);
            }
        }

        void ReachHandlers(BasicBlock block, ImmutableHashSet<Fact> known)
        {
            foreach (var (handler, left) in HandlersOf(block))
            {
                Reach(handler.FirstBlockOrdinal, Leave(left, known));
            }
        }
    }

    /// <summary>What is still known once the code has left these regions. The parts of an expression are gone with it: a long function has thousands, which would all be carried along.</summary>
    private static ImmutableHashSet<Fact> Leave(IEnumerable<ControlFlowRegion> regions, ImmutableHashSet<Fact> known)
    {
        var parts = new HashSet<CaptureId>(regions.SelectMany(region => region.CaptureIds));
        return parts.Count == 0 ? known : known.Except(known.OfType<Fact.Keeps>().Where(fact => parts.Contains(fact.Part)));
    }

    /// <summary>What a block does, in this order. Last comes what decides where it goes on, or what it returns or throws.</summary>
    private static IEnumerable<IOperation> OperationsOf(BasicBlock block) => block.BranchValue is { } last ? block.Operations.Add(last) : block.Operations;

    /// <summary>Where an exception can lead to from a block: the <c>catch</c> and <c>finally</c> of each <c>try</c> that it is in, with the regions that it leaves for that.</summary>
    private static IEnumerable<(ControlFlowRegion Handler, IReadOnlyList<ControlFlowRegion> Left)> HandlersOf(BasicBlock block)
    {
        var left = new List<ControlFlowRegion>();
        for (var region = block.EnclosingRegion; region is { Kind: not ControlFlowRegionKind.Root }; region = region.EnclosingRegion)
        {
            left.Add(region);
            if (region is { Kind: ControlFlowRegionKind.Try, EnclosingRegion: { } whole })
            {
                foreach (var handler in whole.NestedRegions.Where(nested => nested != region))
                {
                    yield return (handler, left);
                }
            }
        }
    }
}
