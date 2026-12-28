namespace SharePoint.Lists.Writing;

/// <summary>How many changes of a save had which outcome, as its line in the log and its activity tell.</summary>
/// <param name="Succeeded">SharePoint carried them out.</param>
/// <param name="Failed">SharePoint refused them.</param>
/// <param name="VersionConflicts">Those of the refused that somebody else was faster than.</param>
/// <param name="NotSent">They were never sent.</param>
/// <param name="Unknown">No answer tells.</param>
internal sealed record SaveCounts(int Succeeded, int Failed, int VersionConflicts, int NotSent, int Unknown)
{
    /// <param name="sent">What came of the changes that were sent.</param>
    /// <param name="changes">How many changes the save has.</param>
    public static SaveCounts Of(IReadOnlyCollection<ChangeResult> sent, int changes)
    {
        return new SaveCounts(
            With(ChangeOutcome.Succeeded), With(ChangeOutcome.Failed), sent.Count(change => change.IsVersionConflict), changes - sent.Count, With(ChangeOutcome.Unknown));

        int With(ChangeOutcome outcome) => sent.Count(change => change.Outcome == outcome);
    }
}
