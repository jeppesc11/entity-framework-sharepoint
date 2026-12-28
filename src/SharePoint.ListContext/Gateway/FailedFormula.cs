namespace SharePoint.Lists.Gateway;

/// <summary>What a calculated column holds of an item for which its formula fails, as <c>=[Price]/[Quantity]</c> does where the quantity is 0: no value, whatever type the column gives.</summary>
internal sealed record FailedFormula;
