using System.Text;
using SharePoint.Lists.Tool;

// A Windows console prints ? or another letter for one that its code page lacks, and then an option that names a List cannot be pasted. The code page stays with the
// console, so the one that it had is put back, also if somebody ends the tool while it waits for the sign-in.
var before = Console.OutputEncoding;
Console.CancelKeyPress += (_, _) => Console.OutputEncoding = before;
Console.OutputEncoding = Encoding.UTF8;
try
{
    return await ScaffoldCommand.RunAsync(args, Console.Out, Console.Error, Environment.GetEnvironmentVariable, SharePointSignIn.With);
}
finally
{
    Console.OutputEncoding = before;
}
