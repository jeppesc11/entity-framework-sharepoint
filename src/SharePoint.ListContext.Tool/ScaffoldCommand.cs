using System.Reflection;
using Microsoft.Identity.Client;
using SharePoint.Lists.Scaffolding;

namespace SharePoint.Lists.Tool;

/// <summary><c>dotnet listcontext scaffold</c>: reads the Lists, generates their code and writes the files, in that order.</summary>
internal static class ScaffoldCommand
{
    /// <summary>The version of the tool's package. The build adds the commit after a <c>+</c>, which NuGet does not have.</summary>
    internal static readonly string Version =
        typeof(ScaffoldCommand).Assembly.GetCustomAttribute<AssemblyInformationalVersionAttribute>()!.InformationalVersion.Split('+')[0];

    /// <summary>Runs the tool. Every failure is printed as an error; nothing is written to disk unless all went well.</summary>
    /// <param name="arguments">The command line.</param>
    /// <param name="output">Where the files written are listed.</param>
    /// <param name="error">Where warnings, errors and the request to sign in go.</param>
    /// <param name="environment">Reads an environment variable: <c>null</c> for one that is not set.</param>
    /// <param name="signIn">Signs in to SharePoint, and returns what scaffolds from it.</param>
    /// <returns>The exit code: 0 if the files were written.</returns>
    public static async Task<int> RunAsync(
        string[] arguments, TextWriter output, TextWriter error, Func<string, string?> environment, Func<SignIn, Scaffolder> signIn)
    {
        if (arguments.Contains("--help"))
        {
            await output.WriteLineAsync(ScaffoldArguments.Usage);
            return 0;
        }

        if (arguments.Contains("--version"))
        {
            await output.WriteLineAsync(Version);
            return 0;
        }

        if (arguments is [])
        {
            await error.WriteLineAsync(ScaffoldArguments.Usage);
            return 1;
        }

        if (arguments[0] != "scaffold")
        {
            // What was typed is not repeated: it may be a secret.
            await error.WriteLineAsync("error: The only command is scaffold, as in dotnet listcontext scaffold. Pass --help to see its options.");
            return 1;
        }

        try
        {
            await ScaffoldAsync(ScaffoldArguments.Parse(arguments[1..], environment), output, error, signIn);
            return 0;
        }
        catch (ScaffoldingException problem)
        {
            foreach (var one in problem.Problems)
            {
                await error.WriteLineAsync(SafeText.Of($"error: {one}"));
            }
        }
        catch (Exception unexpected)
        {
            await error.WriteLineAsync(SafeText.Of($"error: Scaffolding failed with {unexpected.GetType().Name}: {unexpected.Message}"));
        }

        return 1;
    }

    /// <summary>Scaffolds as the command line says, and reports what was written.</summary>
    private static async Task ScaffoldAsync(ScaffoldArguments command, TextWriter output, TextWriter error, Func<SignIn, Scaffolder> signIn)
    {
        // Read again after the sign-in, in which they may change: whatever is wrong with them is told before it.
        var beside = FilesBeside(command);
        ScaffoldedFile.RefuseConflicts(beside);
        var scaffold = command.InPlaceOf(beside);
        OutputFolder.Check(scaffold.Output, scaffold.KnownFiles, scaffold.Force);
        if (scaffold.SignIn is BrowserSignIn browser)
        {
            // It names what it signs in with, which may be defaults the developer did not think of.
            await error.WriteLineAsync(SafeText.Of(
                $"Sign in to {browser.TenantId} in the browser that opens now, with the app registration {browser.ClientId}. " +
                "If its page shows an error, or you closed it, press Ctrl+C and run the tool again. " +
                BrowserSignIn.AppRegistrationNeeds));
        }

        var code = await GenerateAsync(scaffold, signIn);
        var written = OutputFolder.Write(scaffold.Output, code.Files, scaffold.Force);

        foreach (var file in written.Files)
        {
            await output.WriteLineAsync($"Wrote {file}");
        }

        var context = scaffold.Options.ContextName;
        if (context != command.Options.ContextName)
        {
            await output.WriteLineAsync($"The List Context keeps the name that it has in the folder, {context}. To give it another, pass --context.");
        }

        await output.WriteLineAsync(scaffold.Options.SuppressOnConfiguring
            ? ConfigurationSection.Instructions(context, scaffold.Sites)
            : $"{context} uses the Sites it was scaffolded from, unless you bind others. Register it with services.AddListContext<{context}>().");

        foreach (var warning in code.Warnings)
        {
            await error.WriteLineAsync(SafeText.OnOneLine($"warning: {warning}"));
        }

        foreach (var warning in LeftOverFile.WarningsOf(written.LeftOver, code.Files))
        {
            await error.WriteLineAsync(SafeText.OnOneLine($"warning: {warning}"));
        }
    }

    /// <summary>
    /// The files whose names count. Without --force, none is replaced, so what the generated ones call a List is not kept, but the developer's own part of a class goes on being one.
    /// </summary>
    private static IReadOnlyList<ScaffoldedFile> FilesBeside(ScaffoldArguments scaffold) =>
        OutputFolder.Read(scaffold.Output).Where(file => scaffold.Force || !file.WasGenerated).ToList();

    /// <summary>Reads the Lists and generates their code. The sign-in happens with the first request, so its failure is told from SharePoint's here.</summary>
    private static async Task<ScaffoldedCode> GenerateAsync(ScaffoldArguments scaffold, Func<SignIn, Scaffolder> signIn)
    {
        try
        {
            return await signIn(scaffold.SignIn).ScaffoldAsync(scaffold.Sites, scaffold.Options, () => FilesBeside(scaffold));
        }
        catch (MsalException refused) when (scaffold.SignIn is BrowserSignIn)
        {
            var problem = refused.ErrorCode == MsalError.AuthenticationCanceledError
                ? "was cancelled. Run the tool again to sign in."
                : $"failed: {refused.Message}";
            throw new ScaffoldingException($"Signing in {problem} {BrowserSignIn.AppRegistrationNeeds}", refused);
        }
        catch (MsalException refused)
        {
            throw new ScaffoldingException($"Signing in failed: {refused.Message}", refused);
        }
    }
}
