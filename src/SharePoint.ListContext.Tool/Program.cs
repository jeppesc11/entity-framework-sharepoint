using SharePoint.Lists.Tool;

return await ScaffoldCommand.RunAsync(args, Console.Out, Console.Error, Environment.GetEnvironmentVariable, SharePointSignIn.With);
