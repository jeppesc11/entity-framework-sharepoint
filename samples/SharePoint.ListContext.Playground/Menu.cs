namespace SharePoint.Lists.Playground;

/// <summary>Asks for an example and runs it, until it is given none.</summary>
internal static class Menu
{
    public static async Task RunAsync(Examples examples)
    {
        while (Ask(examples.All) is { } example)
        {
            try
            {
                await example.Run();
            }
            catch (Exception error)
            {
                Console.WriteLine(error);
            }
        }
    }

    /// <summary>The example picked; <c>null</c> to quit.</summary>
    private static Example? Ask(IReadOnlyList<Example> examples)
    {
        Console.WriteLine();
        for (var i = 0; i < examples.Count; i++)
        {
            Console.WriteLine($"{i + 1,3}. {examples[i].Name}");
        }

        while (true)
        {
            Console.Write("Pick an example (Enter to quit): ");
            var input = Console.ReadLine();
            if (string.IsNullOrWhiteSpace(input))
            {
                return null;
            }

            if (int.TryParse(input, out var number) && number > 0 && number <= examples.Count)
            {
                return examples[number - 1];
            }

            Console.WriteLine("There is no such example.");
        }
    }
}
