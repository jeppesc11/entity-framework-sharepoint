# In production, and when something goes wrong

## In a trimmed application

The library does not support trimming, and neither does PnP.Core. They find your List Context, your Entities and their properties while the application runs, and
`PublishTrimmed` takes out what .NET does not see used. A property that you set but never read can go too, and a save then leaves out its column without an error.

If you trim your application all the same, put these two settings in its project. They keep your own code and the library whole, and let PnP.Core read SharePoint's answers:

```xml
<PropertyGroup>
  <TrimMode>partial</TrimMode>
  <JsonSerializerIsReflectionEnabledByDefault>true</JsonSerializerIsReflectionEnabledByDefault>
</PropertyGroup>
```

.NET warns at the constructor of your List Context and where you call `AddListContext`, with the settings too. Native AOT, `PublishAot`, is not supported.

## The culture of your own code

While the library sends a request, your sign-in, HTTP handlers and loggers see the invariant culture as `CultureInfo.CurrentCulture`. Give the user's culture to whatever
of them writes a number or a date for the user.
