using System.Runtime.CompilerServices;

// The approval card builders are internal so the consent-spoofing guarantee they implement can be
// asserted directly. Nothing here widens the mod's public surface.
[assembly: InternalsVisibleTo("Outlook.Tests")]