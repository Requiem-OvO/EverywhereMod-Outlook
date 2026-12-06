using System.Text.Json;
using System.Text.Json.Nodes;
using Everywhere.Configuration.Engine;
using Everywhere.Utilities;
using Microsoft.Extensions.Logging.Abstractions;
using NUnit.Framework;
using Outlook.Configuration;

namespace Outlook.Tests;

/// <summary>
/// Verifies that a permission change made in the settings UI is observed by the host settings engine
/// and written to disk, which is what makes the policy survive an Everywhere restart.
/// </summary>
[TestFixture]
public sealed class PermissionPersistenceTests
{
    [Test]
    public async Task EveryPolicyChange_IsObservedAndPersisted()
    {
        var filePath = Path.Combine(Path.GetTempPath(), $"outlook-test-{Guid.NewGuid():N}.json");
        try
        {
            var options = OutlookSettingsJsonContext.Default.Options;
            var provider = new ReflectionSettingsDescriptorProvider();

            var settings = new OutlookSettings();

            // Mirror SettingsEngine: a deep observer writes every observed path into storage.
            var storage = JsonSettingsStorage.Load(filePath, NullLogger.Instance, options);
            var binder = new SettingsPatchBinder(provider, options);
            var rootDescriptor = provider.GetDescriptor(typeof(OutlookSettings));

            var observed = new List<string>();
            using (var observer = new DeepObserver((in DeepObserverChangedEventArgs e) =>
                   {
                       observed.Add(e.Path.ToString());
                       binder.WriteObservedPath(storage, rootDescriptor, settings, e.Path, e.Value);
                   }))
            {
                observer.Observe(settings, default);

                // Real ordering: the account appears first (connect), then its policies change.
                settings.Accounts.Add(new OutlookAccountSettings
                {
                    Id = "acc-1",
                    Address = "probe@example.com",
                    DisplayName = "Probe"
                });
                settings.DefaultAccountId = "acc-1";

                var account = settings.Accounts[0];
                foreach (var permission in OutlookPermissionCatalog.All)
                {
                    account.SetLevel(permission, PermissionLevel.AlwaysDeny);
                }
            }

            await storage.FlushAsync(CancellationToken.None);

            TestContext.Out.WriteLine($"observed paths ({observed.Count}): {string.Join(", ", observed)}");

            var json = await File.ReadAllTextAsync(filePath);
            TestContext.Out.WriteLine($"persisted json: {json}");

            var persisted = JsonSerializer.Deserialize<OutlookSettings>(json, options);
            var persistedAccount = persisted?.Accounts.SingleOrDefault();

            Assert.That(persistedAccount, Is.Not.Null, "the account was not persisted at all");

            // The settings engine addresses properties by their CLR name. If the serializer renamed them,
            // every write would land on a duplicate key and the policy would silently fail to round-trip.
            Assert.That(json, Does.Not.Contain("calendarRead"), "a camelCase duplicate of CalendarRead was written");

            foreach (var permission in OutlookPermissionCatalog.All)
            {
                Assert.That(
                    persistedAccount!.GetLevel(permission),
                    Is.EqualTo(PermissionLevel.AlwaysDeny),
                    $"{permission} was not persisted");
            }
        }
        finally
        {
            File.Delete(filePath);
        }
    }
}