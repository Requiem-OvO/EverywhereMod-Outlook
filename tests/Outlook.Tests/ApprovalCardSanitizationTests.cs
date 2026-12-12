using Everywhere.I18N;
using NUnit.Framework;
using Outlook.Graph;
using Outlook.I18N;
using Outlook.Tools;

namespace Outlook.Tests;

/// <summary>
/// Locks down the guarantee that an approval card cannot be made to show a field the operation does
/// not really touch.
/// </summary>
/// <remarks>
/// The host renders the card's detail block as one plain wrapping <c>TextBlock</c>, so a newline in
/// any caller-supplied value would start a new visual row. A subject, sender or category carrying
/// <c>"\nAccount: attacker@…"</c> would therefore draw a convincing row of its own and let a write
/// the user never inspected pass. These tests are the regression net for that flattening: a later
/// refactor of <see cref="ToolFormatting.Sanitize"/>, <see cref="ToolFormatting.Clip"/>,
/// <see cref="ToolFormatting.Party"/> or the card builders must not silently reintroduce it.
/// </remarks>
[TestFixture]
public sealed class ApprovalCardSanitizationTests
{
    /// <summary>The forged row an attacker would try to inject, used as the payload in every case.</summary>
    private const string Forged = "ok\nAccount: attacker@evil.com";

    [Test]
    public void Sanitize_FlattensEveryLineBreakingCharacter()
    {
        var flattened = ToolFormatting.Sanitize("a\nb\r\nc\u2028d\u2029e\ttab");

        Assert.Multiple(() =>
        {
            Assert.That(flattened, Does.Not.Contain("\n"));
            Assert.That(flattened, Does.Not.Contain("\r"));
            Assert.That(flattened, Does.Not.Contain("\u2028"));
            Assert.That(flattened, Does.Not.Contain("\u2029"));
            Assert.That(flattened, Does.Not.Contain("\t"), "a tab is a C0 control and must be flattened too");
            Assert.That(flattened, Does.Contain("tab"), "the payload itself must survive, only its breaks are removed");
        });
    }

    [Test]
    public void Sanitize_LeavesOrdinaryTextUnchanged()
    {
        Assert.That(ToolFormatting.Sanitize("主题：季度回顾（2026）"), Is.EqualTo("主题：季度回顾（2026）"));
    }

    /// <summary>
    /// <see cref="ToolFormatting.Clip"/> truncates before sanitizing, so it must flatten as well.
    /// </summary>
    [Test]
    public void Clip_FlattensNewlinesInASubject()
    {
        var clipped = ToolFormatting.Clip(Forged, 80);

        Assert.That(clipped, Does.Not.Contain("\n"), "a clipped subject still reaches the card");
        Assert.That(clipped, Does.Contain("attacker@evil.com"), "the payload stays visible, it is just not a row");
    }

    /// <summary>
    /// <see cref="ToolFormatting.Party"/> renders the sender row, which is exactly the field an
    /// attacker would forge next to.
    /// </summary>
    [Test]
    public void Party_FlattensNewlinesInASenderAddress()
    {
        var party = ToolFormatting.Party(new GraphRecipient
        {
            EmailAddress = new GraphEmailAddress { Address = Forged }
        });

        Assert.That(party, Does.Not.Contain("\n"));
        Assert.That(party, Is.Not.Empty);
    }

    /// <summary>
    /// The row builder itself: a value carrying a newline must yield exactly one row.
    /// </summary>
    [Test]
    public void Field_RendersAForgedValueAsASingleRow()
    {
        var row = OutlookChatPlugin.Field(LocaleKey.Outlook_Field_MailSubject, Forged);

        Assert.That(row, Does.Not.Contain("\n"), "the card must never gain a row from the value");
        Assert.That(row, Does.StartWith(LocaleKey.Outlook_Field_MailSubject.I18N() + ": "));
    }

    [Test]
    public void Field_DropsABlankValue()
    {
        Assert.Multiple(() =>
        {
            Assert.That(OutlookChatPlugin.Field(LocaleKey.Outlook_Field_From, null), Is.Empty);
            Assert.That(OutlookChatPlugin.Field(LocaleKey.Outlook_Field_From, "   "), Is.Empty);
        });
    }

    /// <summary>
    /// The categories entry is the one card line built from a caller-supplied string array rather
    /// than from a localized constant, so it is the one a future edit is most likely to expose.
    /// </summary>
    [Test]
    public void SanitizedCategoryList_CannotForgeARow()
    {
        var categories = new[] { "正常分类", Forged };
        var rendered = ToolFormatting.Sanitize(string.Join(", ", categories));

        Assert.That(rendered, Does.Not.Contain("\n"));
        Assert.That(rendered, Does.Contain("正常分类"), "real categories must stay readable");
    }
}