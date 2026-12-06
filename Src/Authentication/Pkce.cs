using System.Security.Cryptography;
using System.Text;

namespace Outlook.Authentication;

/// <summary>
/// Proof Key for Code Exchange (RFC 7636) helpers.
/// </summary>
internal static class Pkce
{
    /// <summary>
    /// Creates a cryptographically random code verifier.
    /// </summary>
    public static string CreateVerifier() => Base64Url(RandomNumberGenerator.GetBytes(32));

    /// <summary>
    /// Derives the S256 code challenge of a verifier.
    /// </summary>
    public static string CreateChallenge(string verifier) =>
        Base64Url(SHA256.HashData(Encoding.ASCII.GetBytes(verifier)));

    /// <summary>
    /// Creates a random anti-forgery state value.
    /// </summary>
    public static string CreateState() => Base64Url(RandomNumberGenerator.GetBytes(16));

    private static string Base64Url(byte[] bytes) =>
        Convert.ToBase64String(bytes).TrimEnd('=').Replace('+', '-').Replace('/', '_');
}