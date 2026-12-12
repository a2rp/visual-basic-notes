# Chapter 037: Configuration, Logging, and Application Security

Applications need settings that vary between development and production, a way to record useful diagnostic events, and safeguards for user data. Configuration, logging, and security are connected: a poor configuration can expose secrets, and careless logs can leak them. This chapter introduces practical .NET patterns for managing them responsibly.

## Learning goals

You will separate configuration from code, read environment-specific values, distinguish settings from secrets, use structured logging, validate configuration, and apply foundational security practices.

## 1. Keep settings out of source code

Hard-coded values make it difficult to change environments and encourage committing private details:

```vb
' Avoid hard-coding environment-specific values or credentials.
Const ApiKey As String = "replace-me"
```

Use configuration for values such as a service URL, feature flag, or timeout. Nonsecret defaults can live in a configuration file or be supplied by the deployment environment. For a .NET application using the configuration libraries, a JSON file such as `appsettings.json` can contain settings:

```json
{
  "Catalog": {
    "BaseUrl": "https://catalog.example.test",
    "TimeoutSeconds": 15
  }
}
```

Do not put passwords, private keys, or access tokens in a file committed to source control. Local development can use the .NET Secret Manager or environment variables; production should use an approved secret store or managed identity.

## 2. Configuration providers and precedence

The .NET configuration system can combine providers such as JSON files, environment variables, command-line arguments, and secret stores. Later providers often override earlier values. Understand and document precedence so a setting’s effective value is not mysterious.

Hierarchical keys can be represented with sections. Environment variables commonly use double underscores for nested keys, for example `Catalog__TimeoutSeconds`. Do not print all configuration values during startup; a configuration tree may contain credentials.

For a small console program, reading an environment variable directly may be adequate. Larger apps benefit from strongly typed options, validation, and dependency injection so required values are checked at startup rather than discovered during a request.

## 3. Secrets and credentials

A secret is a value that grants access or must remain confidential, such as a database password, API token, signing key, or private certificate. Protect secrets in transit and at rest. Restrict who can read them, rotate them, and avoid sharing them across environments.

The Secret Manager is intended for local development; it is not an encrypted production vault. Environment variables can be convenient but may be visible to processes or diagnostics depending on the operating system and hosting setup. Use a platform secret store, managed identity, or secure deployment mechanism for production secrets.

If a secret is committed accidentally, deleting it from the latest file is not enough: the value may remain in Git history and caches. Revoke or rotate the credential, then follow the organization’s cleanup process.

## 4. Validate configuration at startup

Treat configuration as input. Check required values and sensible ranges before the application begins its main work:

```vb
Dim timeoutSeconds As Integer
If Not Integer.TryParse(timeoutText, timeoutSeconds) OrElse timeoutSeconds <= 0 Then
    Throw New InvalidOperationException("Catalog timeout must be a positive integer.")
End If
```

Do not wait for a production request to reveal a missing endpoint. If using the options pattern, configure validation rules and fail fast with a safe diagnostic that names the setting but not its secret value. A valid configuration value can still be dangerous, so enforce allow-lists and security policy as well.

## 5. Structured logging

Logs record events that help diagnose behavior. .NET’s `Microsoft.Extensions.Logging` supports levels such as Trace, Debug, Information, Warning, Error, and Critical. Use the level that matches the importance. Structured logging stores named values separately from the message template:

```vb
logger.LogInformation("Order {OrderId} was created for {ItemCount} items", orderId, itemCount)
```

This is more useful for filtering than building one string with concatenation. Use `LogWarning` for an expected issue that deserves attention, and `LogError` when an operation failed. Do not log passwords, access tokens, payment data, or unnecessary personal information. Sanitize user-provided text to prevent log injection and bound its size.

## 6. Logging errors safely

Include exception objects when logging a failure so secure logs can retain stack details:

```vb
logger.LogError(ex, "Could not load catalog item {ItemId}", itemId)
```

The user-facing message should be understandable without exposing internal paths, SQL, service addresses, or secrets. Record a correlation ID so support staff can connect related events. Avoid logging the same exception at every layer; choose the boundary that owns recovery.

Logs can contain sensitive information and must be protected with access controls, retention rules, and secure transport. Logging policy should cover both what is recorded and how long it is kept.

## 7. Foundational application security

- **Validate input:** check format, length, range, and business rules at system boundaries.
- **Use least privilege:** give each process only the permissions it needs.
- **Protect transport:** use HTTPS and validate certificates; do not disable TLS checks to “fix” connection errors.
- **Use parameterized SQL:** never concatenate untrusted input into a query.
- **Encode output:** when rendering text in a UI or web page, use the context-appropriate encoding.
- **Update dependencies:** review security advisories and update vulnerable packages.
- **Handle errors safely:** fail closed for security decisions and do not reveal sensitive internals.
- **Protect data:** minimize collection, define retention, and encrypt sensitive data using approved mechanisms.

Security is a design practice, not a final checklist. Threats depend on whether an application is a local desktop tool, a service, or a public API. Revisit the threat model as data and exposure change.

## 8. Authentication and authorization

Authentication asks who a user or service is. Authorization asks what that identity may do. A logged-in user is not automatically allowed to access every record. Check permissions at the trusted boundary and ensure users cannot change IDs or roles to access another person’s data.

Do not implement your own password storage or cryptography. Use a trusted identity provider and current framework security libraries. Store password hashes using dedicated password-hashing algorithms and parameters, not reversible encryption or a plain hash function.

## Complete example: safe startup configuration

```vb
Option Strict On
Imports System

Module Program
    Sub Main()
        Dim catalogUrl As String = Environment.GetEnvironmentVariable("CATALOG_BASE_URL")
        Dim timeoutText As String = Environment.GetEnvironmentVariable("CATALOG_TIMEOUT_SECONDS")
        Dim timeoutSeconds As Integer
        Dim parsedUri As Uri = Nothing

        If String.IsNullOrWhiteSpace(catalogUrl) OrElse
           Not Uri.TryCreate(catalogUrl, UriKind.Absolute, parsedUri) Then
            Throw New InvalidOperationException("Catalog base URL is not configured correctly.")
        End If
        If Not Integer.TryParse(timeoutText, timeoutSeconds) OrElse timeoutSeconds <= 0 Then
            Throw New InvalidOperationException("Catalog timeout must be a positive integer.")
        End If

        Console.WriteLine($"Catalog endpoint configured; timeout is {timeoutSeconds} seconds.")
    End Sub
End Module
```

This validates two nonsecret settings and prints no secret values. A production application should also validate that the URL uses HTTPS and belongs to an approved host.

## Exercises

1. What is the difference between configuration and a secret?
2. Why is local Secret Manager not a production secret vault?
3. What is structured logging?
4. Name three types of data that should not be written into ordinary logs.
5. What is the difference between authentication and authorization?
6. Why should a configuration value be validated at startup?

### Exercise answers

1. Configuration controls behavior and may be nonsecret; a secret grants access or must remain confidential.
2. It is intended for local development and does not provide the production controls, access policy, and rotation expected of a vault.
3. Logging with named values as structured fields rather than concatenating everything into an opaque string.
4. Passwords, access tokens, payment card information, or unnecessary personal data.
5. Authentication identifies an identity; authorization decides what it is allowed to do.
6. It catches missing or invalid settings before the application handles real work and gives a safer, clearer failure point.

## Challenge: secure operation log

Design a log entry for a failed invoice operation. Include a correlation ID, invoice ID, and exception object. Exclude card data, credentials, and full customer details. Write a safe user-facing message separately.

### Sample solution

```vb
logger.LogError(ex,
    "Invoice processing failed for {InvoiceId}; correlation {CorrelationId}",
    invoiceId,
    correlationId)

MessageBox.Show("We could not process this invoice. Reference: " & correlationId)
```

Use a logger from `Microsoft.Extensions.Logging` and ensure the logging provider protects stored records. Keep the correlation identifier nonsecret and avoid including card numbers or authentication data in either message.

## Key takeaways

- Keep environment-specific settings out of code and validate them at startup.
- Store secrets in a proper secret manager; local development storage is not production vaulting.
- Use structured logs with useful identifiers and never log credentials or sensitive personal data.
- Authenticate identities and authorize every sensitive operation separately.
- Apply least privilege, secure transport, input validation, safe errors, and timely dependency updates.
- Treat security as an ongoing design concern that depends on the application’s exposure and data.

## References

- [Configuration in .NET](https://learn.microsoft.com/dotnet/core/extensions/configuration)
- [Options pattern](https://learn.microsoft.com/dotnet/core/extensions/options)
- [Safe storage of app secrets in development](https://learn.microsoft.com/aspnet/core/security/app-secrets)
- [Logging in .NET](https://learn.microsoft.com/dotnet/core/extensions/logging)
- [OWASP Top Ten](https://owasp.org/www-project-top-ten/)
