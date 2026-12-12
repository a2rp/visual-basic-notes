# Chapter 031: HttpClient and Web APIs

HTTP is the protocol used by web pages and many application APIs. A client sends a request to a server and receives a response with a status code, headers, and optional content. The .NET `HttpClient` API supports asynchronous requests. This chapter shows the basic flow and the safety and reliability concerns that come with network code.

## Learning goals

You will create and reuse `HttpClient`, send a GET request asynchronously, inspect status codes, read JSON responses, handle cancellation and network failures, and avoid exposing secrets or trusting remote data.

## 1. Reuse `HttpClient`

`HttpClient` manages connections and should generally be reused rather than created and disposed for every request. A small console program can keep one shared instance for its lifetime:

```vb
Private ReadOnly Client As New HttpClient()
```

In ASP.NET Core applications, use the framework’s `IHttpClientFactory` integration to manage named or typed clients, configuration, and handler lifetimes. Long-lived clients should also have a strategy for DNS changes, which the factory supports more conveniently.

Set a reasonable timeout and base address as part of application configuration. Do not put secrets in source code or URLs. Sensitive values should be sent through secure headers or an approved credential flow and protected from logs.

## 2. Send a GET request

The simplest method retrieves a response body as a string:

```vb
Dim json As String = Await Client.GetStringAsync("https://api.example.com/items")
```

This is concise, but it does not expose the response status and headers directly. Use `GetAsync` when you need to inspect the response, and dispose the response after reading it:

```vb
Using response As HttpResponseMessage = Await Client.GetAsync(uri, token)
    response.EnsureSuccessStatusCode()
    Dim body As String = Await response.Content.ReadAsStringAsync(token)
End Using
```

The API overloads vary across .NET versions. Check the target framework’s documentation for cancellation token signatures.

## 3. Status codes and errors

HTTP status codes communicate outcomes. A `2xx` response usually indicates success; `4xx` often means the request is invalid or unauthorized; `5xx` indicates a server-side failure. Do not treat every non-success status as the same issue. For example, `404` may mean the item is absent, and `429` may mean the server is rate-limiting requests.

`EnsureSuccessStatusCode` throws when the response status is not successful. If your application needs different behavior for particular status codes, inspect `response.StatusCode` first and handle expected cases explicitly. Network failures can also throw `HttpRequestException`; timeouts and cancellation should be handled separately according to the target framework.

Do not automatically retry every request. Retrying can duplicate non-idempotent operations such as a purchase. Use bounded retries with backoff only where the API’s semantics permit them, and respect `Retry-After` when required.

## 4. Deserialize a JSON response

Use `System.Text.Json` to map a response body to a type, then validate the returned data:

```vb
Dim item As ApiItem = JsonSerializer.Deserialize(Of ApiItem)(body)
If item Is Nothing OrElse String.IsNullOrWhiteSpace(item.Name) Then
    Throw New InvalidDataException("API response is incomplete.")
End If
```

A remote server can return malformed or unexpected content even when the status code is successful. Validate fields and avoid assuming that serialized data satisfies your business rules. For large responses, use streaming APIs and enforce appropriate size limits.

## 5. URI encoding and query parameters

Build query strings with correct URL encoding. Never concatenate arbitrary user text into a URI without encoding it. Use `UriBuilder` and an appropriate query builder or encoder for the target framework. A value such as `&admin=true` can alter query structure if inserted unescaped.

Validate the scheme and host when the URI is user-controlled. Restrict destinations where server-side requests could reach internal services, cloud metadata endpoints, or other sensitive network locations. This class of issue is known as server-side request forgery (SSRF).

## 6. Headers and authentication

Headers communicate metadata such as accepted content types or authentication. Set default headers only when they apply to every request. Per-request headers belong on an `HttpRequestMessage`:

```vb
Using request As New HttpRequestMessage(HttpMethod.Get, uri)
    request.Headers.Accept.ParseAdd("application/json")
    Using response As HttpResponseMessage = Await Client.SendAsync(request, token)
        response.EnsureSuccessStatusCode()
    End Using
End Using
```

Use HTTPS for sensitive traffic. Keep API keys in secret storage or environment-specific configuration; do not commit them, place them in query strings, or include them in diagnostic logs. Follow the provider’s authentication and token-refresh guidance.

## 7. Cancellation, timeout, and resilience

Pass a `CancellationToken` from the caller so an operation can stop when the user navigates away or the application shuts down. Configure timeouts that fit the operation. A timeout should not be so short that normal server delay causes constant failures, nor so long that the application appears stuck.

Network calls are affected by connectivity, server load, DNS, TLS configuration, and rate limits. Design a clear user-visible fallback. For repeated requests, use bounded concurrency and avoid launching an unlimited task per item. Log status and a correlation ID where safe, but do not log tokens or private response bodies.

## Complete example: fetch a public JSON document

```vb
Option Strict On
Imports System.Net.Http
Imports System.Text.Json
Imports System.Threading
Imports System.Threading.Tasks

Public Class ApiItem
    Public Property Id As Integer
    Public Property Title As String
End Class

Module Program
    Private ReadOnly Client As New HttpClient()

    Async Function FetchItemAsync(id As Integer, token As CancellationToken) As Task(Of ApiItem)
        If id <= 0 Then Throw New ArgumentOutOfRangeException(NameOf(id))
        Dim uri As New Uri($"https://api.example.com/items/{id}")
        Using response As HttpResponseMessage = Await Client.GetAsync(uri, token)
            response.EnsureSuccessStatusCode()
            Dim body As String = Await response.Content.ReadAsStringAsync(token)
            Dim item As ApiItem = JsonSerializer.Deserialize(Of ApiItem)(body)
            If item Is Nothing OrElse String.IsNullOrWhiteSpace(item.Title) Then
                Throw New InvalidDataException("The service returned incomplete data.")
            End If
            Return item
        End Using
    End Function

    Async Function Main() As Task
        Using source As New CancellationTokenSource(TimeSpan.FromSeconds(10))
            Try
                Dim item As ApiItem = Await FetchItemAsync(1, source.Token)
                Console.WriteLine($"{item.Id}: {item.Title}")
            Catch ex As OperationCanceledException
                Console.WriteLine("The request was cancelled or timed out.")
            Catch ex As HttpRequestException
                Console.WriteLine("The service could not be reached successfully.")
            Catch ex As JsonException
                Console.WriteLine("The service returned invalid JSON.")
            End Try
        End Using
    End Function
End Module
```

`api.example.com` is a placeholder and will not return a real item. Replace it with a documented test API when practicing. Real API calls need endpoint, authentication, and rate-limit rules from that provider.

## Exercises

1. Why should a program generally reuse `HttpClient`?
2. What does `EnsureSuccessStatusCode` do?
3. Why must a successful status code still be followed by data validation?
4. Why is URL encoding necessary for query values?
5. Which HTTP status family often signals a server-side problem?
6. Why can automatic retries be dangerous for a purchase request?

### Exercise answers

1. Reuse avoids repeatedly creating connection handlers and supports efficient connection pooling.
2. It throws when the response status indicates failure rather than success.
3. The server may return malformed, incomplete, or semantically invalid content despite a `2xx` status.
4. Unescaped reserved characters can change the structure or meaning of the query string.
5. `5xx` statuses.
6. A retry might charge the customer twice if the first request succeeded but its response was lost; use idempotency keys and provider guidance.

## Challenge: resilient catalog lookup

Write an async function that fetches a catalog item, passes cancellation through, validates its title and nonnegative price, and returns the item. Handle a not-found status separately from network failure. Keep the `HttpClient` reused.

### Sample solution

```vb
Option Strict On
Imports System.Net
Imports System.Net.Http
Imports System.Text.Json
Imports System.Threading
Imports System.Threading.Tasks

Public Class CatalogItem
    Public Property Title As String
    Public Property Price As Decimal
End Class

Module Program
    Private ReadOnly Client As New HttpClient()

    Async Function FindItemAsync(uri As Uri, token As CancellationToken) As Task(Of CatalogItem)
        Using response As HttpResponseMessage = Await Client.GetAsync(uri, token)
            If response.StatusCode = HttpStatusCode.NotFound Then Return Nothing
            response.EnsureSuccessStatusCode()
            Dim json As String = Await response.Content.ReadAsStringAsync(token)
            Dim item As CatalogItem = JsonSerializer.Deserialize(Of CatalogItem)(json)
            If item Is Nothing OrElse String.IsNullOrWhiteSpace(item.Title) OrElse item.Price < 0D Then
                Throw New InvalidDataException("Catalog item is invalid.")
            End If
            Return item
        End Using
    End Function
End Module
```

The caller should handle `Nothing` as “not found,” cancellation as cancellation, and network or parse failures according to the feature’s recovery policy. Validate that the URI host is an allowed catalog endpoint before calling it if the URI can come from untrusted input.

## Key takeaways

- Reuse `HttpClient` and use asynchronous methods for network I/O.
- Inspect status codes and handle expected outcomes such as not found or rate limiting.
- Dispose each response, pass cancellation, and set suitable timeout behavior.
- Validate response content and encode untrusted query values.
- Protect credentials, use HTTPS, and retry only when operation semantics permit it.

## References

- [HttpClient guidelines](https://learn.microsoft.com/dotnet/fundamentals/networking/http/httpclient-guidelines)
- [Make HTTP requests with HttpClient](https://learn.microsoft.com/dotnet/fundamentals/networking/http/httpclient)
- [HttpResponseMessage](https://learn.microsoft.com/dotnet/api/system.net.http.httpresponsemessage)
- [IHttpClientFactory](https://learn.microsoft.com/dotnet/core/extensions/httpclient-factory)
