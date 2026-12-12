# Chapter 029: Dates, Culture, and Globalization

Dates and numbers look different around the world. A date such as `04/05/2026` can mean different calendar days depending on the user’s culture. A local time can be ambiguous during daylight-saving transitions. This chapter explains the main .NET date/time types, safe parsing, culture-aware formatting, and the difference between a calendar date and a moment on a timeline.

## Learning goals

You will choose among `DateTime`, `DateTimeOffset`, and `DateOnly`; use culture information; parse fixed formats safely; format for people and machines; and store or exchange time with a clear timezone policy.

## 1. Choose a type that matches the meaning

`DateTime` represents a date and time with a `Kind` that may be `Utc`, `Local`, or `Unspecified`. It is often useful for local calculations or legacy APIs, but the kind can be misunderstood if not set and converted carefully.

`DateTimeOffset` represents a date and time together with an offset from UTC. It identifies an unambiguous point in time and is often a good choice for event timestamps received or stored across time zones:

```vb
Dim createdAt As DateTimeOffset = DateTimeOffset.UtcNow
Console.WriteLine(createdAt.ToString("O"))
```

The offset is not a time-zone rule. Two locations can share an offset now but have different daylight-saving rules later. Use `TimeZoneInfo` when converting between named time zones or applying regional rules.

`DateOnly` represents a calendar date without a time, and `TimeOnly` represents a time of day without a date on modern .NET. They are suitable for birthdays, due dates, or store opening time when a timestamp is not intended. Check the target framework because older .NET targets may not contain these types.

## 2. Get current times intentionally

`DateTime.Now` uses the computer’s local clock; `DateTime.UtcNow` uses UTC. `DateTimeOffset.Now` includes the local offset, and `DateTimeOffset.UtcNow` represents the current instant with a zero offset. For event logs, databases, and APIs, UTC or `DateTimeOffset` often avoids ambiguity:

```vb
Dim recordedAt As DateTimeOffset = DateTimeOffset.UtcNow
```

For displaying to a person, convert to their intended time zone. Avoid storing a local `DateTime` without documenting which zone it uses. Do not assume the server’s local time zone is the user’s time zone.

## 3. Culture affects parsing and formatting

`CultureInfo.CurrentCulture` influences formatting and parsing of numbers, dates, and sorting for the current thread. For user-facing text, current culture is often the appropriate default. For a file format, protocol, or stable machine representation, choose an invariant or explicitly specified culture:

```vb
Imports System.Globalization

Dim displayPrice As String = price.ToString("C", CultureInfo.CurrentCulture)
Dim wirePrice As String = price.ToString(CultureInfo.InvariantCulture)
```

Do not parse machine data with the user’s culture unless the data format says to. A comma decimal separator may be valid for a user in one locale, while a period is required by another API. Use explicit culture and styles at input boundaries.

## 4. Parse dates safely

Use `TryParse` for flexible input when the current culture is intended. Use `TryParseExact` when a format is part of the contract:

```vb
Imports System.Globalization

Dim dueDate As DateTime
Dim valid As Boolean = DateTime.TryParseExact(
    "2026-12-31",
    "yyyy-MM-dd",
    CultureInfo.InvariantCulture,
    DateTimeStyles.None,
    dueDate)
```

The exact format removes ambiguity about month and day order. Multiple exact formats can be supplied when the specification permits more than one. Validate not only format but also business constraints: a due date may need to be in the future, while a birth date cannot be in the future.

## 5. Format values for people and systems

Standard format strings such as `d`, `D`, `g`, and `O` produce common representations. Custom format strings let you specify parts such as year, month, day, and time:

```vb
Dim moment As DateTimeOffset = DateTimeOffset.UtcNow
Console.WriteLine(moment.ToString("D", CultureInfo.CurrentCulture))
Console.WriteLine(moment.ToString("yyyy-MM-dd HH:mm 'UTC'", CultureInfo.InvariantCulture))
Console.WriteLine(moment.ToString("O", CultureInfo.InvariantCulture))
```

`O` is a round-trip format for preserving date/time information. Do not append the text `UTC` to a local time unless you converted it to UTC. Machine formats should be stable; user formats should follow the user’s locale and accessibility requirements.

## 6. Time zones and daylight-saving time

Convert a `DateTimeOffset` to a named time zone using `TimeZoneInfo`:

```vb
Dim utcTime As DateTimeOffset = DateTimeOffset.UtcNow
Dim zone As TimeZoneInfo = TimeZoneInfo.FindSystemTimeZoneById("India Standard Time")
Dim localTime As DateTimeOffset = TimeZoneInfo.ConvertTime(utcTime, zone)
```

Time-zone identifiers can differ by operating system, and invalid or ambiguous local times can occur during daylight-saving changes. Consult available zones on the target platform and handle lookup failures. For scheduled events such as “every Monday at 9 a.m. in a city,” store the local schedule and its named time zone, not only a fixed UTC offset.

## 7. Compare and sort text with culture awareness

Culture affects more than dates. Sorting names for a user may require a culture-aware comparer, while comparing protocol tokens should use ordinal rules. Avoid lowercasing all text as a universal comparison strategy. Use explicit comparison APIs and match the language or protocol contract.

A user’s culture and UI language can differ. `CurrentCulture` is commonly used for data formatting; `CurrentUICulture` helps select localized resources. Keep these responsibilities distinct when building a multilingual application.

Globalization also includes calendars and time conventions. Some cultures use different calendar systems, week starts, digit shapes, or regional names for months. Avoid manually assembling a localized date from hard-coded English month names. Use culture-aware formatting and test representative locales, including right-to-left languages when your interface supports them. Do not assume every month has the same number of days or that a week begins on Sunday.

Persisted values need stable, explicit formats across application versions and locales.

## Complete example: parse and display an appointment

```vb
Option Strict On
Imports System.Globalization

Module Program
    Sub Main()
        Console.Write("Appointment date (yyyy-MM-dd): ")
        Dim input As String = Console.ReadLine()
        Dim parsed As DateTime

        If Not DateTime.TryParseExact(
            input,
            "yyyy-MM-dd",
            CultureInfo.InvariantCulture,
            DateTimeStyles.None,
            parsed) Then
            Console.WriteLine("Use a date such as 2026-12-31.")
            Return
        End If

        Dim appointmentDate As DateOnly = DateOnly.FromDateTime(parsed)
        Console.WriteLine($"Appointment: {appointmentDate.ToString("D", CultureInfo.CurrentCulture)}")
    End Sub
End Module
```

This targets a .NET version that includes `DateOnly`. On an older target, keep a `DateTime` and ensure its time component is treated consistently. Validate that the date is allowed for the appointment domain.

## Exercises

1. Which type is a strong default for recording a timestamp from an external event: `DateTimeOffset` or `DateOnly`?
2. What is the risk of parsing `04/05/2026` without specifying a culture?
3. When should `InvariantCulture` be used?
4. What does the `O` date/time format help preserve?
5. Why is a UTC offset not equivalent to a named time zone?
6. What is the difference between `CurrentCulture` and `CurrentUICulture` in common use?

### Exercise answers

1. `DateTimeOffset`, because it represents a timestamp and its offset; `DateOnly` has no time component.
2. Month/day order can differ, so the same text may be interpreted as different dates.
3. For stable machine-readable formats or comparisons that must not depend on the current user’s locale.
4. It provides a round-trip representation that preserves date/time and offset information where applicable.
5. An offset is a displacement from UTC at one moment; a named zone contains rules that can change with daylight saving and policy.
6. `CurrentCulture` commonly affects data formatting/parsing; `CurrentUICulture` is commonly used to select localized resources.

## Challenge: timestamp conversion

Capture one UTC timestamp, print it in round-trip format, convert it to a named local time zone, and print a user-friendly representation. Handle an unavailable zone with a useful message. Do not label the local value as UTC.

### Sample solution

```vb
Option Strict On
Imports System.Globalization

Module Program
    Sub Main()
        Dim recordedAt As DateTimeOffset = DateTimeOffset.UtcNow
        Console.WriteLine($"Stored UTC: {recordedAt.ToString("O", CultureInfo.InvariantCulture)}")

        Try
            Dim zone As TimeZoneInfo = TimeZoneInfo.FindSystemTimeZoneById("India Standard Time")
            Dim local As DateTimeOffset = TimeZoneInfo.ConvertTime(recordedAt, zone)
            Console.WriteLine($"Local appointment time: {local.ToString("f", CultureInfo.CurrentCulture)}")
        Catch ex As TimeZoneNotFoundException
            Console.WriteLine("The requested time zone is not available on this computer.")
        Catch ex As InvalidTimeZoneException
            Console.WriteLine("The time-zone data on this computer is invalid.")
        End Try
    End Sub
End Module
```

For cross-platform applications, verify time-zone identifiers on each supported operating system or use a platform-aware mapping. The example demonstrates the conversion workflow, not a universal zone ID.

## Key takeaways

- Use `DateTimeOffset` for clear event timestamps, `DateOnly` for calendar dates, and `TimeOnly` for a daily time when supported.
- Culture affects date, number, and text formatting; specify it for machine contracts.
- Use exact parsing when a format must be unambiguous.
- Store instants consistently and convert to named zones for display or scheduling.
- Test daylight-saving, invalid input, and locale-specific behavior.

## References

- [Date and time types](https://learn.microsoft.com/dotnet/standard/datetime/)
- [DateTimeOffset](https://learn.microsoft.com/dotnet/api/system.datetimeoffset)
- [DateOnly and TimeOnly](https://learn.microsoft.com/dotnet/standard/datetime/how-to-use-dateonly-timeonly)
- [CultureInfo](https://learn.microsoft.com/dotnet/api/system.globalization.cultureinfo)
- [Time zones](https://learn.microsoft.com/dotnet/standard/datetime/time-zone-overview)
