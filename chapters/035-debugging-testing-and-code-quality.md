# Chapter 035: Debugging, Testing, and Code Quality

Programs rarely work perfectly on the first try. Debugging helps you find why behavior differs from expectations. Tests check that behavior remains correct as code changes. Code-quality habits make problems easier to spot and future changes safer. This chapter introduces a practical workflow using Visual Studio and .NET testing tools.

## Learning goals

You will reproduce a bug, use breakpoints and the debugger, write focused unit tests, test boundary cases, interpret failures, and apply code-quality practices that reduce defects.

## 1. Reproduce and describe the problem

Before changing code, describe the expected behavior and the actual behavior. Record the smallest set of steps that reproduces the issue, sample input, and the observed output or exception. A clear reproduction prevents random edits and gives you a way to verify the fix.

For example:

- Expected: a 10% discount on a subtotal of 50 is 5.
- Actual: the program displays 0.
- Reproduction: call `CalculateDiscount(50D, 0.1D)`.

Check recent changes, configuration, input data, and environment differences. Avoid changing several unrelated lines at once; it makes it difficult to identify which change affected the result.

## 2. Use breakpoints and stepping

In Visual Studio, click in the editor margin to set a breakpoint. Run the application with the debugger. When execution pauses, inspect local variables, parameters, and the call stack. Step over a line to run it without entering called methods; step into to inspect a method; step out to return to its caller. Continue execution after checking the state.

Watch the values immediately before and after the line where they become incorrect. A useful debugging question is: “What is the earliest point where actual state differs from expected state?” This often leads to the real cause instead of patching a symptom.

Conditional breakpoints can pause only when a chosen condition is true. The call stack shows how execution reached the current method. Exception settings can break when an exception is thrown, even if code later catches it. Use these tools to inspect problems rather than adding permanent print statements everywhere.

## 3. Read diagnostics and exceptions

Compiler errors and warnings include a file, line, code, and description. Read the first relevant error and its surrounding lines. One missing delimiter can produce later follow-on errors. Fix a root cause and rebuild before chasing every secondary message.

For runtime exceptions, inspect the exception type, message, stack trace, and inner exception. The stack trace points to the sequence of calls. Do not expose full exception details to end users, but preserve useful diagnostic context in secure development logs.

Warnings often identify unused variables, risky conversions, or unreachable logic. Do not automatically suppress a warning. Understand why it exists, fix the code, or document a justified suppression as narrowly as possible.

## 4. Unit tests check small behavior

A unit test verifies a small unit such as a function or class method, usually without network, file, or UI dependencies. A test has an arrange, act, and assert structure:

1. Arrange the input and system under test.
2. Act by calling the behavior.
3. Assert the expected result.

```vb
<TestClass>
Public Class DiscountCalculatorTests
    <TestMethod>
    Public Sub TenPercentDiscountIsFiveForFifty()
        Dim calculator As New DiscountCalculator()

        Dim actual As Decimal = calculator.CalculateDiscount(50D, 0.1D)

        Assert.AreEqual(5D, actual)
    End Sub
End Class
```

This uses MSTest attributes and assertions. Create a test project that references the application project and includes the appropriate test framework packages. Test methods should be independent and repeatable; they should not rely on being run in a particular order.

## 5. Test boundaries and failures

Test more than the happy path. For a discount function, include zero, a normal value, the maximum permitted rate, a negative price, and an invalid rate. Test exact boundary values and one step on either side. These tests reveal off-by-one and condition errors.

Test exceptions when an invalid argument should be rejected. Test that parsing returns failure for malformed input. For an API client, use a fake or test server instead of depending on a live internet service. For file code, use a temporary directory and clean it up.

Avoid testing private implementation details. Test observable behavior so internal refactoring does not break tests unnecessarily. A useful test name explains the condition and expected result.

## 6. Refactor for testability

A method that reads from the console, calculates a result, and writes a file is difficult to test because it combines several responsibilities. Separate pure calculation from input/output:

```vb
Public Class DiscountCalculator
    Public Function CalculateDiscount(price As Decimal, rate As Decimal) As Decimal
        If price < 0D Then Throw New ArgumentOutOfRangeException(NameOf(price))
        If rate < 0D OrElse rate > 1D Then Throw New ArgumentOutOfRangeException(NameOf(rate))
        Return price * rate
    End Function
End Class
```

The calculation can be tested with ordinary values. The UI can parse and validate user input, then call it. Dependency injection and interfaces can replace external services in tests, as introduced in Chapter 022.

## 7. Code quality habits

Use meaningful names, small cohesive procedures, consistent formatting, and explicit types where they improve clarity. Remove dead code and unused variables. Prefer constants over repeated unexplained values. Avoid duplicating complex rules; centralize them where multiple callers need the same behavior.

Review code for security and data handling. Validate input at boundaries, use parameterized SQL, avoid logging secrets, and ensure errors fail safely. Comments should explain why a decision exists; stale comments are worse than no comments.

Static analyzers and compiler warnings can find common issues early. Treat warnings as feedback, and keep analyzer configuration consistent across the project. Formatting tools help teams focus reviews on behavior instead of whitespace.

## 8. Debugger versus tests

The debugger helps inspect one execution path interactively. Tests preserve examples of expected behavior and can run repeatedly after changes. Use both: a failing test can reproduce a defect, the debugger can reveal the incorrect state, and a new test can prevent regression after the fix.

Do not confuse code coverage with correctness. Coverage indicates which lines ran, not whether the assertions checked meaningful outcomes. A few well-chosen tests for important rules are often more valuable than many tests that assert trivial implementation details.

## Complete example: test a calculator

Production code:

```vb
Public Class DiscountCalculator
    Public Function FinalPrice(price As Decimal, rate As Decimal) As Decimal
        If price < 0D Then Throw New ArgumentOutOfRangeException(NameOf(price))
        If rate < 0D OrElse rate > 1D Then Throw New ArgumentOutOfRangeException(NameOf(rate))
        Return price * (1D - rate)
    End Function
End Class
```

MSTest tests:

```vb
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class DiscountCalculatorTests
    <TestMethod>
    Public Sub NoDiscountKeepsOriginalPrice()
        Dim calculator As New DiscountCalculator()
        Assert.AreEqual(50D, calculator.FinalPrice(50D, 0D))
    End Sub

    <TestMethod>
    Public Sub FullDiscountReturnsZero()
        Dim calculator As New DiscountCalculator()
        Assert.AreEqual(0D, calculator.FinalPrice(50D, 1D))
    End Sub

    <TestMethod>
    Public Sub NegativePriceIsRejected()
        Dim calculator As New DiscountCalculator()
        Assert.ThrowsException(Of ArgumentOutOfRangeException)(
            Sub() calculator.FinalPrice(-1D, 0.1D))
    End Sub
End Class
```

The test framework package and target framework must be configured in the test project. Run tests in Visual Studio Test Explorer or with the project’s supported .NET test command.

## Exercises

1. What information should you record before fixing a bug?
2. What is the difference between stepping into and stepping over?
3. Name the arrange, act, and assert parts of a unit test.
4. Why test values just below, at, and just above a boundary?
5. What does code coverage prove, and what does it not prove?
6. Why separate a calculation from console and file operations?

### Exercise answers

1. Expected behavior, actual behavior, minimal reproduction steps, and relevant input/environment.
2. Step into enters a called method; step over runs that line without entering it.
3. Arrange setup, act on the system, assert the outcome.
4. These values reveal boundary and off-by-one mistakes.
5. It shows which code ran; it does not prove assertions were meaningful or behavior correct.
6. The calculation can be tested independently and reused by different interfaces.

## Challenge: test a pass rule

Create a `PassChecker` with a pass mark of 50. Write tests for 49, 50, 51, and a score above the allowed 100 range. Decide whether the class should reject scores outside 0–100 and test that rule.

### Sample solution

```vb
Public Class PassChecker
    Public Function HasPassed(score As Integer) As Boolean
        If score < 0 OrElse score > 100 Then
            Throw New ArgumentOutOfRangeException(NameOf(score))
        End If
        Return score >= 50
    End Function
End Class

<TestClass>
Public Class PassCheckerTests
    <TestMethod>
    Public Sub FortyNineDoesNotPass()
        Assert.IsFalse(New PassChecker().HasPassed(49))
    End Sub

    <TestMethod>
    Public Sub FiftyPasses()
        Assert.IsTrue(New PassChecker().HasPassed(50))
    End Sub

    <TestMethod>
    Public Sub OneHundredOneIsRejected()
        Assert.ThrowsException(Of ArgumentOutOfRangeException)(
            Sub() New PassChecker().HasPassed(101))
    End Sub
End Class
```

Add a test for 51 and score 0 as well. The domain rule should be documented so another caller does not assume negative scores are valid.

## Key takeaways

- Reproduce a bug and compare expected state with actual state before editing.
- Use breakpoints, stepping, watches, and call stacks to inspect execution.
- Unit tests make expected behavior repeatable and should include boundary and invalid cases.
- Separate pure rules from UI and external I/O to improve testability.
- Coverage is not correctness; meaningful assertions matter.
- Treat warnings, analyzers, and code review as opportunities to improve reliability.

## References

- [Visual Studio debugging](https://learn.microsoft.com/visualstudio/debugger/debugger-feature-tour)
- [Unit testing a .NET class library](https://learn.microsoft.com/dotnet/core/tutorials/testing-with-cli)
- [MSTest](https://learn.microsoft.com/dotnet/core/testing/unit-testing-mstest-intro)
- [Run tests with MSTest](https://learn.microsoft.com/dotnet/core/testing/unit-testing-mstest-running-tests)
