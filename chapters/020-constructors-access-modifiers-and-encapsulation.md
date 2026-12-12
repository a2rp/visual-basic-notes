# Chapter 020: Constructors, Access Modifiers, and Encapsulation

An object should start in a valid state and protect the rules that keep it valid. Constructors control how an object is created. Access modifiers control which code can see or change a member. Encapsulation combines these ideas so that callers use a clear public contract while the class protects its internal state.

## Learning goals

You will write constructors, use `Private`, `Public`, and `ReadOnly`, validate values at object boundaries, create properties with controlled setters, and preserve class invariants.

## 1. Constructors initialize objects

A constructor is a special `Sub New` procedure called by `New`:

```vb
Public Class Book
    Public Property Title As String

    Public Sub New(title As String)
        Me.Title = title
    End Sub
End Class

Dim book As New Book("Learning VB")
```

The constructor gives the object required data immediately. `Me` refers to the current instance; here it distinguishes the property from the parameter with a similar name. If you define no constructor, VB provides a default parameterless constructor. Once you define a constructor with parameters, callers must use a constructor you provide; add a parameterless one only when that creation path is valid.

## 2. Validate at the boundary

If every book must have a title, reject missing or blank titles in the constructor:

```vb
Public Sub New(title As String)
    If String.IsNullOrWhiteSpace(title) Then
        Throw New ArgumentException("A title is required.", NameOf(title))
    End If
    Me.Title = title.Trim()
End Sub
```

After construction succeeds, other code can rely on the invariant that `Title` is not blank. A class invariant is a rule that should remain true for every valid instance. Validate inputs at the boundary, and make state changes go through methods that preserve the same rules.

Do not rely only on a UI to validate important data. Objects can be created from tests, imports, APIs, or future screens. Enforce essential business rules in the model or service layer.

## 3. Access modifiers control visibility

Common access modifiers include:

- `Public`: visible to callers allowed to access the type.
- `Private`: visible only inside the containing type or module.
- `Friend`: visible within the same assembly.
- `Protected`: visible to the type and derived classes.
- `Protected Friend` and `Private Protected`: combine assembly and inheritance rules.

Use the narrowest access that meets the design. A private field can store internal state; a public method can expose a safe operation. Avoid public mutable fields because any caller could bypass validation. A class’s public members form its API and should remain understandable and stable.

## 4. Encapsulate state with properties

An auto-property with a public setter is easy to use but lets any caller assign any value. A `Private Set` restricts modification to code inside the class:

```vb
Public Property Status As String
    Get
        Return _status
    End Get
    Private Set(value As String)
        _status = value
    End Set
End Property

Private _status As String = "New"
```

The backing field stores the value. A public read-only property may be changed through controlled methods:

```vb
Public ReadOnly Property Balance As Decimal
    Get
        Return _balance
    End Get
End Property

Private _balance As Decimal
```

The caller can inspect the balance but cannot assign it directly. Methods such as `Deposit` and `Withdraw` make the permitted transitions explicit.

## 5. Read-only data and initialization

A `ReadOnly` field can be assigned at its declaration or in a constructor:

```vb
Private ReadOnly _createdAt As DateTime

Public Sub New()
    _createdAt = DateTime.UtcNow
End Sub
```

Once construction completes, the field cannot be reassigned through ordinary code. Read-only data is useful for identity or creation metadata. A read-only property can still return a mutable object, so “read-only reference” does not necessarily mean that the referenced object cannot change. For immutable designs, consider the whole object graph.

## 6. Constructor overloads and chaining

A class can define more than one constructor, called overloads. Each should create an object that satisfies the same invariants:

```vb
Public Class Member
    Public Property Name As String
    Public Property IsActive As Boolean

    Public Sub New(name As String)
        Me.New(name, True)
    End Sub

    Public Sub New(name As String, isActive As Boolean)
        If String.IsNullOrWhiteSpace(name) Then
            Throw New ArgumentException("Name is required.", NameOf(name))
        End If
        Me.Name = name.Trim()
        Me.IsActive = isActive
    End Sub
End Class
```

`Me.New(...)` delegates to another constructor in the same class. Centralizing initialization prevents one overload from forgetting a rule. Avoid too many constructors with similar parameter lists; named factory methods or an options type may communicate intent better.

## 7. Object initializers and controlled construction

Object initializers (`New Book() With {.Title = ...}`) are convenient when properties can safely be set independently. If a constructor enforces an invariant, do not expose a public setter that lets an initializer violate it afterward. Use a constructor for required values and read-only properties for state that should not be freely changed.

Encapsulation is not about hiding everything. It is about exposing useful operations while keeping the object valid. Avoid adding a method for every field mechanically; expose actions that reflect the domain.

## Complete example: protected bank account

```vb
Option Strict On

Public Class BankAccount
    Private _balance As Decimal
    Private ReadOnly _accountNumber As String

    Public ReadOnly Property AccountNumber As String
        Get
            Return _accountNumber
        End Get
    End Property

    Public ReadOnly Property Balance As Decimal
        Get
            Return _balance
        End Get
    End Property

    Public Sub New(accountNumber As String, openingBalance As Decimal)
        If String.IsNullOrWhiteSpace(accountNumber) Then
            Throw New ArgumentException("Account number is required.", NameOf(accountNumber))
        End If
        If openingBalance < 0D Then
            Throw New ArgumentOutOfRangeException(NameOf(openingBalance))
        End If
        _accountNumber = accountNumber.Trim()
        _balance = openingBalance
    End Sub

    Public Sub Deposit(amount As Decimal)
        If amount <= 0D Then Throw New ArgumentOutOfRangeException(NameOf(amount))
        _balance += amount
    End Sub

    Public Sub Withdraw(amount As Decimal)
        If amount <= 0D Then Throw New ArgumentOutOfRangeException(NameOf(amount))
        If amount > _balance Then Throw New InvalidOperationException("Insufficient funds.")
        _balance -= amount
    End Sub
End Class
```

The account number is fixed, and the balance changes only through validated operations. A production financial system needs much more: concurrency controls, persistence, audit history, currency policy, and security. The example demonstrates object invariants, not production banking.

## Exercises

1. What is the purpose of `Sub New`?
2. Why validate a required title in the constructor rather than only in a screen?
3. Why might `Balance` be a read-only property with a private backing field?
4. What does `Private Set` prevent callers from doing?
5. What is the benefit of constructor chaining with `Me.New(...)`?
6. Explain why an object initializer can be unsafe for a type with strict invariants.

### Exercise answers

1. It initializes a new object and establishes its initial state.
2. The object may be created by other entry points. Central validation protects the invariant no matter who calls it.
3. It prevents callers from bypassing rules; methods can validate deposits and withdrawals.
4. Code outside the containing class cannot assign the property, though it can read the public getter.
5. It centralizes common initialization so every constructor applies the same validation and assignments.
6. If public setters allow arbitrary follow-up values, the initializer can construct an object that violates rules after the constructor returns.

## Challenge: validated course enrollment

Create an `Enrollment` class with student name, course code, and status. Require nonblank name and code in the constructor. Make identifying properties read-only. Allow a method to mark the enrollment complete, and prevent completion if it was already cancelled.

### Sample solution

```vb
Option Strict On

Public Class Enrollment
    Private _isCancelled As Boolean
    Private _isComplete As Boolean

    Public ReadOnly Property StudentName As String
    Public ReadOnly Property CourseCode As String

    Public Sub New(studentName As String, courseCode As String)
        If String.IsNullOrWhiteSpace(studentName) Then
            Throw New ArgumentException("Student name is required.", NameOf(studentName))
        End If
        If String.IsNullOrWhiteSpace(courseCode) Then
            Throw New ArgumentException("Course code is required.", NameOf(courseCode))
        End If
        Me.StudentName = studentName.Trim()
        Me.CourseCode = courseCode.Trim().ToUpperInvariant()
    End Sub

    Public Sub Cancel()
        If _isComplete Then Throw New InvalidOperationException("A completed enrollment cannot be cancelled.")
        _isCancelled = True
    End Sub

    Public Sub Complete()
        If _isCancelled Then Throw New InvalidOperationException("A cancelled enrollment cannot be completed.")
        _isComplete = True
    End Sub
End Class
```

The private fields hold state; public methods control state transitions. A richer version could expose a read-only status property and make repeated calls idempotent according to the application’s rules.

## Key takeaways

- Constructors establish valid initial state, and overloads should share initialization rules.
- Access modifiers define what callers can see or change; use the narrowest appropriate visibility.
- Encapsulation protects invariants through private state and controlled methods or properties.
- Read-only data can be assigned during construction, but referenced objects may still be mutable.
- Use object initializers only when public setters cannot violate important rules.

## References

- [Constructors](https://learn.microsoft.com/dotnet/visual-basic/programming-guide/language-features/objects-and-classes/object-lifetime-how-objects-are-created-and-destroyed)
- [Access levels](https://learn.microsoft.com/dotnet/visual-basic/programming-guide/language-features/declared-elements/access-levels)
- [Properties](https://learn.microsoft.com/dotnet/visual-basic/programming-guide/language-features/procedures/properties)
- [ReadOnly keyword](https://learn.microsoft.com/dotnet/visual-basic/language-reference/modifiers/readonly)
