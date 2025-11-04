' VBScript Operators Tutorial
' This script demonstrates all types of operators available in VBScript

Option Explicit

' =============================================================================
' SECTION 1: ARITHMETIC OPERATORS
' =============================================================================

WScript.Echo "=== VBScript Operators Tutorial ==="
WScript.Echo ""
WScript.Echo "1. ARITHMETIC OPERATORS:"

Dim a, b, result
a = 15
b = 4

' Basic arithmetic operations
result = a + b     ' Addition
WScript.Echo a & " + " & b & " = " & result

result = a - b     ' Subtraction
WScript.Echo a & " - " & b & " = " & result

result = a * b     ' Multiplication
WScript.Echo a & " * " & b & " = " & result

result = a / b     ' Division (floating point)
WScript.Echo a & " / " & b & " = " & result

result = a \ b     ' Integer division
WScript.Echo a & " \ " & b & " = " & result

result = a Mod b   ' Modulus (remainder)
WScript.Echo a & " Mod " & b & " = " & result

result = a ^ b     ' Exponentiation
WScript.Echo a & " ^ " & b & " = " & result

WScript.Echo ""

' =============================================================================
' SECTION 2: COMPARISON OPERATORS
' =============================================================================

WScript.Echo "2. COMPARISON OPERATORS:"

Dim x, y
x = 10
y = 20

WScript.Echo "x = " & x & ", y = " & y
WScript.Echo "x = y: " & (x = y)       ' Equal to
WScript.Echo "x <> y: " & (x <> y)     ' Not equal to
WScript.Echo "x < y: " & (x < y)       ' Less than
WScript.Echo "x > y: " & (x > y)       ' Greater than
WScript.Echo "x <= y: " & (x <= y)     ' Less than or equal to
WScript.Echo "x >= y: " & (x >= y)     ' Greater than or equal to

' String comparison
Dim str1, str2
str1 = "Apple"
str2 = "Banana"
WScript.Echo """" & str1 & """ < """ & str2 & """: " & (str1 < str2)

WScript.Echo ""

' =============================================================================
' SECTION 3: LOGICAL OPERATORS
' =============================================================================

WScript.Echo "3. LOGICAL OPERATORS:"

Dim condition1, condition2
condition1 = True
condition2 = False

WScript.Echo "condition1 = " & condition1 & ", condition2 = " & condition2
WScript.Echo "condition1 And condition2: " & (condition1 And condition2)
WScript.Echo "condition1 Or condition2: " & (condition1 Or condition2)
WScript.Echo "Not condition1: " & (Not condition1)
WScript.Echo "condition1 Xor condition2: " & (condition1 Xor condition2)

' Practical example with age and income
Dim age, income, isEligible
age = 25
income = 45000

isEligible = (age >= 18) And (income >= 30000)
WScript.Echo "Age: " & age & ", Income: $" & income
WScript.Echo "Eligible for loan: " & isEligible

WScript.Echo ""

' =============================================================================
' SECTION 4: CONCATENATION OPERATORS
' =============================================================================

WScript.Echo "4. CONCATENATION OPERATORS:"

Dim firstName, lastName, fullName
firstName = "John"
lastName = "Doe"

' String concatenation using &
fullName = firstName & " " & lastName
WScript.Echo "Using &: " & fullName

' String concatenation using + (not recommended for strings)
fullName = firstName + " " + lastName
WScript.Echo "Using +: " & fullName

' Concatenating strings and numbers
Dim userName, userID, userInfo
userName = "Alice"
userID = 1001
userInfo = "User: " & userName & " (ID: " & userID & ")"
WScript.Echo userInfo

WScript.Echo ""

' =============================================================================
' SECTION 5: ASSIGNMENT OPERATORS
' =============================================================================

WScript.Echo "5. ASSIGNMENT OPERATORS:"

Dim counter
counter = 10
WScript.Echo "Initial counter: " & counter

' VBScript doesn't have compound assignment operators like +=, -=
' So we use the traditional method
counter = counter + 5
WScript.Echo "After adding 5: " & counter

counter = counter - 3
WScript.Echo "After subtracting 3: " & counter

counter = counter * 2
WScript.Echo "After multiplying by 2: " & counter

counter = counter / 4
WScript.Echo "After dividing by 4: " & counter

WScript.Echo ""

' =============================================================================
' SECTION 6: OPERATOR PRECEDENCE
' =============================================================================

WScript.Echo "6. OPERATOR PRECEDENCE:"

' Demonstrating operator precedence
Dim num1, num2, num3, resultWithoutParens, resultWithParens
num1 = 2
num2 = 3
num3 = 4

resultWithoutParens = num1 + num2 * num3
resultWithParens = (num1 + num2) * num3

WScript.Echo num1 & " + " & num2 & " * " & num3 & " = " & resultWithoutParens & " (multiplication first)"
WScript.Echo "(" & num1 & " + " & num2 & ") * " & num3 & " = " & resultWithParens & " (parentheses first)"

' Complex expression
Dim complexResult
complexResult = 10 + 5 * 2 - 8 / 4
WScript.Echo "10 + 5 * 2 - 8 / 4 = " & complexResult

WScript.Echo ""

' =============================================================================
' SECTION 7: SPECIAL OPERATORS
' =============================================================================

WScript.Echo "7. SPECIAL OPERATORS:"

' Is operator for object comparison
Dim obj1, obj2
Set obj1 = CreateObject("Scripting.Dictionary")
Set obj2 = obj1
Set obj3 = CreateObject("Scripting.Dictionary")

WScript.Echo "obj1 Is obj2: " & (obj1 Is obj2)   ' True - same object reference
WScript.Echo "obj1 Is obj3: " & (obj1 Is obj3)   ' False - different objects

' Like operator for pattern matching
Dim textString
textString = "Hello World"
WScript.Echo """" & textString & """ Like ""Hello*"": " & (textString Like "Hello*")
WScript.Echo """" & textString & """ Like ""*World"": " & (textString Like "*World")
WScript.Echo """" & textString & """ Like ""H?llo*"": " & (textString Like "H?llo*")

WScript.Echo ""

' =============================================================================
' SECTION 8: PRACTICAL EXAMPLES
' =============================================================================

WScript.Echo "8. PRACTICAL EXAMPLES:"

' Example 1: Grade Calculator
Dim score, grade
score = 85

If score >= 90 Then
    grade = "A"
ElseIf score >= 80 Then
    grade = "B"
ElseIf score >= 70 Then
    grade = "C"
ElseIf score >= 60 Then
    grade = "D"
Else
    grade = "F"
End If

WScript.Echo "Score: " & score & " -> Grade: " & grade

' Example 2: Discount Calculator
Dim originalPrice, discountPercent, finalPrice
originalPrice = 100
discountPercent = 15

finalPrice = originalPrice - (originalPrice * discountPercent / 100)
WScript.Echo "Original Price: $" & originalPrice
WScript.Echo "Discount: " & discountPercent & "%"
WScript.Echo "Final Price: $" & finalPrice

' Example 3: Even/Odd Checker
Dim number
number = 17
If number Mod 2 = 0 Then
    WScript.Echo number & " is even"
Else
    WScript.Echo number & " is odd"
End If

WScript.Echo ""

' =============================================================================
' SECTION 9: OPERATOR BEST PRACTICES
' =============================================================================

WScript.Echo "9. BEST PRACTICES:"
WScript.Echo "✓ Use parentheses for clarity in complex expressions"
WScript.Echo "✓ Use & for string concatenation (not +)"
WScript.Echo "✓ Be aware of operator precedence"
WScript.Echo "✓ Use meaningful variable names"
WScript.Echo "✓ Add spaces around operators for readability"
WScript.Echo "✓ Use comparison operators correctly with different data types"

WScript.Echo ""
WScript.Echo "Operators tutorial completed successfully!"

' Clean up objects
Set obj1 = Nothing
Set obj2 = Nothing
Set obj3 = Nothing