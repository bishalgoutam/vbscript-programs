' VBScript Variables and Data Types Tutorial
' This script demonstrates the fundamental concepts of variables and data types in VBScript

Option Explicit ' Force variable declaration - best practice

' =============================================================================
' SECTION 1: VARIABLE DECLARATION AND INITIALIZATION
' =============================================================================

WScript.Echo "=== VBScript Variables and Data Types ==="
WScript.Echo ""

' Variable Declaration using Dim keyword
Dim userName
Dim userAge
Dim userSalary
Dim isActive

' Multiple variables in one line
Dim firstName, lastName, fullName

' Initialization
userName = "John Doe"
userAge = 30
userSalary = 50000.50
isActive = True

WScript.Echo "1. Basic Variable Assignment:"
WScript.Echo "Name: " & userName
WScript.Echo "Age: " & userAge
WScript.Echo "Salary: $" & userSalary
WScript.Echo "Active: " & isActive
WScript.Echo ""

' =============================================================================
' SECTION 2: DATA TYPES
' =============================================================================

WScript.Echo "2. VBScript Data Types (All variables are Variant type):"

' String data
Dim stringVar
stringVar = "Hello, VBScript!"
WScript.Echo "String: " & stringVar & " (Type: " & TypeName(stringVar) & ")"

' Numeric data - Integer
Dim integerVar
integerVar = 42
WScript.Echo "Integer: " & integerVar & " (Type: " & TypeName(integerVar) & ")"

' Numeric data - Double
Dim doubleVar
doubleVar = 3.14159
WScript.Echo "Double: " & doubleVar & " (Type: " & TypeName(doubleVar) & ")"

' Boolean data
Dim booleanVar
booleanVar = False
WScript.Echo "Boolean: " & booleanVar & " (Type: " & TypeName(booleanVar) & ")"

' Date data
Dim dateVar
dateVar = Now()
WScript.Echo "Date: " & dateVar & " (Type: " & TypeName(dateVar) & ")"

' Null and Empty
Dim nullVar, emptyVar
nullVar = Null
' emptyVar is automatically Empty when declared
WScript.Echo "Null: " & nullVar & " (Type: " & TypeName(nullVar) & ")"
WScript.Echo "Empty: " & emptyVar & " (Type: " & TypeName(emptyVar) & ")"
WScript.Echo ""

' =============================================================================
' SECTION 3: TYPE CONVERSION FUNCTIONS
' =============================================================================

WScript.Echo "3. Type Conversion Functions:"

Dim numberString, convertedNumber
numberString = "123"
convertedNumber = CInt(numberString)
WScript.Echo "String to Integer: """ & numberString & """ -> " & convertedNumber

Dim numberValue, convertedString
numberValue = 456.78
convertedString = CStr(numberValue)
WScript.Echo "Number to String: " & numberValue & " -> """ & convertedString & """"

' Other conversion functions
WScript.Echo "CDbl(""789.45""): " & CDbl("789.45")
WScript.Echo "CBool(1): " & CBool(1)
WScript.Echo "CBool(0): " & CBool(0)
WScript.Echo "CDate(""2025-11-04""): " & CDate("2025-11-04")
WScript.Echo ""

' =============================================================================
' SECTION 4: CONSTANTS
' =============================================================================

WScript.Echo "4. Constants:"

' Defining constants
Const PI = 3.14159
Const COMPANY_NAME = "TechCorp"
Const MAX_USERS = 100

WScript.Echo "PI: " & PI
WScript.Echo "Company: " & COMPANY_NAME
WScript.Echo "Max Users: " & MAX_USERS
WScript.Echo ""

' =============================================================================
' SECTION 5: VARIABLE SCOPE
' =============================================================================

WScript.Echo "5. Variable Scope Examples:"

' Global variable (script-level)
Dim globalVar
globalVar = "I am global"

Call DemonstrateScope()

Sub DemonstrateScope()
    ' Local variable
    Dim localVar
    localVar = "I am local"
    
    WScript.Echo "Inside subroutine:"
    WScript.Echo "Global variable: " & globalVar
    WScript.Echo "Local variable: " & localVar
End Sub

WScript.Echo "Outside subroutine:"
WScript.Echo "Global variable: " & globalVar
' WScript.Echo "Local variable: " & localVar ' This would cause an error
WScript.Echo ""

' =============================================================================
' SECTION 6: PRACTICAL EXAMPLES
' =============================================================================

WScript.Echo "6. Practical Examples:"

' Example 1: User Information System
Dim empID, empName, empDept, empSalary, empStartDate
empID = 1001
empName = "Alice Johnson"
empDept = "Engineering"
empSalary = 75000
empStartDate = CDate("2023-01-15")

WScript.Echo "Employee Information System:"
WScript.Echo "ID: " & empID
WScript.Echo "Name: " & empName
WScript.Echo "Department: " & empDept
WScript.Echo "Salary: $" & FormatNumber(empSalary, 2)
WScript.Echo "Start Date: " & FormatDateTime(empStartDate, vbShortDate)
WScript.Echo ""

' Example 2: Simple Calculator Variables
Dim num1, num2, sum, difference, product, quotient
num1 = 15
num2 = 4

sum = num1 + num2
difference = num1 - num2
product = num1 * num2
quotient = num1 / num2

WScript.Echo "Simple Calculator:"
WScript.Echo num1 & " + " & num2 & " = " & sum
WScript.Echo num1 & " - " & num2 & " = " & difference
WScript.Echo num1 & " * " & num2 & " = " & product
WScript.Echo num1 & " / " & num2 & " = " & Round(quotient, 2)
WScript.Echo ""

' =============================================================================
' SECTION 7: BEST PRACTICES
' =============================================================================

WScript.Echo "7. Best Practices Demonstrated:"
WScript.Echo "✓ Used Option Explicit"
WScript.Echo "✓ Meaningful variable names"
WScript.Echo "✓ Proper initialization"
WScript.Echo "✓ Type conversion when needed"
WScript.Echo "✓ Constants for fixed values"
WScript.Echo "✓ Comments for documentation"

WScript.Echo ""
WScript.Echo "Script completed successfully!"