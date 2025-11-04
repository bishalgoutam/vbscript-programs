' VBScript Control Structures Tutorial
' This script demonstrates all control flow structures in VBScript

Option Explicit

' =============================================================================
' SECTION 1: IF...THEN...ELSE STATEMENTS
' =============================================================================

WScript.Echo "=== VBScript Control Structures Tutorial ==="
WScript.Echo ""
WScript.Echo "1. IF...THEN...ELSE STATEMENTS:"

' Simple If statement
Dim temperature
temperature = 75

If temperature > 70 Then
    WScript.Echo "Temperature is " & temperature & "°F - It's warm!"
End If

' If...Else statement
Dim age
age = 17

If age >= 18 Then
    WScript.Echo "Age " & age & ": You can vote!"
Else
    WScript.Echo "Age " & age & ": You cannot vote yet."
End If

' If...ElseIf...Else statement
Dim score
score = 85

If score >= 90 Then
    WScript.Echo "Score " & score & ": Grade A - Excellent!"
ElseIf score >= 80 Then
    WScript.Echo "Score " & score & ": Grade B - Good!"
ElseIf score >= 70 Then
    WScript.Echo "Score " & score & ": Grade C - Average"
ElseIf score >= 60 Then
    WScript.Echo "Score " & score & ": Grade D - Below Average"
Else
    WScript.Echo "Score " & score & ": Grade F - Fail"
End If

' Nested If statements
Dim userType, userAge, message
userType = "premium"
userAge = 25

If userType = "premium" Then
    If userAge >= 21 Then
        message = "Premium adult user - Full access granted"
    Else
        message = "Premium young user - Limited access"
    End If
Else
    If userAge >= 21 Then
        message = "Regular adult user - Standard access"
    Else
        message = "Regular young user - Basic access"
    End If
End If

WScript.Echo "User Access: " & message
WScript.Echo ""

' =============================================================================
' SECTION 2: SELECT CASE STATEMENTS
' =============================================================================

WScript.Echo "2. SELECT CASE STATEMENTS:"

' Basic Select Case
Dim dayOfWeek
dayOfWeek = WeekDay(Now())

Select Case dayOfWeek
    Case 1
        WScript.Echo "Today is Sunday - Weekend!"
    Case 2
        WScript.Echo "Today is Monday - Start of work week"
    Case 3
        WScript.Echo "Today is Tuesday - Getting into the rhythm"
    Case 4
        WScript.Echo "Today is Wednesday - Midweek"
    Case 5
        WScript.Echo "Today is Thursday - Almost weekend"
    Case 6
        WScript.Echo "Today is Friday - TGIF!"
    Case 7
        WScript.Echo "Today is Saturday - Weekend!"
    Case Else
        WScript.Echo "Invalid day"
End Select

' Select Case with ranges
Dim studentGrade
studentGrade = 92

Select Case studentGrade
    Case 90 To 100
        WScript.Echo "Grade " & studentGrade & ": Outstanding performance!"
    Case 80 To 89
        WScript.Echo "Grade " & studentGrade & ": Good work!"
    Case 70 To 79
        WScript.Echo "Grade " & studentGrade & ": Satisfactory"
    Case 60 To 69
        WScript.Echo "Grade " & studentGrade & ": Needs improvement"
    Case Is < 60
        WScript.Echo "Grade " & studentGrade & ": Unsatisfactory"
    Case Else
        WScript.Echo "Invalid grade"
End Select

' Select Case with multiple values
Dim month
month = Month(Now())

Select Case month
    Case 12, 1, 2
        WScript.Echo "Current season: Winter"
    Case 3, 4, 5
        WScript.Echo "Current season: Spring"
    Case 6, 7, 8
        WScript.Echo "Current season: Summer"
    Case 9, 10, 11
        WScript.Echo "Current season: Fall/Autumn"
    Case Else
        WScript.Echo "Invalid month"
End Select

WScript.Echo ""

' =============================================================================
' SECTION 3: FOR...NEXT LOOPS
' =============================================================================

WScript.Echo "3. FOR...NEXT LOOPS:"

' Basic For loop
WScript.Echo "Counting from 1 to 5:"
Dim i
For i = 1 To 5
    WScript.Echo "Count: " & i
Next

' For loop with step
WScript.Echo "Even numbers from 2 to 10:"
For i = 2 To 10 Step 2
    WScript.Echo "Even: " & i
Next

' Countdown loop
WScript.Echo "Countdown from 5 to 1:"
For i = 5 To 1 Step -1
    WScript.Echo "Countdown: " & i
Next

' Practical example: Multiplication table
WScript.Echo "Multiplication table for 7:"
For i = 1 To 10
    WScript.Echo "7 x " & i & " = " & (7 * i)
Next

WScript.Echo ""

' =============================================================================
' SECTION 4: FOR EACH LOOPS
' =============================================================================

WScript.Echo "4. FOR EACH LOOPS:"

' For Each with array
Dim fruits
fruits = Array("Apple", "Banana", "Orange", "Grape", "Mango")

WScript.Echo "Fruits in the basket:"
Dim fruit
For Each fruit In fruits
    WScript.Echo "- " & fruit
Next

' For Each with Dictionary object
Dim dict
Set dict = CreateObject("Scripting.Dictionary")
dict.Add "Name", "John Doe"
dict.Add "Age", 30
dict.Add "City", "New York"
dict.Add "Job", "Engineer"

WScript.Echo "Dictionary contents:"
Dim key
For Each key In dict.Keys
    WScript.Echo key & ": " & dict(key)
Next

WScript.Echo ""

' =============================================================================
' SECTION 5: DO...WHILE AND WHILE...WEND LOOPS
' =============================================================================

WScript.Echo "5. DO...WHILE AND WHILE...WEND LOOPS:"

' Do While loop (condition checked at beginning)
Dim counter
counter = 1
WScript.Echo "Do While loop (1 to 3):"
Do While counter <= 3
    WScript.Echo "Counter: " & counter
    counter = counter + 1
Loop

' Do Until loop
counter = 1
WScript.Echo "Do Until loop (until counter > 3):"
Do Until counter > 3
    WScript.Echo "Counter: " & counter
    counter = counter + 1
Loop

' Do...Loop While (condition checked at end)
counter = 1
WScript.Echo "Do...Loop While (will run at least once):"
Do
    WScript.Echo "Counter: " & counter
    counter = counter + 1
Loop While counter <= 3

' While...Wend loop
counter = 1
WScript.Echo "While...Wend loop:"
While counter <= 3
    WScript.Echo "Counter: " & counter
    counter = counter + 1
Wend

WScript.Echo ""

' =============================================================================
' SECTION 6: LOOP CONTROL (EXIT AND CONTINUE)
' =============================================================================

WScript.Echo "6. LOOP CONTROL:"

' Exit For
WScript.Echo "Finding first number divisible by 7:"
For i = 1 To 50
    If i Mod 7 = 0 Then
        WScript.Echo "Found: " & i
        Exit For
    End If
Next

' Exit Do
WScript.Echo "Exit Do example:"
counter = 1
Do
    If counter = 5 Then
        WScript.Echo "Exiting at counter = " & counter
        Exit Do
    End If
    WScript.Echo "Counter: " & counter
    counter = counter + 1
Loop

WScript.Echo ""

' =============================================================================
' SECTION 7: NESTED LOOPS
' =============================================================================

WScript.Echo "7. NESTED LOOPS:"

' Nested For loops - Multiplication table
WScript.Echo "Partial multiplication table (1-3 x 1-3):"
Dim j
For i = 1 To 3
    For j = 1 To 3
        WScript.Echo i & " x " & j & " = " & (i * j)
    Next
    WScript.Echo "---"
Next

' Pattern printing
WScript.Echo "Star pattern:"
For i = 1 To 4
    Dim stars
    stars = ""
    For j = 1 To i
        stars = stars & "* "
    Next
    WScript.Echo stars
Next

WScript.Echo ""

' =============================================================================
' SECTION 8: PRACTICAL EXAMPLES
' =============================================================================

WScript.Echo "8. PRACTICAL EXAMPLES:"

' Example 1: Password strength checker
Function CheckPasswordStrength(password)
    Dim strength, message
    strength = 0
    
    If Len(password) >= 8 Then strength = strength + 1
    If password <> LCase(password) Then strength = strength + 1
    If password <> UCase(password) Then strength = strength + 1
    
    ' Check for numbers
    For i = 0 To 9
        If InStr(password, CStr(i)) > 0 Then
            strength = strength + 1
            Exit For
        End If
    Next
    
    Select Case strength
        Case 4
            message = "Strong password"
        Case 3
            message = "Good password"
        Case 2
            message = "Fair password"
        Case 1
            message = "Weak password"
        Case Else
            message = "Very weak password"
    End Select
    
    CheckPasswordStrength = message
End Function

Dim testPassword
testPassword = "MyP@ssw0rd"
WScript.Echo "Password '" & testPassword & "' is: " & CheckPasswordStrength(testPassword)

' Example 2: Number guessing game simulation
WScript.Echo "Number guessing simulation:"
Dim targetNumber, guess, attempts
targetNumber = 7
attempts = 0

For guess = 1 To 10
    attempts = attempts + 1
    If guess = targetNumber Then
        WScript.Echo "Found the number " & targetNumber & " in " & attempts & " attempts!"
        Exit For
    ElseIf guess < targetNumber Then
        WScript.Echo "Guess " & guess & " is too low"
    Else
        WScript.Echo "Guess " & guess & " is too high"
    End If
Next

' Example 3: Simple inventory management
WScript.Echo "Inventory check:"
Dim inventory
Set inventory = CreateObject("Scripting.Dictionary")
inventory.Add "Laptops", 5
inventory.Add "Phones", 12
inventory.Add "Tablets", 0
inventory.Add "Monitors", 8

For Each key In inventory.Keys
    Dim quantity
    quantity = inventory(key)
    If quantity = 0 Then
        WScript.Echo key & ": OUT OF STOCK"
    ElseIf quantity < 5 Then
        WScript.Echo key & ": LOW STOCK (" & quantity & " left)"
    Else
        WScript.Echo key & ": IN STOCK (" & quantity & " available)"
    End If
Next

WScript.Echo ""
WScript.Echo "Control structures tutorial completed successfully!"

' Clean up objects
Set dict = Nothing
Set inventory = Nothing