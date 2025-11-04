# Variables and Data Types in VBScript

This section covers the fundamental concepts of variables and data types in VBScript.

## 📋 Contents

### 1. Basic Concepts
- Variable declaration with `Dim`
- Variable initialization
- Naming conventions
- Scope (global vs local)

### 2. Data Types
VBScript uses the Variant data type that can hold different kinds of data:

| Data Type | Description | Example |
|-----------|-------------|---------|
| **String** | Text data | `"Hello World"` |
| **Integer** | Whole numbers (-32,768 to 32,767) | `42` |
| **Long** | Large whole numbers | `123456789` |
| **Double** | Floating-point numbers | `3.14159` |
| **Boolean** | True/False values | `True`, `False` |
| **Date** | Date and time values | `#11/4/2025#` |
| **Null** | No valid data | `Null` |
| **Empty** | Uninitialized variable | `Empty` |

### 3. Type Conversion Functions

| Function | Purpose | Example |
|----------|---------|---------|
| `CStr()` | Convert to String | `CStr(123)` → `"123"` |
| `CInt()` | Convert to Integer | `CInt("456")` → `456` |
| `CDbl()` | Convert to Double | `CDbl("3.14")` → `3.14` |
| `CBool()` | Convert to Boolean | `CBool(1)` → `True` |
| `CDate()` | Convert to Date | `CDate("2025-11-04")` |

### 4. Variable Declaration Best Practices

```vbscript
' Always use Option Explicit
Option Explicit

' Use descriptive names
Dim userName, userAge, userEmail

' Initialize variables
userName = "John Doe"
userAge = 25
userEmail = "john@example.com"

' Use constants for fixed values
Const PI = 3.14159
Const COMPANY_NAME = "TechCorp"
```

### 5. Examples Included

1. **01_variables_basics.vbs** - Comprehensive variable and data type examples
2. **02_type_conversion.vbs** - Data type conversion examples
3. **03_constants_demo.vbs** - Working with constants
4. **04_scope_examples.vbs** - Variable scope demonstration

## 🚀 Running the Examples

```bash
# Run from command line
cscript 01_variables_basics.vbs

# Or double-click the .vbs file to run with wscript
```

## 💡 Key Points

- **Always use `Option Explicit`** to force variable declaration
- **VBScript is case-insensitive** but use consistent casing
- **All variables are Variant type** - they can hold any data type
- **Use meaningful variable names** for better code readability
- **Initialize variables** before using them
- **Use constants** for values that don't change

## 🔍 Common Errors to Avoid

1. **Forgetting to declare variables** (use Option Explicit)
2. **Mixing data types** without proper conversion
3. **Using reserved keywords** as variable names
4. **Not initializing variables** before use
5. **Confusing variable scope** (global vs local)

## 📚 Next Steps

After mastering variables and data types, move on to:
- [Operators](../operators/)
- [Control Structures](../control-structures/)
- [Arrays](../arrays/)