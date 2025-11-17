The Tests class contains properties, methods and user-defined events. 

# Properties, methods, and events

## Properties

### Algorithm property

Sets an enumeration that determines whether the recursive and/or iterative algorithm is used by the properties / methods that support them (e.g. InDataStructure(s), StrTestingInput, StrTestingValue, etc.)

Algorthm supports bitwise flags. So it can be set like so

`Fluent.Meta.Tests.Algorithm = flAlgorithm.flIterative + flAlgorithm.flRecursive`

### ApproximateEqual

The ApproximateEqualproperty accepts a boolean value. It sets truthy evaluation in the EqualTo() method. This can be used for comparing strings to numbers. Or it can be used for comparing long values to double values.

### Count property

Returns the count associated with the number of Test objects

### Epsilon

The epsilon property is the property that can be used with approximate equal evaluations. If the different between two numbers is less than the epsilon, the EqualTo() method will evaluate to true. Internally, cMeta uses a constant called DefaultEpsilon as the default value of the Epsilon property. The value of defaultEpsilon is 0.000001

### Item property

The Tests object has an item property. This Property returns Test objects if provided with an index (one-index based). While this property can be referenced explicitly, the Item property implements the `Attribute Item.VB_UserMemId = 0` directive. So it does not need to be referenced explicitly since it is the default member. You can see that in the examples below:

```vba
Option Explicit

Sub subby1()
    Dim fluent As cFluent
    Dim i As Long
    
    Set fluent = New cFluent
    
    fluent.TestValue = 10
    
    fluent.Should.Be.EqualTo 10
    fluent.Should.Be.GreaterThan 9
    
    'Iterate through Test objects using for loop with explicit Items property
    
    With fluent.Meta
        With .Tests
            For i = 1 To .Count
                Debug.Assert .Item(i).Result
            Next i
        End With

    'Iterate through Test objects using for loop with using Items property as default member
    
        For i = 1 To .Tests.Count
            Debug.Assert .Tests(i).Result
        Next i
    End With
End Sub
```

### SkipDupCheck property

If this property is set to true and the user is listening to a DuplicateTest event, that event will not be raised.

### TestingInfo property

Returns a TestingFunctionsInfo object. You can read more about TestingFunctionsInfo [here](https://github.com/b-gonzalez/Fluent-VBA/wiki/The-TestingFunctionsInfo-class)

### TestStrings property

Returns a TestStrings object. You can read more about TestStrings [here](https://github.com/b-gonzalez/Fluent-VBA/wiki/The-TestStrings-Class).

## Methods

### AddDataStructure

Allows the user to add custom data structures that are now used in the library for usage with some of the data structure methods / properties (e.g. InDataStructure(s), StrTestingInput, StrTestingValue, etc.). 

### AddFromFluent

Adds the tests from a Fluent object

### AddFrom

Adds the tests from a FluentOf object

### AddFrom

Adds the tests from the Tests object that can be contained in either the Fluent or FluentOf objects.

### CheckTest method

The CheckTest method takes one parameter called Test which is a Test object. You can read more about Test objects [here](https://github.com/b-gonzalez/Fluent-VBA/wiki/The-Test-object)

The Test object is added to a private collection within the Tests object.

The CheckTest method always raises the TestCompleted event. The TestPassed and TestFailed method will be raised conditionally based on the value of Test's  Result property.

If Result is true, the TestPassed user-defined event is raised. Otherwise, the TestFailed user-defined event is raised.

### ResetCounter method

Resets the counter associated with the testing objects to zero.

### ResetTestingInfo method

Creates a new instance of the TestingInfo and resets all of the data that was associated with it to zero.

Resets the counter associated with the testing objects to zero.

## Events

### TestCompleted

This event is always raised for every test.

### TestPassed

This event is raised if the test result is True

### TestFailed

This event is raised if the test result is False

### TestUnexpected

This event is raised if the testing value is Null or Empty.

### DuplicateTest

This event is raised if two things are true: 

1. if the FluentPath used in a given test has been used in a previous test. 
2. if the SkipDupCheck property in the Tests class is set to false.