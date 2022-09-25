This page will discuss the various properties and methods in the cMeta object:

## ApproximateEqual

The ApproximateEqualproperty accepts a boolean value. It sets truthy evaluation in the EqualTo() method. This can be used for comparing strings to numbers. Or it can be used for comparing long values to double values.

## Epsilon

The epsilon property is the property that can be used with approximate equal evaluations. If the different between two numbers is less than the epsilon, the EqualTo() method will evaluate to true. Internally, cMeta uses a constant called DefaultEpsilon as the default value of the Epsilon property. The value of defaultEpsilon is 0.000001

## Printing

The printing property returns cPrinting objects. These objects are responsible for holding attributes related to printing test results. You can read more about cPrinting objects [here](https://github.com/b-gonzalez/Fluent-VBA/wiki/The-Printing-object).

## TestCount

Returns the number of tests that have been executed. This value is incremented every time one of the boolean testing methods within in the API is called.

## TestResult

The TestResult object allows users to create listen to events from the TestResult object. These events are TestPassed and TestFailed. You can read more about the TestResult object [here](https://github.com/b-gonzalez/Fluent-VBA/wiki/The-TestResult-object)