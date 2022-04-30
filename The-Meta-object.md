This page will discuss the various properties and methods in the cMeta object:

## AproximateEqual

The AproximateEqual property accepts a boolean value. It sets truthy evaluation in the EqualTo() method. This can be used for comparing strings to numbers. Or it can be used for comparing long values to double values.

## Epsilon

The epsilon property is the property that can be used with approximate equal evaluations. If the different between two numbers is less than the epsilon, the EqualTo() method will evaluate to true. Internally, cMeta uses a constant called DefaultEpsilon as the default value of the Epsilon property. The value of defaultEpsilon is 0.000001

## Printing

The printing property returns cPrinting objects. These objects are responsible for holding attributes related to printing test results. You can read more about cPrinting objects [here](https://github.com/b-gonzalez/Fluent-VBA/wiki/The-Printing-object).

## TestCount

Returns the number of tests that have been executed. This value is dependent on the TestValue property in cFluent and the Of() property in cFluentOf objects. A gap in the current implementation is to being able to get the number of tests executed for a single test value. You would currently have to update the TestValue property for every additional test you run to get the correct test count. Future implementations will likely update the API so it does not depend on the TestValue being set either by the cFluent or cFluentOf objects.