The Test class is used to store attributes from each unit test that a fluent object executes. It has six properties that I discuss below.

**Note**: Most tests have one testing input. But some have none (e.g. [Something](https://github.com/b-gonzalez/Fluent-VBA/wiki/Be-and-NotBe-objects#something)) and some have more than one e.g. ([Between](https://github.com/b-gonzalez/Fluent-VBA/wiki/Be-and-NotBe-objects#between))

## Category

A string property that allows a testing category to be associated with a Fluent or FluentOf object.

## ContinueWithSelfReferentialIfPossible

A boolean property that determines if a testing function should continue with a self-referential data structure if possible. This property is false by default. 

The testing functions where this will be possible will be the ones where recursive or iterative functions are not used in the testing functions. e.g. With a testing function like `Something`, this will be possible since no recursive / iterative algorithms are used in the testing function. But with the `InDataStructure` function, this will not be possible since this function uses recursive / iterative algorithms.

For all tests where self-referential data structures are detected, all of the strTest functions will have null values since recursive / iterative algorithms are required to convert data structures to their string representations (e.g. `strTestValue`, `strTestValuePretty`, `strTestInput`, and `strTestInputPretty`)

## FluentPath

A string property containing the value for the fluent path that was used within a test.

## FunctionName

A string property that holds the name of the function that was used in the fluent path.

## HasEmpty

A boolean property that indicates whether a test object's result property is empty

## HasNull

A boolean property that indicates whether a test object's result property is null

## HasSelfReferential

Indicates whether a data structure provided as a testing value or testing input is self referential. If neither is a data structure then its value is null.

## HigherVal

Returns the higher value when used with testing functions that require a lowerValue and a higherValue e.g. Between, LengthBetween, etc. If one of those testing functions is not used then it returns null.

## LowerVal

Returns the lowervalue when used with testing functions that require a lowerValue and a higherValue e.g. Between, LengthBetween, etc. If one of those testing functions is not used then it returns null.

## NegateValue

A boolean property that indicates whether a test object was created by one of the Not classes (e.g. NotBe, NotHave, ShouldNot). If so, its value is set to true and false otherwise.

## Result

A variant property containing the value for the result of the test.

## StrTestValue

A string property that is a string representation of the testing value. If a self referential data structure is provided as a testing value, then this property returns null.

## StrTestValuePretty

A string property that is a formatted string representation of the testing value. If a data structure is provided as a testing value, all elements, including nested elements are formatted with tabs. If a self referential data structure is provided as a testing value, then this property returns null.

## StrTestInput

A string property that is a string representation of the testing (if applicable). If a self referential data structure is provided as a testing value, then this property returns null.

## StrTestInputPretty

A string property that is a formatted string representation of the testing (if applicable). If a data structure is provided as a testing input, all elements, including nested elements are formatted with tabs.  If a self referential data structure is provided as a testing value, then this property returns null.

## TestingInput

A variant property containing the testing input that was used with a testing method.

## TestingInputIsSelfReferential

A conditionally boolean property that indicates whether a data structure provided as a testing input is self referential. If the testing input is not a data structure then its value is null.

## TestName

A string property that allows a testing name to be associated with a Fluent or FluentOf object.

## TestingValue

A variant property containing the testing value that was used within a test.

## TestingValueIsSelfReferential

A conditionally boolean property that indicates whether a data structure provided as a testing value is self referential. If the testing value is not a data structure then its value is null.

## TestingValueSet

A boolean property that indicates whether a test value has been set. It returns true if it has and false otherwise.

