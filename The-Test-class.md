The Test class is used to store attributes from each unit test that a fluent object executes. It has six properties that I discuss below.

**Note**: Most tests have one testing input. But some have none (e.g. [Something](https://github.com/b-gonzalez/Fluent-VBA/wiki/Be-and-NotBe-objects#something)) and some have more than one e.g. ([Between](https://github.com/b-gonzalez/Fluent-VBA/wiki/Be-and-NotBe-objects#between))

## Category

A string property that allows a testing category to be associated with a Fluent or FluentOf object.

## FluentPath

A string property containing the value for the fluent path that was used within a test.

## Function name

A string property that holds the name of the function that was used in the fluent path.

## HasEmpty

A boolean property that indicates whether a test object's result property is empty

## HasNull

A boolean property that indicates whether a test object's result property is null

## HigherVal

A variant type property that is a type of testing input. It has a default value of Null. Its default value is overridden when used with methods that require a lowerValue and a higherValue e.g. Between, LengthBetween, etc.

## LowerVal

A variant type property that is a type of testing input. It has a default value of Null. Its default value is overridden when used with methods that require a lowerValue and a higherValue e.g. Between, LengthBetween, etc.

## NegateValue

A boolean property that indicates whether a test object was created by one of the Not classes (e.g. NotBe, NotHave, ShouldNot). If so, its value is set to true and false otherwise.

## Result

A variant property containing the value for the result of the test.

## StrTestValue

A string property that is a string representation of the testing value

## StrTestInput

A string property that is a string representation of the testing (if applicable)

## TestName

A string property that allows a testing name to be associated with a Fluent or FluentOf object.

## TestingValue

A variant property containing the testing value that was used within a test.

## TestingValueSet

A boolean property that indicates whether a test value has been set. It returns true if it has and false otherwise.

## TestingInput

A variant property containing the testing input that was used with a testing method.