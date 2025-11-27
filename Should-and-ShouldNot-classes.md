The cShould and cShoultNot classes both implement the IShould interface. The interface is returned by both the cFluent and cFluentOf classes for the Should and ShouldNot objects that each class implements. I will provide a breakdown of the properties and methods in each interface below:

## Be

The Be property returns an instance of either a cBe or a cNotBe object. This is dependent on whether the Should or ShouldNot object is called. You can see more details on the set of Be objects [here](https://github.com/b-gonzalez/Fluent-VBA/wiki/Be-and-NotBe-objects)

## Have

The Have property returns an instance of either a cHave or a cNotHave object. This is dependent on whether the Should or ShouldNot object is called. You can see more details on the set of Have objects [here](https://github.com/b-gonzalez/Fluent-VBA/wiki/Have-and-NotHave-objects)

## Method notes

ShouldNot objects return the opposite truth values of Should objects. So if a method contained in a should object would return true, the corresponding method in a ShouldNot object would return false.

## Contain()

This method tests to see whether a string argument provided to Contain() is contained within a testing value.

## EndWith()

This method tests to see whether a string argument provided to EndWith() is what the testing value ends with.

## EvaluateTo()

This method checks to see whether an expression provided in the test value evaluates to the value provide to the method.

**NOTE:** `EvaluateTo()` uses the `Evaluate()` function under the hood. This function is only available in Microsoft Excel. So Excel is required as a dependency in order for this function to work correctly.

## StartWith()

This method tests to see whether a string argument provided to StartWith() is what the testing value starts with.