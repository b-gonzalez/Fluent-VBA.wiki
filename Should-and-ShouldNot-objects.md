The cShould and cShoultNot objects both implement the IShould interface. The interface is returned by both the cFluent and cFluentOf objects for the Should and ShouldNot objects that each class implements. I will provide a breakdown of the properties and methods in each interface below:

## Be

The Be property returns an instance of either a cBe or a cNotBe object. This is dependent on whether the Should or ShouldNot object is called.

## Have

The Have property returns an instance of either a cHave or a cNotHave object. This is dependent on whether the Should or ShouldNot object is called.

## Contain()

This method tests to see whether a string argument provided to Contain() is contained within a testing value. The value returned by this method depends on whether the Should or ShouldNot property is used. 

## EndWith()

This method tests to see whether a string argument provided to EndWith() is what the testing value ends with. The value returned by this method depends on whether the Should or ShouldNot property is used. 

## EvaluateTo()

This method checks to see whether an expression provided in the test value evaluates to the parameter provided to EvaluateTo(). The value returned by this method depends on whether the Should or ShouldNot property is used. 

## StartWith()

This method tests to see whether a string argument provided to StartWith() is what the testing value starts with. If that's true, the method returns true. Otherwise it returns false.