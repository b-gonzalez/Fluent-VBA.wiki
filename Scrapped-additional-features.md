There were several additional features I considered adding that did not get implemented. For a few of these features I left open the possibility of implementing these features at some point in the future. I think such considerations are quite interesting. And they're not something you may typically see in the software development process. So I decided I'd put the scrapped or potential features here. And I'd also put the reasoning behind such decisions.

The structure of these Ideas is as follow:

**Idea (required)**: The Idea under consideration to be implemented in the API

**Details (optional)**: One or more optional details providing additional information

**Pros and Cons (required)**: At least one pro and one con describing reasons to and not to implement an idea. Additional pros and cons are optional.

**Current status (required)**: The current status of an idea based on the considerations above

**Current conclusion (required)**: The current reasoning behind the current status of an idea.

You can see the ideas I've considered (but not implemented) below:

# Idea: Update the API to check for an object, testValue, or Nothing for pExpression's test value to a function

**Details1**: This could be allow the usage of new methods like Something
that could check for whether an objects value is Not Nothing.

**Pro1**: This would allow for a new suite of tests than currently available.

**Con1**: Implementing this change could (and likely would) require large internal
api changes to alternate between value and object types. This would be due
to current restrictions on how these types can be used together in VBA. It
would require implementing property set procedures where applicable and the
inclusion of private methods to support this.

**Current status**: idea scrapped (for now.)

**Current conclusion**: Not worth the time or effort under current considerations.
perhaps that may change in the future

# Idea: Consider adding an AndAlso method so that you can chain tests together

**Detail1**: This can be implemented by using a counter, and a boolean variable

**Detail2**: if the counter is 1, set the boolean variable to the value.
if it's greater than 1, set the boolean variable to itself
and the new value (using the And keyword)

**Pro1**: This would allow adding a new level of flexibility that is arguably
not currently allowed by the tests

**Con1**: I think chaining would be difficult due to needing to return another
interface or a boolean value. How would a parent object determine if it has
a child object?

**Pro2**: Perhaps if the object only gets created in a certain
circumstance, and that object is nothing, then return a boolean?

**Con2**: While this might work, I don't think you'd be able to do this
and keep intellisense. I could not return both an interface and a
boolean from a function. If I don't return an interface then I lose
intellisense.

**Pro3**: I could keep intellisense by only returning interfaces. Instead, the
final boolean value could be calculated when a new method called FullStop
is calculated which only returns a boolean. This would solve the problem
while (arguably) maintaining the fluency of the underlying framework.

    e.g. Result.Should.Be.EqualTo(10).AndAlso.Be.GreaterThan(0).FullStop

**Con3**: While this may work and solve the underlying problems, it also
introduces lots of additional development work, complexity, and
breaking changes to the API.

**Pro4**: While breaking changes to the API would be introduced, the API is
still in early development. So if breaking changes are to be introduced
it should be done now.

**Con4**: While that may be true, adding the AndAlso functionality is somewhat
moot due to being able to write multiple tests using the With keyword

e.g.

     With Result
       Debug.Assert .Should.Be.EqualTo (10)
       Debug.Assert .Should.Be.GreaterThan (0)
     End With

 or

     With Result
        Debug.Assert .Should.Be.EqualTo(10) And .Should.Be.GreaterThan(11)
     End With


**Pro5**: Yes but that does not necessarily provide the same level of fluency
for the framework.

**Current status**: Currently scrapped (for now)

**Current conclusion**: Not worth the time or effort under current considerations.
perhaps that may change in the future

# Idea: Consider implementing an IExpressions interface into cExpressions

**Pro1**: would clean up the internal implementation of the API by preventing
users from directly creating an instance of the cExpressions class directly
and having access to its public

**Con1**: This may be a moot point. Users would still be able to create an
instance of the cExpressions class directly and simply make the type
that of an IExpressions interface. That would provide access to the
methods currnetly available by default in cExpressions

**Pro2**: This would require the implemention of new features to be
implemented in cExpressions due to being required in the interface.

**Con2**: These methods are already implemented in the underlying classes. So if
they were not implemented in cExpressions the underlyig DocumentTests would
fail

**Pro3**: Even if it could be implemented in the underlying document test, that
approach fails if the developer simply omits the test from the design suite.

**Con3**: While that 's true, additional features are not expected to be added.
And even if they are or there are current bugs in the testing suite, these
issues are easily fixed.

**Current status**: idea scrapped.

**Current conclusion:** Not worth the time or effort under current considerations.

# Idea: Consider adding for data structures with multiple values like an array, dictionary, and collection. Consider using a property like TestTheory to do this and check for various data structures

**Pro1**: Would allow the users to test multiple values at a time for a unit test

**Con1**: Is this really necessary? You could iterate through a datastructure
using one test and a loop or use an array of tests and get the same result.

**Current status**: idea scrapped.

**Current conclusion**: Not worth the time or effort under current considerations.
    
# Idea: Consider adding a Precision property to the Meta class

**Detail1**: the precession property will accept a precision level for numeric comparisons
when utilized, it will round certain decimal numbers to that precision.

**Detail2**: Once an initial value is received in the TestValue of Of procedures,
if the precision object is set, it can round the value to the desired
precision

**Detail3**: This rounding should only need to happen once and it can then be passed
to subsequent objects

**Pro1**: This property could be helpful for certain tests where the implementing
value requires a certain level of rounding

**Con1**: This point may be moot. Instead of implementing a precision property, converting
the test value to a string and using the LengthOf method may be a good substitute.

**Con2**: Also, the rounded value could simply be provided to something like the TestValue
and EqualTo methods beforehand

**Current status**: idea scrapped.

**Current conclusion**: Not worth the time or effort under current considerations.

# Idea: Consider renaming the Meta class to Pre
Pro1: The Pre keyword better implies that the class occurs before the tests
The Meta class implies that the properties aren't directly associated with
The tests

**Con1**: Can Pre properties be accessed after a test has occurred?
If so, that point is moot

**Con2**: This would introduce breaking changes into the API.

**Current Status**: Idea scrapped

**Current conclusion**: Not worth the time or effort under current considerations.

