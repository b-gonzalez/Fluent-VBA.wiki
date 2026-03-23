# Arguments for Fluent VBA

Fluent VBA has some advantages over other VBA unit testing libraries. I will list some of the advantages below:

* Fluent VBA does not need to be installed.

* Fluent VBA is the only [fluent](https://en.wikipedia.org/wiki/Fluent_interface) unit testing library available for writing unit tests in VBA.

* Fluent VBA is the only unit testing library for VBA that provides three similar (but distinct) client APIs.

* Fluent VBA is the only unit testing library that uses a [many-valued logic system](https://en.wikipedia.org/wiki/Many-valued_logic) (True, False, Null and Empty)

* Fluent VBA is the only unit testing library that supports multiple custom iterables (I expect that most don't even support one.)

* Fluent VBA is the only unit testing library that supports bitwise flags.

* Fluent VBA likely supports more events than any other unit testing framework for VBA.

* Fluent VBA likely has the best docs available of any of the unit testing libraries for VBA.

* Fluent VBA likely has the strongest data structure support of any unit testing library for VBA.

* Fluent VBA is likely the only unit testing library that can accept self-referential data structures as an input without throwing a stack overflow error or getting stuck in an infinite loop.

* Fluent VBA has strong test coverage. In production, testing code coverage is commonly between one-to-one or one-to-three (c.f. Unit Testing Principles, Patterns, and Practices by Vladimir Khorikov.) i.e. there are one to three lines of testing code for every one line of production code. Fluent VBA's testing coverage from the tests that it uses to test itself is currently around one-to-two.

* Fluent VBA is probably the most extensively tested unit testing library written in VBA.

There are three tiers of testing that are used in the nearly 1,900 tests that the library uses to test itself:

1. One tier is the cFluent and cFluentOf objects that all the tests incorporate for the library to test itself. All of the tests use both objects to ensure the output is as expected.

1. Another tier is the positive and negative documentation tests. These testing results are used to incorporate all of the Not objects in the testing and ensure that the outputs for all of the inputs are as expected. Both testing methods `Debug.Assert` each individual test. In addition to that, both testing methods use a For and two For-Each loops using Test objects to validate the expected results and various testing attributes.

1. The final tier is a user-defined events tier. This tier taps into user-defined events raised by Fluent VBA's Test object and ensures that the output is as expected and matches the output from the other tiers.

## A note on VBA unit testing libraries that do not have extensive testing

I would exercise caution with libraries that do not have extensive testing. I have, at this point, likely fixed hundreds of bugs within this library. And I almost certainly would not have caught many of them without extensive testing. Libraries that aren't extensively tested likely have hidden bugs that will pop up at some point. This is not to say that Fluent VBA is bug free because that is almost certainly not true. The best I can do is try to minimize the chances that bugs are in the library. And when they do pop up, add tests so that if they pop up again they will be immediately flagged.

# Arguments for other unit testing frameworks

## One class module / no class modules

Some other unit testing frameworks use either only one class module or no class modules at all. This can feel similar to importing a library in other languages or referencing an external library in VBA. Fluent VBA now offers a library that's compiled using TwinBASIC. So using this can provide a similar experience. But if someone prefers tightly integrated tests with only one class module, or none at all, Fluent VBA may not a good option. But many other unit testing libraries for VBA are available that can support this scenario. 

**NOTE:** Most of the tests (I believe +98%) can pass when running using the TwinBASIC dll. I'm hoping that one day I'll be able to run 100% of the tests but that is currently out of my control.

## Extensive method chaining

Fluent VBA has been criticized for extensive method chaining. People would prefer a library with only one or perhaps two chained methods. Fluent VBA testing functions commonly have three. And some functionality within the Meta object may even have more than that. While this criticism is valid, it is very easy to work around it. You can use the With statement with Fluent / FluentOf objects, you can use helper functions, etc. You can always go from more chained methods to less but not vice versa. 

Still, I think some people would argue that they shouldn't need to do that. And their criticism is more related to what they feel is a fundamental design issue with the API. Unlike many VBA projects, Fluent VBA was designed in an extremely modular way. The testing functions are not tightly coupled with the client API for example. I have done proof of concept testing with additional client APIs that do not require Fluent or FluentOf objects. And it would not be particularly difficult to design a new client API with only one or two method chain calls. 

The bigger issue is in relation to testing. The tests _are_ tightly coupled with Fluent and FluentOf objects. But they do not need to be. I have done a proof of concept with dynamic tests that could support multiple different client APIs. The major effort in refactoring the tests to support this could be significant. But perhaps that's something I'll explore at some point in the future.

## Rubberduck VBA

From what I've seen, Rubberduck is the only other unit testing library for VBA that you should consider using. While they're both unit testing libraries, Rubberduck's and Fluent VBA's testing functionality mostly don't overlap. You can see a brief description of some neat offerings from Rubberduck below:

### Fakes API

Rubberduck VBA has a powerful Fakes API that has some interesting properties. E.g. you can create a test that fakes a msgbox without actually displaying a msgbox popup. That is not something Fluent VBA is capable of doing. You can read more about Rubberduck VBA's Fakes API [here](https://rubberduckvba.blog/2022/11/26/rubberduck-fakes-gets-an-upgrade/) and [here](https://rubberduckvba.com/Features/Summary?name=FakesApi)

### Rubberduck with Moq

Rubberduck VBA recently added Moq support to their add-in. This allows powerful testing capabilities with COM objects. You can read more about what they've done with Moq [here](https://github.com/rubberduck-vba/Rubberduck/wiki/VBA-Moq-Mocking-Framework).