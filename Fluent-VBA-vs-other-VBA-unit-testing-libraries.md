# Arguments for Fluent VBA

Fluent VBA has some advantages over other VBA unit testing libraries. I will list some of the advantages below:

* All of the class modules in Fluent VBA are PublicNotCreatable. This allows Fluent VBA code to be used in external projects.

* Being used in external projects is only possible if the file that contains the class modules is the same as the application trying to reference a file. E.g. an Excel file cannot be used as a reference in an Access project. Fluent VBA's releases have files for four of the five main Office applications: Excel, Access, PowerPoint and Word. The only one it does not include is Outlook. So you can reference all of these files directly in whatever application you choose without needing to build the file yourself. If you would _like_ to build the file yourself from the source files, that is an option as well. The PowerShell scripts in the scripts folder can be used to do this. And while I don't include a file for it, I've confirmed that Fluent VBA can run in Outlook.

* Fluent VBA does not need to be installed. This could be an issue if you're working in an environment where the installation of third party programs is not possible.

* Fluent VBA is the only [fluent](https://en.wikipedia.org/wiki/Fluent_interface) unit testing library available for writing unit tests in VBA.

* Fluent VBA likely has the best docs available of any of the unit testing libraries for VBA. (Most programmers are really bad at writing docs).

* Fluent VBA is the only unit testing library for VBA that provides two similar (but distinct) testing APIs.

* Fluent VBA supports (AFAIK) more events than any other unit testing framework in VBA.

* Fluent VBA is the only unit testing library (AFAIK) that returns non-boolean values (null and empty)

* Fluent VBA is the only unit testing library (AFAIK) that supports custom iterables

* Fluent VBA is the only unit testing library (AFAIK) that supports dynamic data structures (ArrayList, Queue, etc.) in addition to the standard ones (Array, Collection, Dictionary, etc.)

* Fluent VBA is (AFAIK) the only unit testing library that's been compiled to Twin Basic. Over 99% of the tests I've compile and pass in TwinBasic. The tests that do not are likely due to bugs in TwinBasic that will likely be fixed at some point in the future.

* Fluent VBA is (AFAIK) the most extensively tested unit testing library written in VBA.

* Fluent VBA has strong test coverage. In production, testing code is commonly between one-to-one or one-to-three (c.f. Unit Testing Principles, Patterns, and Practices by Vladimir Khorikov.) i.e. there are one to three lines of testing code for every one line of production code. Fluent VBA's testing coverage is currently around one-to-two.

There are three tiers of testing that are used in the 1,500+ tests that the library uses to test itself:

1. One tier is the cFluent and cFluentOf objects that all the tests incorporate for the library to test itself. All of the tests uses both objects to ensure the output is as expected.

1. Another tier is the positive and negative documentation tests. These testing results are used to incorporate all of the Not objects in the testing and ensure that the outputs for all of the inputs are as expected. Both testing methods `Debug.Assert` each individual test. In addition to that, both testing methods use a For and two For-Each loops using Test objects to validate the expected results and various testing attributes.

1. The final tier is a user-defined events tier. This tier taps into user-defined events raised by Fluent VBA's Test object and ensures that the output is as expected and matches the output from the other tiers.

# Arguments for other unit testing frameworks

## One class module / no class modules

Some other unit testing frameworks use either only one class module or no class modules at all. This can feel similar to importing a library in other languages or referencing an external library in VBA. So if someone prefers tightly integrated tests with only one class module, or none at all, Fluent VBA is not a good option. But many other unit testing libraries for VBA are available that can support this scenario. 

**NOTE:** Fluent VBA will likely support the ability to be used as an external reference in the future when Twin Basic supports 100% of its tests.

## Rubberduck VBA Unit Testing

Rubberduck VBA has a powerful Fakes API that has some interesting properties. E.g. you can create a test that fakes a msgbox without actually displaying a msgbox popup. That is not something Fluent VBA is capable of doing. You can read more about Rubberduck VBA's Fakes API [here](https://rubberduckvba.blog/2022/11/26/rubberduck-fakes-gets-an-upgrade/) and [here](https://rubberduckvba.com/Features/Summary?name=FakesApi)