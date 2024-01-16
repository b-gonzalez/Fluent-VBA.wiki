## Introduction

Fluent VBA implements lots of different tests to test itself. Most of the testing code is in the mTests module with some additional testing code being in the zUdeTests class module. It currently integrates hundreds of tests. You can see all of the tests that Fluent VBA uses to test itself [here](https://github.com/b-gonzalez/Fluent-VBA/blob/main/Source/mTests.bas) 

## Testing structure

Fluent VBA has two similar but distinct testing objects: Fluent objects and FluentOf objects. Since there are two objects, both of these objects are used to test and validate each other. And both tests are linked to user-defined events that help test, cross-check, and validate the testing functionality of Fluent VBA.

## Equality tests

Most of the tests use the EqualTo() method to ensure that the correct result is returned. Because of this, I wrote a number of tests using the EqualTo() method is working correctly and returning the correct value it is expected to return.

These tests also use a For and two For-Each loops using Test objects to validate the expected results and various testing attributes.

## Documentation tests

The mTests module has a DocumentationTests sub that contains several dozen tests. These tests document the various objects and methods in the API by using them in the tests. This is broken down into two types of documentation tests: positiveDocumentationTests and negativeDocumentationTests. The negativeDocumentationTests check the opposite of what the positiveDocumenationTests test for. They are there to ensure that tests don't pass due to false positives. A test that should evaluate to false may pass simply because the default data type of the boolean is false. Not because the test evaluates as it should for example. If there was some issue with the framework and this happened in a positive test, it would be caught in the corresponding negative test. And vice versa.

These tests also use a For and two For-Each loops using Test objects to validate the expected results and various testing attributes.

## Misc. tests

I have a few different example subs that are available. These example subs give an idea as to the flexibility of how tests should be written. These tests were tests I had when I first created the library and may no longer work.

In addition to the example tests, the last "test" I have is the fluentExample test. This is the example that I use on the main page of the Fluent VBA repository. I also have the returnVal helper function which it uses. This function just returns the parameter provided to it as an input.