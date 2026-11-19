## Introduction

Fluent VBA implements lots of different tests to test itself. Most of the testing code is in the mTests module with some additional testing code being in the zEvents class module. You can see all of the tests that Fluent VBA uses to test itself [here](https://github.com/b-gonzalez/Fluent-VBA/blob/main/Source/mTests.bas) and [here](https://github.com/b-gonzalez/Fluent-VBA/blob/main/Source/zEvents.cls)

**NOTE:** The tests that use ArrayLists require .NET Framework 3.5 to run. If it is not installed, VBA will throw an exception. If you do not have it installed, you can read about how to install it [here](https://stackoverflow.com/a/56430192/16864869)

## Testing structure

Fluent VBA has two similar but distinct testing objects: Fluent objects and FluentOf objects. Since there are two objects, both of these objects are used to test and validate each other. And both tests are linked to user-defined events that help test, cross-check, and validate the testing functionality of Fluent VBA.

## Equality tests

Most of the tests use the EqualTo() method to ensure that the correct result is returned. Because of this, I wrote a number of tests using the EqualTo() method is working correctly and returning the correct value it is expected to return.

These tests also use a For and two For-Each loops using Test objects to validate the expected results and various testing attributes.

## Testing functions tests

Each testing method has an a method with a set of tests associated with it. E.g. the EqualTo() method has a function called EqualToTests() which contain the tests for the EqualTo() function. Most testing methods have five sections: Positive documentation tests, negative documentation tests, positive null documentation tests, negative null documentation tests, and empty tests. A few testing methods (I believe OneOf() and SameTypeAs()) do not have null tests. This is because the testing method return null when either the testing input or testing value is a value that does not make sense. OneOf() and SameTypeAs() are both capable of accepting any value of any type. So there is no input that can be provided to them which does not make sense. And hence, they do not return null for this reason.

## twinBASIC tests

Some of the tests I've written don't work correctly in twinBASIC. Currently, twinBASIC is capable of correctly running +98% of the tests. Some of the testing methods are or are not run based on a boolean value in mTests called G_TB_SKIP. The testing functions that are conditionally run based on this value are: ErroneousTests, ErorrDescriptionOfTests, ErrorNumberOfTests, and ProcedureTests. In some cases, some instances of these tests can run without error while others cannot. For simplicity, I just conditionally run all the tests in the testing methods based on the value of G_TB_SKIP.

The reason for this is due to a [known issue with TwinBasic](https://github.com/twinbasic/twinbasic/issues/56#issuecomment-5955094770) that's been outstanding for years. My affected tests will not be able to correctly run in TwinBasic until this issue is fixed.

## cleanString tests

Clean string tests are tests that are related to various aspects of string cleaning. These were originally in the Misc. tests section. But they got large enough that putting them in their own function made sense.

## Misc. tests

Misc tests contains tests that don't fit with the testing structure that all of the other tests incorporate.