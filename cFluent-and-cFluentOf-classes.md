The cFluent and cFluentOf classes can both be used to create fluent objects that the user can create an instance of. They are mostly the same. The main difference is how the testing value is set.

# Difference between cFluent and cfluentOf objects

The main difference between cFluent and cFluentOf objects is how the test value is provided.

cFluent objects have an explicit testValue property in its public interface. An example of that may look like this:

`dim Fluent as IFluent`

`set Fluent = new cFluent`

`Fluent.TestValue = 5`

cFluentOf objects use a .Of() method to provide the test value in its public interface.

`dim FluentOf as IFluentOf`

`set FluentOf = new cFluentOf`

`Fluent.Of(5)`

The difference is mostly related to flexibility and style of how the tests can be written. If one of the methods feels more natural to you than another, feel free to use that style.

# The Meta property

Both cFluent and cFluentOf objects incorporate cMeta objects. The meta property is located in the cFluent and cFluentOf objects respoectively. The cMeta objects stores test related properties and methods. You can find a breakdown of the various settings in the cMeta object [here](https://github.com/b-gonzalez/Fluent-VBA/wiki/The-Meta-object).

# The Of() method

This method is unique to cFluentOf objects. It is used to set the testing value.

# The Should and ShouldNot objects.

cFluent and cFluentOf objects both incorporate Should and ShouldNot objects. They are located in slightly different places for each of the objects. cFluent objects have these as properties in the main cFluent object. cFluentOf objects have them as properties that are returned by the Of() method. You can read more about the Should and ShouldNot objects [here](https://github.com/b-gonzalez/Fluent-VBA/wiki/Should-and-ShouldNot-objects)

# The TestValue property

This property is unique to cFluent objects. It is used to set the test value.