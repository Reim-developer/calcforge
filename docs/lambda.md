# LET, LAMBDA, and higher-order functions

This document specifies named bindings (`LET`), function values
(`LAMBDA`), and the higher-order array functions `MAP`, `REDUCE`,
`SCAN`, `BYROW`, `BYCOL`, `MAKEARRAY`, and `ISOMITTED`. The
function catalog is in [functions.md](functions.md); evaluation
and name resolution are specified in
[formula-language.md](formula-language.md).

## 1. LET

```
LET(name1, value1, [name2, value2, ...], calculation)
```

`LET` binds each name to its value in order and evaluates the
calculation with those bindings in scope. Later bindings may
refer to earlier ones:

```
=LET(x, A1*2, y, x+1, y*3)
```

Rules:

- The argument count is odd and at least 3; otherwise the result
  is `#VALUE!`.
- Names follow Excel's naming rules: letters, digits,
  underscore, and dot, starting with a letter, underscore, or
  backslash, and not confusable with a cell reference (`A1`,
  `R1C1`, `R1C`, `C`, `R`, and similar). An invalid name is
  `#NAME?`.
- Every binding value is evaluated, in order, even when the name
  is never read. A binding whose value is an error makes the
  whole `LET` that error. An array binding that merely contains
  error elements binds successfully.
- A binding holds the evaluated value, not a reference. A
  binding whose value is a range holds that range, and reference
  functions (`INDEX`, `OFFSET`, `SUM`) operate on it as they
  would on the range itself.
- A name may be bound more than once; the later binding shadows
  the earlier one.
- A `LET` name shadows a defined name or a function of the same
  name within its scope. Outside the `LET`, the defined name or
  function applies again.

## 2. LAMBDA

```
LAMBDA([parameter1, parameter2, ...], calculation)
```

`LAMBDA` creates a function value (a closure). The calculation
is the function body; parameters are names under the same rules
as `LET` names. At most 253 parameters are accepted; more is
`#VALUE!`. A duplicate parameter name is `#VALUE!`; an invalid
parameter name is `#NAME?`.

A parameter written in brackets, `[y]`, is optional. The caller
may omit it; inside the body, `ISOMITTED(y)` reports whether it
was omitted, and reading an omitted parameter as a value behaves
as an empty cell (0 in arithmetic).

A lambda captures the bindings in force where the `LAMBDA`
expression is evaluated (lexical scoping): `LET` bindings and
enclosing lambda parameters remain visible inside the body even
when the lambda is invoked elsewhere. Cell references in the
body resolve against the sheet and origin cell of the definition
site.

## 3. Invocation

A lambda value is invoked by following it with an argument list.
The invocable forms are:

- an immediate call: `LAMBDA(x, x+1)(5)` evaluates to 6;
- a `LET`-bound name: `LET(f, LAMBDA(x, x*3), f(4))`;
- a defined name holding a lambda: `FACTORIAL(6)` after
  `defineLambda("FACTORIAL", "LAMBDA(n, IF(n<=1, 1, n*FACTORIAL(n-1)))")`;
- a cell reference holding a lambda: with `LAMBDA(x, x+10)` in
  `A1`, `A1(5)` evaluates to 15. The cell reference must be
  followed immediately by `(`; `A1 (5)` is the intersection
  operator, not a call.

Argument-count rules:

- Fewer arguments than required parameters, or more arguments
  than parameters, is `#VALUE!`.
- Trailing optional parameters may be omitted.
- Invoking a value that is not a lambda is `#VALUE!`; calling
  an unknown name is `#NAME?`.

Name resolution for a call `NAME(args)` proceeds in this order:
a `LET`/`LAMBDA` binding in scope; a registry function; a
defined name holding a lambda; a cell reference holding a
lambda. A defined-name lambda therefore cannot shadow a
built-in function name, while a `LET` binding shadows
everything.

## 4. Lambda values in cells

A formula whose result is a lambda stores the lambda in the
cell. The cell displays `#CALC!` until the lambda is invoked
through the cell reference. Using a lambda where a scalar or an
array is required (arithmetic, comparison, aggregation) is
`#VALUE!`; a lambda produced as an element of an array result
reads as `#CALC!` in that position.

Through the API, `getValue` reports a lambda cell as the error
value `#CALC!`; the lambda itself is retained for invocation.
`TYPE` of a lambda is `#CALC!`. See [api.md](api.md) section 1.

## 5. Recursion

A lambda may call itself by name when it is bound to a defined
name or to a `LET` name; the binding is in scope inside its own
`LAMBDA` value. Mutual recursion through defined names works
the same way.

Recursion is bounded: at most 256 nested lambda invocations are
evaluated. A call that would exceed the limit returns `#CALC!`
instead of overflowing the host stack, and the error propagates
as an ordinary error value. Tail calls are not optimized.

## 6. Higher-order array functions

In each function below, the lambda argument must be a lambda
value; anything else is `#VALUE!`. A lambda whose parameter
count does not match the function's requirement is `#VALUE!`.
An error result inside the lambda occupies its own position in
the output; the remaining elements still compute. A lambda
result inside an array reads as `#CALC!` in that position, and
a 1x1 array result unwraps to its single value.

### 6.1 MAP

```
MAP(array1, [array2, ...], lambda)
```

Applies the lambda element by element. The arrays broadcast to
a common shape under the dynamic-array rules
([dynamic-arrays.md](dynamic-arrays.md)); the lambda takes one
parameter per array. The result has the broadcast shape.

### 6.2 REDUCE

```
REDUCE(initial_value, array, lambda)
```

Folds the array in row-major order: the lambda receives the
accumulator and the next value, starting from the initial
value. The accumulator may be an array; when the lambda returns
an array, that array becomes the accumulator, and an array
final result spills. An error accumulator keeps folding, so the
lambda may recover with `IFERROR`.

### 6.3 SCAN

```
SCAN(initial_value, array, lambda)
```

Like `REDUCE`, but collects every intermediate accumulator. With
scalar accumulators the result has the input array's shape.
Array accumulators stack vertically as blocks, each block as
wide as the widest accumulator, padded with `#N/A`.

### 6.4 BYROW and BYCOL

```
BYROW(array, lambda)
BYCOL(array, lambda)
```

The lambda receives each row (respectively column) of the array
as a one-row (one-column) array. `BYROW` spills a column,
`BYCOL` a row. A lambda result that is a multi-value array is
`#VALUE!` in that position; a 1x1 array result unwraps.

### 6.5 MAKEARRAY

```
MAKEARRAY(rows, cols, lambda)
```

Builds a `rows` by `cols` array; the lambda receives the
1-based row and column indices. Dimensions below 1, or a
product above 8,388,608 cells, are `#VALUE!`.

### 6.6 ISOMITTED

```
ISOMITTED(parameter)
```

Returns TRUE when the named parameter of the enclosing lambda
invocation was omitted by the caller, FALSE when a value was
passed. Any other argument (a literal, a `LET` name, an unknown
name) is `#VALUE!`.

## 7. Dependencies and volatility

Precedent analysis treats `LET` and `LAMBDA` names as local: a
bound name is not a precedent, but the cells its binding value
reads are. The precedents of a formula that calls a defined-name
lambda include the free cell references of the lambda body,
transitively through further named lambdas, so editing a cell a
lambda body reads recalculates its callers.

A lambda whose body contains a volatile function call makes
every caller volatile-affected under the policy in
[formula-language.md](formula-language.md) section 4.1. A
volatile value bound by `LET` propagates the same way.

## 8. XLSX storage

The family is stored with the `_xlfn.` future-function prefix
(`_xlfn.LET`, `_xlfn.LAMBDA`, `_xlfn.MAP`, and so on). A defined
name holding a lambda is stored as a defined name whose body is
the `_xlfn.LAMBDA` expression, and imports back as a callable
lambda. See [xlsx.md](xlsx.md).
