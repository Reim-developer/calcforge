/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * Lexical environments and lambda values.
 *
 * A {@link Environment} is a chain of binding frames created by LET
 * and LAMBDA. Lookup walks from the innermost frame outward, so an
 * inner binding shadows an outer one of the same name. A
 * {@link LambdaValue} is a closure: its parameter list, body, and
 * the environment in force where the LAMBDA expression was
 * evaluated. Invoking a lambda evaluates its body in a child of the
 * captured environment, never in the caller's environment.
 */
import type { LambdaParam, Node } from "@/parser/ast";
import type { EvalValue } from "@/engine/types";

/** Marker stored for a LAMBDA parameter the caller omitted. */
export interface OmittedBinding {
  readonly omitted: true;
}

/** The binding value of an omitted optional parameter. */
export const OMITTED: OmittedBinding = { omitted: true };

/** What a binding holds: an evaluated value, or the omitted marker. */
export type BindingValue = EvalValue | OmittedBinding;

/** One binding: its value, and whether it is a LAMBDA parameter. */
export interface Binding {
  readonly value: BindingValue;
  /** True for LAMBDA parameters (ISOMITTED applies only to them). */
  readonly isParam: boolean;
}

/** True when a binding value is the omitted marker. */
export function isOmitted(value: BindingValue): value is OmittedBinding {
  return value === OMITTED;
}

/**
 * A lexical environment: an immutable chain of binding frames.
 * Names are case-insensitive, matching Excel name resolution.
 */
export class Environment {
  private readonly frame: ReadonlyMap<string, Binding>;

  private constructor(
    private readonly parent: Environment | undefined,
    frame: ReadonlyMap<string, Binding>,
  ) {
    this.frame = frame;
  }

  /** The empty environment (no bindings). */
  static empty(): Environment {
    return new Environment(undefined, new Map());
  }

  /** A child environment extended with the given bindings. */
  child(bindings: Iterable<readonly [string, Binding]>): Environment {
    const frame = new Map<string, Binding>();
    for (const [name, binding] of bindings) frame.set(name.toUpperCase(), binding);
    return new Environment(this, frame);
  }

  /**
   * A copy of `lambda` whose captured environment is this
   * environment extended with the lambda bound under `name`
   * (LET self-reference): the lambda body can call itself by
   * name while keeping its original captures. The frame is
   * filled before the lambda escapes, so the chain stays
   * immutable in use.
   */
  withSelf(name: string, lambda: LambdaValue): LambdaValue {
    const frame = new Map<string, Binding>();
    const env = new Environment(this, frame);
    const self: LambdaValue = { ...lambda, env };
    frame.set(name.toUpperCase(), { value: self, isParam: false });
    return self;
  }

  /** The binding for a name, innermost frame first. */
  lookup(name: string): Binding | undefined {
    const key = name.toUpperCase();
    let env: Environment | undefined = this;
    while (env) {
      const binding = env.frame.get(key);
      if (binding) return binding;
      env = env.parent;
    }
    return undefined;
  }
}

/**
 * A lambda value: a closure over its defining environment. A cell
 * holding a lambda displays #CALC! until the lambda is invoked.
 */
export interface LambdaValue {
  readonly kind: "lambda";
  readonly params: readonly LambdaParam[];
  readonly body: Node;
  /** Environment captured where the LAMBDA expression evaluated. */
  readonly env: Environment;
  /** Sheet the LAMBDA expression was evaluated on. */
  readonly sheet: string;
  /** Origin cell of the definition site (implicit intersection). */
  readonly originRow: number;
  readonly originCol: number;
  /** True when the body contains a volatile function call. */
  readonly volatileBody: boolean;
  /**
   * Formula text of the defining expression, when known (defined
   * names created through the API or read from XLSX). The XLSX
   * writer needs it to store a lambda defined name.
   */
  readonly source: string | undefined;
}

/** True when a value is a lambda. */
export function isLambda(v: EvalValue): v is LambdaValue {
  return v.kind === "lambda";
}
