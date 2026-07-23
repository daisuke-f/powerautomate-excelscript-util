#!/usr/bin/env node

import {
  mkdirSync,
  readFileSync,
  writeFileSync,
} from "node:fs";
import { basename, extname, resolve } from "node:path";
import ts from "typescript";

const OSTS_VERSION = "0.3.0";

function formatDiagnostics(diagnostics) {
  return diagnostics
    .map((diagnostic) => {
      const message = ts.flattenDiagnosticMessageText(
        diagnostic.messageText,
        "\n"
      );

      if (!diagnostic.file || diagnostic.start === undefined) {
        return message;
      }

      const position = diagnostic.file.getLineAndCharacterOfPosition(
        diagnostic.start
      );
      return `${diagnostic.file.fileName}:${position.line + 1}:${
        position.character + 1
      } ${message}`;
    })
    .join("\n");
}

function findMainFunction(sourceFile) {
  const mainFunction = sourceFile.statements.find(
    (statement) =>
      ts.isFunctionDeclaration(statement) &&
      statement.name?.text === "main" &&
      statement.body
  );

  if (!mainFunction) {
    throw new Error("A top-level main function with a body was not found.");
  }

  return mainFunction;
}

function getParameterName(parameter, sourceFile) {
  if (!ts.isIdentifier(parameter.name)) {
    throw new Error(
      `The main function only supports simple parameter names: ${parameter.name.getText(
        sourceFile
      )}`
    );
  }

  return parameter.name.text;
}

function literalUnionToSchema(members) {
  if (members.every((member) => member.isStringLiteral())) {
    return {
      type: "string",
      enum: members.map((member) => member.value),
    };
  }

  if (members.every((member) => member.isNumberLiteral())) {
    return {
      type: "number",
      enum: members.map((member) => member.value),
    };
  }

  if (
    members.every((member) => member.flags & ts.TypeFlags.BooleanLiteral)
  ) {
    return { type: "boolean" };
  }

  return undefined;
}

function typeToSchema(
  type,
  checker,
  ancestors = new Set(),
  omitUndefined = false
) {
  if (type.isUnion()) {
    const members = omitUndefined
      ? type.types.filter(
          (member) => !(member.flags & ts.TypeFlags.Undefined)
        )
      : type.types;

    if (members.length === 1) {
      return typeToSchema(members[0], checker, ancestors);
    }

    const literalUnionSchema = literalUnionToSchema(members);
    if (literalUnionSchema) {
      return literalUnionSchema;
    }
  }

  if (type.flags & ts.TypeFlags.String) {
    return { type: "string" };
  }
  if (type.flags & ts.TypeFlags.Number) {
    return { type: "number" };
  }
  if (type.flags & ts.TypeFlags.Boolean) {
    return { type: "boolean" };
  }
  if (type.flags & ts.TypeFlags.StringLiteral) {
    return { type: "string", enum: [type.value] };
  }
  if (type.flags & ts.TypeFlags.NumberLiteral) {
    return { type: "number", enum: [type.value] };
  }
  if (type.flags & ts.TypeFlags.Unknown) {
    return {};
  }
  if (type.flags & ts.TypeFlags.Void) {
    return undefined;
  }
  if (type.flags & ts.TypeFlags.NonPrimitive) {
    return { type: "object", properties: {} };
  }

  if (checker.isArrayType(type)) {
    const typeArguments = checker.getTypeArguments(type);
    const elementType = typeArguments[0];

    if (!elementType) {
      throw new Error(
        `Could not get the array element type: ${checker.typeToString(type)}`
      );
    }

    return {
      type: "array",
      items: typeToSchema(elementType, checker, ancestors),
    };
  }

  if (checker.isTupleType(type)) {
    const elementTypes = checker.getTypeArguments(type);
    const elementSchemas = elementTypes.map((elementType) =>
      typeToSchema(elementType, checker, ancestors)
    );
    const firstSchema = JSON.stringify(elementSchemas[0]);

    if (
      elementSchemas.length === 0 ||
      !elementSchemas.every(
        (elementSchema) => JSON.stringify(elementSchema) === firstSchema
      )
    ) {
      throw new Error(
        `Tuples with different element types are not supported: ${checker.typeToString(
          type
        )}`
      );
    }

    return {
      type: "array",
      items: elementSchemas[0],
    };
  }

  if (type.flags & ts.TypeFlags.Object) {
    if (ancestors.has(type)) {
      throw new Error(
        `Recursive object types are not supported: ${checker.typeToString(
          type
        )}`
      );
    }

    const nextAncestors = new Set(ancestors);
    nextAncestors.add(type);
    const properties = {};
    const required = [];

    for (const property of checker.getPropertiesOfType(type)) {
      const declaration =
        property.valueDeclaration ?? property.declarations?.[0];
      if (!declaration) {
        continue;
      }

      const propertyType = checker.getTypeOfSymbolAtLocation(
        property,
        declaration
      );
      const isOptional = Boolean(property.flags & ts.SymbolFlags.Optional);
      properties[property.name] = typeToSchema(
        propertyType,
        checker,
        nextAncestors,
        isOptional
      );

      if (!isOptional) {
        required.push(property.name);
      }
    }

    return {
      type: "object",
      properties,
      ...(required.length > 0 ? { required } : {}),
    };
  }

  throw new Error(
    `This Office Scripts public type is not supported: ${checker.typeToString(type)}`
  );
}

function getDocumentation(symbol, checker) {
  return symbol
    ? ts.displayPartsToString(symbol.getDocumentationComment(checker))
    : "";
}

function createParameterInfo(inputPath) {
  const compilerOptions = {
    target: ts.ScriptTarget.ESNext,
    module: ts.ModuleKind.ESNext,
    strict: true,
    noEmit: true,
    skipLibCheck: true,
  };
  const program = ts.createProgram([inputPath], compilerOptions);
  const sourceFile = program.getSourceFile(inputPath);

  if (!sourceFile) {
    throw new Error(`Could not read the TypeScript file: ${inputPath}`);
  }

  const syntacticDiagnostics = program.getSyntacticDiagnostics(sourceFile);
  if (syntacticDiagnostics.length > 0) {
    throw new Error(formatDiagnostics(syntacticDiagnostics));
  }

  const checker = program.getTypeChecker();
  const mainFunction = findMainFunction(sourceFile);
  const signature = checker.getSignatureFromDeclaration(mainFunction);

  if (!signature) {
    throw new Error("Could not get the type signature of the main function.");
  }

  const mainSymbol = mainFunction.name
    ? checker.getSymbolAtLocation(mainFunction.name)
    : undefined;
  const description = getDocumentation(mainSymbol, checker);
  const signatureSymbols = signature.getParameters();
  const parameters = mainFunction.parameters.map((parameter, index) => {
    const name = getParameterName(parameter, sourceFile);
    const symbol = signatureSymbols[index];

    if (!parameter.type) {
      throw new Error(
        `The main function parameter "${name}" has no type annotation.`
      );
    }

    return {
      name,
      comment: getDocumentation(symbol, checker),
      optional: Boolean(parameter.questionToken || parameter.initializer),
      type: checker.getTypeFromTypeNode(parameter.type),
    };
  });

  if (
    parameters.length === 0 ||
    mainFunction.parameters[0].type?.getText(sourceFile) !==
      "ExcelScript.Workbook"
  ) {
    throw new Error(
      "The first parameter of the main function must be ExcelScript.Workbook."
    );
  }

  const userParameters = parameters.slice(1);
  const properties = {};

  for (const parameter of userParameters) {
    properties[parameter.name] = typeToSchema(parameter.type, checker);
  }

  const parameterSchema =
    userParameters.length === 0
      ? {
          type: "object",
          default: {},
          "x-ms-visibility": "internal",
        }
      : {
          type: "object",
          required: userParameters
            .filter((parameter) => !parameter.optional)
            .map((parameter) => parameter.name),
          properties,
        };

  let returnType = checker.getReturnTypeOfSignature(signature);
  const isAsync = mainFunction.modifiers?.some(
    (modifier) => modifier.kind === ts.SyntaxKind.AsyncKeyword
  );
  if (isAsync) {
    returnType = checker.getAwaitedType(returnType) ?? returnType;
  }

  const resultSchema = typeToSchema(returnType, checker);
  const returnSchema = resultSchema
    ? {
        type: "object",
        properties: {
          result: resultSchema,
        },
      }
    : { type: "object", properties: {} };

  return {
    description,
    parameterInfo: {
      version: 1,
      originalParameterOrder: userParameters.map((parameter, index) => ({
        name: parameter.name,
        index,
      })),
      parameterSchema,
      returnSchema,
      signature: {
        comment: description,
        parameters: parameters.map((parameter) => ({
          name: parameter.name,
          comment: parameter.comment,
        })),
      },
    },
  };
}

function convertFile(inputPath, outputDirectory) {
  const code = readFileSync(inputPath, "utf8").replace(/^\uFEFF/, "");
  const metadata = createParameterInfo(inputPath);
  const outputPath = resolve(
    outputDirectory,
    `${basename(inputPath, extname(inputPath))}.osts`
  );
  const osts = {
    version: OSTS_VERSION,
    body: code.replace(/\r?\n/g, "\r\n"),
    description: metadata.description,
    noCodeMetadata: "",
    parameterInfo: JSON.stringify(metadata.parameterInfo),
    apiInfo: JSON.stringify({
      variant: "synchronous",
      variantVersion: 2,
    }),
  };

  writeFileSync(outputPath, JSON.stringify(osts), "utf8");
  console.log(`${inputPath} -> ${outputPath}`);
}

function parseArguments(arguments_) {
  if (arguments_.length < 2) {
    throw new Error(
      "Usage: convert-to-osts.mjs <input.ts>... <output-directory>"
    );
  }

  const inputPaths = arguments_
    .slice(0, -1)
    .map((inputPath) => resolve(process.cwd(), inputPath));
  const outputDirectory = resolve(
    process.cwd(),
    arguments_[arguments_.length - 1]
  );

  for (const inputPath of inputPaths) {
    if (extname(inputPath).toLowerCase() !== ".ts") {
      throw new Error(`Not a TypeScript file: ${inputPath}`);
    }
  }

  return { inputPaths, outputDirectory };
}

try {
  const { inputPaths, outputDirectory } = parseArguments(
    process.argv.slice(2)
  );
  mkdirSync(outputDirectory, { recursive: true });

  for (const inputPath of inputPaths) {
    convertFile(inputPath, outputDirectory);
  }
} catch (error) {
  console.error(error instanceof Error ? error.message : error);
  process.exitCode = 1;
}
