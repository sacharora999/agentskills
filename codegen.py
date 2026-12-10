
import ast

from code_validator import validate_code, ALLOWED


def generate_code(client, model, instructions):

    max_attempts = 3

    allowed_modules = ", ".join(sorted(ALLOWED))

    # 1. Prepare system prompt
    system_prompt = f"""
You are an expert Python developer specializing
in pandas and openpyxl.

Generate a complete, standalone, executable
Python script based on the supplied skill
instructions and reference files.

MANDATORY RULES:

1. Return only executable Python code.
2. Do not include Markdown code fences.
3. Ensure valid Python syntax.
4. Follow all business rules exactly.
5. Preserve the required output format.
6. Accept input_dir, output_dir and report_date
   as positional command-line arguments.
7. Generate exactly one file named report.xlsx
   inside output_dir.

PYTHON CODE QUALITY:

1. Use dictionary-style access for pandas columns
   containing spaces or special characters.

   Correct:
       row["Credit Line"]
       row["Customer Name"]

   Incorrect:
       row.Credit Line
       row.Customer Name

2. Prefer iterrows() when accessing columns
   using their original names.
3. Ensure all variables are defined before use.
4. Ensure all required libraries are imported.
5. Validate mandatory input files and columns.
6. Handle missing values appropriately.
7. Do not generate incomplete code or placeholders.

SECURITY RESTRICTIONS:

Only the following Python modules are permitted:

{allowed_modules}

1. Do not import any other modules.
2. Do not access network services.
3. Do not access credentials or environment variables.
4. Do not execute operating system commands.
5. Do not launch subprocesses.
6. Do not modify input files.
7. Do not install packages.
8. Do not use eval(), exec() or dynamic imports.
9. Do not delete any files.
10. Do not bypass security restrictions.

Review the entire Python script before returning it.
"""

    # 2. Prepare LLM messages
    messages = [
        {
            "role": "system",
            "content": system_prompt
        },
        {
            "role": "user",
            "content": instructions
        }
    ]

    # 3. Generate and validate code
    for attempt in range(1, max_attempts + 1):

        print(
            f"\nGenerating Python code: "
            f"Attempt {attempt}/{max_attempts}"
        )

        response = client.chat.completions.create(
            model=model,
            messages=messages
        )

        code = (
            response.choices[0].message.content or ""
        ).strip()

        # 4. Remove Markdown code fences
        if code.startswith("```") and code.endswith("```"):

            code = "\n".join(
                code.splitlines()[1:-1]
            ).strip()

        try:

            # 5. Validate empty response
            if not code:
                raise ValueError(
                    "LLM generated empty Python code"
                )

            # 6. Validate Python syntax
            ast.parse(code)

            print("Python syntax validation successful")

            # 7. Validate security restrictions
            validate_code(code)

            print("Security validation successful")

            print("Python code generation completed")

            return code

        except (SyntaxError, ValueError) as error:

            # 8. Prepare validation error
            if isinstance(error, SyntaxError):

                error_message = (
                    f"SyntaxError at line {error.lineno}: "
                    f"{error.msg}\n"
                    f"Invalid statement: {error.text}"
                )

            else:

                error_message = (
                    f"{type(error).__name__}: {error}"
                )

            print("\nCode validation failed")
            print(error_message)

            # 9. Stop after maximum attempts
            if attempt == max_attempts:

                raise RuntimeError(
                    "LLM failed to generate valid Python "
                    f"code after {max_attempts} attempts. "
                    f"Last error: {error_message}"
                ) from error

            # 10. Add previous generated code
            messages.append({
                "role": "assistant",
                "content": code
            })

            # 11. Ask LLM to correct its code
            messages.append({
                "role": "user",
                "content": f"""
The generated Python script failed validation.

VALIDATION ERROR:
{error_message}

Correct the generated Python script.

Allowed Python modules:
{allowed_modules}

Requirements:

1. Resolve the reported validation error.
2. Remove any prohibited imports.
3. Use only permitted Python modules.
4. Do not bypass security validation.
5. Review the entire script for similar errors.
6. Preserve all original business rules.
7. Preserve all financial calculations.
8. Preserve the required Excel output format.
9. Return the complete corrected Python script.
10. Do not return only the corrected lines.
11. Do not include Markdown code fences.
"""
            })

            print("Requesting LLM to correct the code")
