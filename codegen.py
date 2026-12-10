import ast


def generate_code(client, model, instructions):

    max_attempts = 3

    messages = [
        {
            "role": "system",
            "content": """
You are an expert Python developer specializing
in pandas and openpyxl.

Generate complete, executable Python code.

Mandatory rules:

1. Return only Python code.
2. Do not include Markdown code fences.
3. Ensure valid Python syntax.
4. Use dictionary-style access for pandas
   columns containing spaces or special characters.

   Correct:
       row["Credit Line"]

   Incorrect:
       row.Credit Line

5. Prefer iterrows() when accessing columns
   using their original names.

6. Follow all supplied business rules.
7. Do not access network or credentials.
8. Do not modify input files.
9. Do not execute operating system commands.
"""
        },
        {
            "role": "user",
            "content": instructions
        }
    ]

    for attempt in range(1, max_attempts + 1):

        print(
            f"Generating Python code: "
            f"Attempt {attempt}/{max_attempts}"
        )

        response = client.chat.completions.create(
            model=model,
            messages=messages
        )

        code = (
            response.choices[0].message.content or ""
        ).strip()

        # Remove Markdown code fences
        if code.startswith("```") and code.endswith("```"):
            code = "\n".join(code.splitlines()[1:-1])

        if not code:
            raise ValueError("Empty generated code")

        try:

            # Validate Python syntax
            ast.parse(code)

            print("Python syntax validation successful")

            return code

        except SyntaxError as error:

            error_message = (
                f"SyntaxError at line {error.lineno}: "
                f"{error.msg}\n"
                f"Invalid statement: {error.text}"
            )

            print(error_message)

            if attempt == max_attempts:
                raise RuntimeError(
                    "LLM failed to generate valid Python "
                    "code after maximum attempts"
                ) from error

            # Send generated code back to LLM
            messages.append({
                "role": "assistant",
                "content": code
            })

            # Ask LLM to correct its own code
            messages.append({
                "role": "user",
                "content": f"""
The generated Python script contains an error.

{error_message}

Correct the error and review the entire script
for similar syntax issues.

Preserve all original business rules,
calculations and output formatting.

Return the complete corrected Python script.
Do not return only the corrected line.
"""
            })

            print("Requesting LLM to correct the code")
