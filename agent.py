import os
import yaml
import runpy

from pathlib import Path
from dotenv import load_dotenv
from openai import OpenAI


load_dotenv()

BASE_DIR = Path(__file__).resolve().parent

SKILLS_DIR = BASE_DIR / "skills"

client = OpenAI()


# 1. Discover available skills

def discover_skills():

    skills = {}

    for path in SKILLS_DIR.glob("*/SKILL.md"):

        content = path.read_text(
            encoding="utf-8"
        )

        metadata = yaml.safe_load(
            content.split("---", 2)[1]
        )

        skills[metadata["name"]] = {

            "description": metadata["description"],

            "path": path
        }

    return skills


# 2. Select a skill using the LLM

def select_skill(user_request, skills):

    catalog = "\n".join(

        f"{name}: {info['description']}"

        for name, info in skills.items()
    )

    response = client.chat.completions.create(

        model=os.environ["LLM_MODEL"],

        temperature=0,

        messages=[

            {
                "role": "system",

                "content": (
                    "Select the appropriate skill. "
                    "Return only the skill name. "
                    "If no skill matches, return NONE."
                )
            },

            {
                "role": "user",

                "content": (
                    f"Available skills:\n{catalog}\n\n"
                    f"Request:\n{user_request}"
                )
            }
        ]
    )

    skill_name = (
        response.choices[0]
        .message.content.strip()
    )

    return skill_name


# 3. Execute approved skill

def execute_skill(
    skill_name,
    input_dir,
    output_dir,
    report_date
):

    # Fixed allowlist prevents arbitrary execution.

    allowed_skills = {

        "credit-utilization":
            SKILLS_DIR
            / "credit-utilization"
            / "scripts"
            / "generate.py"
    }

    if skill_name not in allowed_skills:

        raise ValueError(
            "Skill execution not permitted"
        )

    module = runpy.run_path(
        str(allowed_skills[skill_name])
    )

    return module["generate_report"](

        input_dir,

        output_dir,

        report_date
    )


# 4. Main agent workflow

def run_agent(
    user_request,
    input_dir,
    output_dir,
    report_date
):

    skills = discover_skills()

    print("Discovered skills:", list(skills))

    skill_name = select_skill(
        user_request,
        skills
    )

    if skill_name not in skills:

        raise ValueError(
            "No matching skill found"
        )

    print("Selected skill:", skill_name)

    # Activate selected skill

    instructions = skills[
        skill_name
    ]["path"].read_text(
        encoding="utf-8"
    )

    print("Skill instructions loaded")

    # Execute approved implementation

    output = execute_skill(

        skill_name,

        input_dir,

        output_dir,

        report_date
    )

    return output
