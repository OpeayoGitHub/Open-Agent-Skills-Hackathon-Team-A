# Team A: Open Agent Skills Hackathon

This is the repository where you and your Team A colleagues build, test and
evaluate agent skills as part of the *Reusable AI for Pandemic and Epidemic
Intelligence: An Open Agent Skills Hackathon*.

## Setup

1. Clone

   Open a terminal in the folder where you want the project saved:

   - Windows: in File Explorer, click the address bar, type `powershell`, and press Enter.
   - Mac: in Finder, right-click the folder, then choose Services > New Terminal at Folder.

   Then run:

   ```bash
   git clone https://github.com/WHO-Collaboratory/Open-Agent-Skills-Hackathon-Team-A.git
   ```

2. Link the skills folder

You will write your skills in `.agents/skills/`, the folder that AI coding
assistants like Antigravity and Cursor read skills from. Claude Code looks in
`.claude/skills/` instead, so a link makes both point to the same folder and
every assistant sees the same skills.

| System | Command | What it does |
|---|---|---|
| Windows | double-click `setup.cmd` | Creates a directory junction `.claude\skills` → `.agents\skills`. |
| Mac / Linux | `sh setup.sh` | Creates a symbolic link `.claude/skills` → `../.agents/skills`. |


3. Open in an AI coding assistant

In Cursor, Antigravity or another AI coding assistant, open this repository
folder as the workspace. The assistant loads skills from `.agents/skills/` at
the workspace root.

## Folder structure

```text
.agents/skills/            Your skills
.claude/skills/            Link to .agents/skills
data-scenario-B/
  raw/                     Raw datasets, areas.geojson and health_zones.geojson
  processed/               Cleaned datasets, areas.geojson and health_zones.geojson
runs/                      Test runs of your skills
```

## Scenario briefing

### Pandemic influenza A(H5N12) in Kirmi City

#### Situation

The Ministry of Health of Ostloora is responding to an outbreak of pandemic
influenza A(H5N12) in Kirmi City (population 858,000, 30 wards). Cases present
with influenza-like illness (fever with cough or sore throat), with viral
pneumonia and respiratory failure in a minority. The earliest known case had
symptom onset on 6 March 2026 in Dabel.

A reactive vaccination campaign began on 24 March 2026 in wards with notified
cases, limited by daily vaccine supply. Vaccination is recorded in the line
list, the contacts table and sheet `vaccinations`. How much this has reduced
transmission is not yet known.

Not every infection is identified as an alert by the surveillance system, and
other illnesses with similar symptoms can also raise alerts. Not every alert
is investigated, and how many are differs between wards. Investigated alerts
are validated, which most other illnesses do not pass, and validated alerts
are tested as far as each area's laboratory capacity allows. Tested and
positive is a Confirmed case, tested and negative is Not a case, and until
a test is done the record is a Suspected case.

The data extract was taken on the morning of 29 April 2026 and contains every
investigated and validated alert up to the end of 28 April 2026: 51,673
records, of which 8,642 confirmed, 41,103 ruled out and 1,928 still
suspected. There have been 122 deaths among alerts not ruled out.

#### Data provided

The scenario folder holds two Excel workbooks with the same sheets and the
same number of rows:

- `raw/outbreak_data_2026-04-29.xlsx`: the raw data export, with the errors
  and inconsistencies teams must clean. Only Domain 1 (Data Management)
  should use this file.
- `processed/outbreak_data_processed_2026-04-29.xlsx`: the processed version,
  with standard column names and correct values, with blanks in the same
  cells as the raw file. Domains 2–4 should use this file.

Each workbook includes a data dictionary. Names are fictional, but treat them
as you would real personal data. Expect every file to need checking before
analysis.

- `raw/areas.geojson` and `processed/areas.geojson`: the boundary of each
  ward, with its population, area in km² and health zone. Coordinates are
  fictional and do not correspond to any real place.
- `raw/health_zones.geojson` and `processed/health_zones.geojson`: the
  boundary of each health zone, with its population and area in km².

#### Prior information

No parameter estimates are provided for this scenario. Estimate the delays
the analysis needs from the data, and state the source of any value taken
from the literature.

#### Tasks

As a team you are supporting this outbreak response with analytical work. The
overall aim is to help decision-makers act on evidence as the situation
evolves. Each domain carries a distinct part of that work:

| Domain | Responsibility |
|---|---|
| **1. Data management** | Process and store the data so that downstream analyses can depend on it, and maintain a clear record of what was changed and what could not be resolved. |
| **2. Descriptive epidemiology** | Describe the outbreak by time, place and person, and evaluate how well the surveillance system is performing, including the timeliness and completeness of case detection and reporting. |
| **3. Infectious disease modelling** | Estimate the level of transmission and severity of the disease, project the expected trajectory over the coming weeks, and assess whether the intervention is working. |
| **4. Reporting and visualisation** | Communicate the findings in one or more formats that support decision-makers. |

## Develop and test your skill

Developing a skill is an iterative loop: write the skill, run an agent with it
on a realistic task, inspect what it produced, then refine the skill and run
again. To make this easy, we have written an agent skill,
`ai-hackathon-testing`, that handles the test runs for you. Each time you ask
for a run, it starts the agent in a fresh, isolated copy of this repository,
saves everything the agent produces on its own git branch, and puts the
outputs in a `runs/` folder for you to inspect. First you run a no-skill
baseline to see what the agent does without your skill, then you run your
skill and compare its outputs against the baseline and against earlier
versions. Start each run in a new chat.

| # | Instruction | Example |
|---|---|---|
| 1 | Pick a name for your skill | Name: `epi-curve` |
| 2 | Run a no-skill baseline using a basic prompt for your task | Prompt: `Generate an epidemic curve from onset dates. Use this as a no-skill baseline for the skill "epi-curve".` |
| 3 | Inspect baseline outputs | Folder: `/runs/epi-curve/baseline` |
| 4 | Write a first version of your skill | File: `/.agents/skills/epi-curve/SKILL.md` |
| 5 | Run agent in new chat using skill | Prompt: `Generate an epidemic curve from onset dates. Use /ai-hackathon-testing.` |
| 6 | Evaluate outputs against success criteria | Folder: `/runs/epi-curve/v01` |
| 7 | Implement fixes and refinements to skill | File: `/.agents/skills/epi-curve/SKILL.md` |
| 8 | Run agent again in new chat using skill | Prompt: `Generate an epidemic curve from onset dates. Use /ai-hackathon-testing.` |
| 9 | Evaluate outputs against success criteria | Folder: `/runs/epi-curve/v02` |

### How the git setup works

The `ai-hackathon-testing` skill keeps every test run separate, so runs never
overwrite each other or your skill.

- A worktree is a full copy of this repository in its own folder, on its
  own branch. Each agent run gets one, under `runs/{skill-name}/`.
- `runs/{skill-name}/baseline/` is the agent doing the task without your
  skill. It is your reference point.
- `runs/{skill-name}/v01/`, `v02/`, ... are the agent doing the task with
  your skill. The skill file is copied (snapshotted) into the run, so each
  version records exactly the skill that produced its outputs, even after you
  edit it.
- Each run's outputs (scripts, figures, tables) are committed on its own
  branch, named like the folder (for example `epi-curve/v01`). Compare runs
  by opening their folders side by side.
- Your skill itself is always edited in `.agents/skills/{skill-name}/` in the
  main repository folder, never inside `runs/`.
- Your main branch is not changed by test runs, and runs are never deleted.
  Run folders and branches stay on your computer only.

When your skill is ready, open a pull request against `main` that includes
only your skill folders under `.agents/skills/` (not `runs/` or other local
test artefacts). Your CSO will review it and merge after inspection.
