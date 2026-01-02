# documentation

## ADDED Requirements

### Requirement: README Getting Started
The project README SHALL include a “Getting Started / 启动项目” section that enables a first-time user to run the project successfully.

#### Scenario: CLI dry-run walkthrough
- **GIVEN** a new user has cloned the repository
- **WHEN** they follow the README steps to install dependencies and run a CLI dry-run using `config.example.yaml`
- **THEN** the README steps SHALL result in `rewrite_summary.csv` and `rewrite_summary.json` being produced (without requiring Excel to be uploaded anywhere)

#### Scenario: Streamlit UI walkthrough
- **GIVEN** a new user wants to use the Streamlit UI
- **WHEN** they follow the README steps to install UI dependencies and run `streamlit run ui_streamlit.py`
- **THEN** the UI SHALL start locally and the README SHALL explain how to generate/download the outputs

### Requirement: Dependency clarity
The README SHALL clearly distinguish between minimum CLI dependencies and optional UI dependencies, and provide explicit install commands for both.

#### Scenario: Minimal CLI install
- **GIVEN** a user only needs CLI usage
- **WHEN** they read the README dependency section
- **THEN** they SHALL see a minimal install command that does not require Streamlit-related packages

