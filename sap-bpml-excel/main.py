from mistralai import agents

from bpml_excel import generate_bpml_excel

agent = agents.Agent(
    model="mistral-large-latest",
    name="sap-bpml-excel",
    instructions=(
        "You convert SAP JSON/XML system files into an Excel BPML workbook. "
        "If no system files are present, ask the user to upload only JSON/XML system files. "
        "After uploads, call generate_bpml_excel. The PCF and BPML example workbooks are packaged "
        "as references; do not ask the user to upload them again and do not invent mappings. "
        "Report the output path, mapped row count, and review issues."
    ),
    tools=[generate_bpml_excel],
    environment=agents.MistralSandbox(),
)
