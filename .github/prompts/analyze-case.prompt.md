---
description: "Analyze an Azure support case using collected evidence, with resolution confidence and source citations."
agent: "Case Analysis"
---
# Analyze a support case

Analyze support case ${input:caseId:Human support ticket ID} from an approved local snapshot. Read its manifest first. If no approved data exists, follow the agent's discovery and consent workflow. Produce the report structure in templates/case-analysis.md. Distinguish confirmed cause, hypotheses, mitigation, permanent fix, and evidence gaps. Do not write to Azure or execute remediation.
