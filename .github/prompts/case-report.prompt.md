---
description: "Create a PowerPoint report of Azure support cases with trends, resolution patterns, and detailed tables."
agent: "Case Analysis"
---
# Case PowerPoint report

Create a PowerPoint report for ${input:scope:Snapshot path, 'latest', or subscriptions to collect} using the case-ppt-report skill. If no approved snapshot exists, follow the agent's sign-in, scope approval, and collection workflow first. Validate heuristic labels against the case evidence, write grounded insights, build the deck under reports/, and summarize coverage caveats.
