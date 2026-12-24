---
title: "Microsoft SharePoint and OneDrive v2: evidence"
weight: 1
---

The SharePoint connector ran a file quarantine round trip: it uploaded a seed
file to the quarantine site, read the copy back and logged a content read-back
mismatch. The sharing-link, revocation and delete steps are skipped in this run.

The connector's Configurations tab with the SharePoint v2 lab (SOAR Lab site)
configuration selected.

<!-- step: ev01-01-configuration -->
![sharepoint-01-configuration](sharepoint-01-configuration.png?height=600px)

The SharePoint - File quarantine round trip run, FINISHED, from the executed
logs. The run took the mismatch branch.

<!-- step: ev01-04-usecase-run -->
![sharepoint-04-usecase-run](sharepoint-04-usecase-run.png?height=600px)

The OUTPUT pane of the Upload To Quarantine step, the live upload response.

<!-- step: ev01-05-step-output -->
![sharepoint-05-step-output](sharepoint-05-step-output.png?height=600px)
