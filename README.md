# EvcOutlookWebAddInWeb

This repository contains the EvcOutlookWebAddInWeb solution, which includes an Outlook Web Add-in and related services.

## Project Structure

- `Add-in/MessagePane` - Contains the main web add-in service, configuration files, and supporting code.

- `Manifest` - Contains the add-in manifest file for each one of the data centers
## Build & Deployment

To build the project:

```sh
msbuild EvcOutlookWebAddInWeb.sln -restore
```

To publish, use the publish profile in `TokenValidationService/Properties/PublishProfiles/FolderProfile.pubxml`.

CI/CD is managed via GitHub Actions in [.github/workflows/PaOutlookWebAddIn.yml](.github/workflows/PaOutlookWebAddIn.yml).

## Local testing

In your local,  open Outlook  and click "Manage Add-ins" 


Select option add from File and from your local select  the mani file of the environment you want to test for example "devLocal-GenericEvcOutlookWebAddIn" 
