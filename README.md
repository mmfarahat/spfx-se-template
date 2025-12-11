# SPFx Subscription Edition Template

This solution provides a template for customizing SharePoint Subscription Edition using the SharePoint Framework (SPFx).

## Features

1.  **Site Header Application Customizer**:
    - Replaces the concept of a "Masterpage" header.
    - Injects a custom header at the top of every page in the site.
    - Configurable via `serve.json` or Tenant Wide Extensions.

2.  **Status Renderer Field Customizer**:
    - Customizes the rendering of a specific field (column) in a List View.
    - Renders a colored badge based on the text value (Approved/Rejected/Pending).

## Getting Started

### Prerequisites
- Node.js ~16 (SPFx 1.15.2 requires Node 16)
- Gulp installed globally (`npm install gulp-cli -g`)

### Installation
1.  Navigate to the project folder:
    ```bash
    cd spfx-se-template
    ```
2.  Install dependencies:
    ```bash
    npm install
    ```
    *(Note: This might take a few minutes)*

### Running locally
1.  Trust the development certificate (one-time only):
    ```bash
    gulp trust-dev-cert
    ```
2.  Start the local server:
    ```bash
    gulp serve
    ```
    This will open the hosted workbench.

### Testing the Extensions

**Header**:
The `serve.json` is configured to try to load the extension. You may need to append the query parameters manually if the hosted workbench doesn't load it automatically:
`?loadSPFX=true&debugManifestsFile=https://localhost:4321/temp/manifests.js&customActions={"e44df44c-1122-4333-8444-555566667777":{"location":"ClientSideExtension.ApplicationCustomizer","properties":{"testMessage":"Hello from Dev"}}}`

**Field Customizer**:
To test the field customizer:
1.  Create a List in SharePoint.
2.  Add a column.
3.  Update `config/serve.json` -> `serveConfigurations` -> `statusRenderer` -> `pageUrl` to point to your list.
4.  Run `gulp serve --config=statusRenderer`.

## Building for Production
```bash
gulp bundle --ship
gulp package-solution --ship
```
This generates the `.sppkg` file in `sharepoint/solution/`.
