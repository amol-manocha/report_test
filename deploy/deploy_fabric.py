"""Deploy the Fabric items in this repository to a target workspace.

Uses Microsoft's `fabric-cicd` library (https://github.com/microsoft/fabric-cicd)
to publish every in-scope Fabric item found under the repository root (each folder
that contains a `.platform` file, e.g. `Nationwide.Report/`) to the workspace
identified by FABRIC_WORKSPACE_ID.

Authentication uses a service principal via these environment variables:
    AZURE_TENANT_ID, AZURE_CLIENT_ID, AZURE_CLIENT_SECRET

One-time setup required before this will work:
  1. Register an Entra app (service principal) and create a client secret.
  2. In the Fabric Admin portal, enable the tenant setting
     "Service principals can use Fabric APIs" (optionally scoped to a security
     group that contains the app).
  3. Add the service principal as a Member (or Admin) of the target workspace.
  4. Store AZURE_TENANT_ID / AZURE_CLIENT_ID / AZURE_CLIENT_SECRET as GitHub
     Actions secrets and FABRIC_WORKSPACE_ID as a GitHub Actions variable.

Note: `publish_all_items` performs a declarative publish of ALL in-scope items in
the repo (source-of-truth sync), not just the file(s) that changed in a commit.
Reports here are thin/live reports bound by connection to a semantic model — each
report's semantic model must already exist in the target workspace.
"""

from __future__ import annotations

import os
import sys
from pathlib import Path

from azure.identity import ClientSecretCredential
from fabric_cicd import FabricWorkspace, publish_all_items

# Item types to publish when present in the repo. Add/remove as your repo grows.
ITEM_TYPES_IN_SCOPE = [
    "SemanticModel",
    "Report",
    "Notebook",
    "DataPipeline",
    "Environment",
]


def _require(name: str) -> str:
    value = os.environ.get(name)
    if not value:
        sys.exit(f"ERROR: required environment variable '{name}' is not set.")
    return value


def main() -> int:
    tenant_id = _require("AZURE_TENANT_ID")
    client_id = _require("AZURE_CLIENT_ID")
    client_secret = _require("AZURE_CLIENT_SECRET")
    workspace_id = _require("FABRIC_WORKSPACE_ID")

    # Default to the repository root (parent of this deploy/ folder).
    repo_dir = os.environ.get(
        "FABRIC_REPO_DIR", str(Path(__file__).resolve().parent.parent)
    )

    credential = ClientSecretCredential(
        tenant_id=tenant_id,
        client_id=client_id,
        client_secret=client_secret,
    )

    workspace = FabricWorkspace(
        workspace_id=workspace_id,
        repository_directory=repo_dir,
        item_type_in_scope=ITEM_TYPES_IN_SCOPE,
        token_credential=credential,
    )

    print(f"Publishing Fabric items from '{repo_dir}' to workspace {workspace_id} ...")
    publish_all_items(workspace)
    print("Deployment complete.")

    # NOTE: intentionally NOT calling unpublish_all_orphan_items() — that would
    # DELETE any workspace item not present in this repo. Enable deliberately if
    # you want the repo to be the exclusive source of truth for the workspace.
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
