"""Turn `az network vnet list` JSON into Markdown tables and a Mermaid diagram.

Usage:
    az network vnet list -o json | uv run vnet_report.py > vnets.md
    az network vnet list -o json | uv run vnet_report.py --ado > vnets.md

--ado uses the ::: mermaid fence that Azure DevOps wikis expect.
"""

import argparse
import json
import sys


def table(headers: list[str], rows: list[list[str]]) -> str:
    """Build a Markdown table."""
    lines = [headers, ["---"] * len(headers), *rows]
    return "\n".join("| " + " | ".join(line) + " |" for line in lines)


def last(resource_id: str) -> str:
    """Return the final segment of an Azure resource ID."""
    return resource_id.rstrip("/").split("/")[-1]


def cidrs(item: dict) -> str:
    """Join address prefixes from either the plural or singular field."""
    prefixes = item.get("addressPrefixes") or [item.get("addressPrefix")]
    return ", ".join(p for p in prefixes if p) or "-"


def mermaid(vnets: list[dict]) -> str:
    """Build the Mermaid source for the VNets and their peerings."""
    # Key on resource ID, since VNet names can repeat across resource groups.
    labels = {
        v["id"].lower(): f"{v['name']}<br/>{cidrs(v.get('addressSpace') or {})}"
        for v in vnets
    }
    local = set(labels)
    edges: dict[tuple[str, ...], list[str]] = {}
    for v in vnets:
        for p in v.get("virtualNetworkPeerings") or []:
            remote = p["remoteVirtualNetwork"]["id"]
            labels.setdefault(remote.lower(), f"{last(remote)}<br/>(not in this list)")
            # Sorting the pair merges the two halves of a peering into one line.
            pair = tuple(sorted((v["id"].lower(), remote.lower())))
            edges.setdefault(pair, []).append(p["peeringState"])

    node = {rid: f"v{i}" for i, rid in enumerate(labels)}
    lines = ["graph LR"]
    lines += [f'    {node[rid]}["{label}"]' for rid, label in labels.items()]
    for (a, b), states in edges.items():
        bad = sorted(set(states) - {"Connected"})
        link = f"-. {' / '.join(bad)} .-" if bad else "---"
        lines.append(f"    {node[a]} {link} {node[b]}")
    external = [node[rid] for rid in labels if rid not in local]
    if external:
        lines.append("    classDef external stroke-dasharray: 5 5")
        lines.append(f"    class {','.join(external)} external")
    return "\n".join(lines)


def main() -> None:
    """Read VNet JSON from stdin and print the Markdown report."""
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("--ado", action="store_true", help="Azure DevOps wiki fence")
    args = parser.parse_args()
    vnets = sorted(json.load(sys.stdin), key=lambda v: v["name"].lower())

    vnet_rows, peering_rows, subnet_rows = [], [], []
    for v in vnets:
        name, rg = v["name"], v["resourceGroup"]
        peerings = v.get("virtualNetworkPeerings") or []
        subnets = v.get("subnets") or []
        vnet_rows.append(
            [
                name,
                rg,
                v["location"],
                cidrs(v.get("addressSpace") or {}),
                str(len(subnets)),
                str(len(peerings)),
            ]
        )
        peering_rows += [
            [name, last(p["remoteVirtualNetwork"]["id"]), p["peeringState"]]
            for p in peerings
        ]
        if not peerings:
            peering_rows.append([name, "-", "**Not peered**"])
        subnet_rows += [[name, rg, s["name"], cidrs(s)] for s in subnets]

    fence = ("::: mermaid", ":::") if args.ado else ("```mermaid", "```")
    print(
        "\n\n".join(
            [
                "# VNet report",
                "## Diagram",
                "\n".join([fence[0], mermaid(vnets), fence[1]]),
                "## VNets",
                table(
                    [
                        "VNet",
                        "Resource group",
                        "Location",
                        "CIDR",
                        "Subnets",
                        "Peerings",
                    ],
                    vnet_rows,
                ),
                "## Peerings",
                table(["VNet", "Peered with", "State"], peering_rows),
                "## Subnets",
                table(["VNet", "Resource group", "Subnet", "CIDR"], subnet_rows),
            ]
        )
    )


if __name__ == "__main__":
    main()
