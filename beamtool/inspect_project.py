"""Read a BeamTool 8 workspace and summarize its stored inspection settings."""

import argparse
import json
from pathlib import Path
from xml.etree import ElementTree


def read_workspace(path: Path) -> dict:
    root = ElementTree.parse(path).getroot()
    if root.tag != "Workspace" or root.get("Version") != "8":
        raise ValueError("Expected a BeamTool 8 Workspace.")

    probes = []
    for probe in root.iter("Probe"):
        probes.append({
            "settings": dict(probe.attrib),
            "wedges": [dict(wedge.attrib) for wedge in probe.iter("Wedge")],
            "transducers": [
                dict(transducer.attrib) for transducer in probe.iter("Transducer")
            ],
            "beamsets": [
                {
                    "settings": dict(beamset.attrib),
                    "beam_count": sum(1 for _ in beamset.iter("Beam")),
                }
                for beamset in probe.iter("Beamset")
            ],
        })

    return {
        "build_version": root.get("BuildVersion"),
        "schema_version": root.get("SchemaVersion"),
        "custom_piece": root.get("CustomPiece") == "1",
        "instrument": {
            "manufacturer": root.get("InstrumentManufacturer"),
            "model": root.get("InstrumentModel"),
        },
        "piece_settings": [dict(piece.attrib) for piece in root.iter("Piece") if piece.attrib],
        "probes": probes,
    }


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("workspace", type=Path)
    args = parser.parse_args()
    try:
        workspace = read_workspace(args.workspace)
    except (OSError, ElementTree.ParseError, ValueError) as error:
        parser.exit(1, f"Could not read workspace: {error}\n")
    print(json.dumps(workspace, indent=2, ensure_ascii=True))


if __name__ == "__main__":
    main()
