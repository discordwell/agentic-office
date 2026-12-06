# What pyHanko reads of a fixture's signatures, as JSON on stdout:
#   python3 -I read_signatures.py <file.pdf>
# Each signature's field, signer, certification level, whether its digest is intact, what it covers, and the file's
# revision count. Trust is not asked: the root is a throwaway nobody keeps.
import json
import logging
import sys

from pyhanko.pdf_utils.reader import PdfFileReader
from pyhanko.sign.validation import validate_pdf_signature


def read(path):
    logging.disable(logging.CRITICAL)
    with open(path, "rb") as f:
        reader = PdfFileReader(f, strict=False)
        out = []
        for sig in reader.embedded_signatures:
            status = validate_pdf_signature(sig)
            level = sig.docmdp_level
            out.append(
                {
                    "field": sig.field_name,
                    "signer": sig.signer_cert.subject.native.get("common_name"),
                    "name": str(sig.sig_object.get("/Name", "")),
                    "certification": level is not None,
                    "docmdp": None if level is None else int(level.value),
                    "intact": bool(status.intact),
                    "coverage": status.coverage.name,
                    "revision": sig.signed_revision,
                }
            )
        return {"revisions": reader.xrefs.total_revisions, "signatures": out}


if __name__ == "__main__":
    if len(sys.argv) != 2:
        sys.exit("usage: read_signatures.py <file.pdf>")
    print(json.dumps(read(sys.argv[1])))
