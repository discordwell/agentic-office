# Certifies a fixture form with pyHanko and a throwaway test root:
#   python3 -I sign.py <pki dir> <in.pdf> <out.pdf> <docmdp 1|2|3> <signer name> <field full name>
# The root and the signer's key are made in the pki dir on first use and never committed; nothing trusts them. The
# signature goes into the field the form already holds, in the file's one revision when pyHanko can write it so.
import datetime
import io
import os
import sys

from cryptography import x509
from cryptography.hazmat.primitives import hashes, serialization
from cryptography.hazmat.primitives.asymmetric import ec
from cryptography.x509.oid import ExtendedKeyUsageOID, NameOID
from pyhanko.pdf_utils.incremental_writer import IncrementalPdfFileWriter
from pyhanko.pdf_utils.reader import PdfFileReader
from pyhanko.pdf_utils.writer import copy_into_new_writer
from pyhanko.sign import signers
from pyhanko.sign.fields import MDPPerm


def _name(cn):
    return x509.Name([x509.NameAttribute(NameOID.COMMON_NAME, cn)])


def make_pki(d, signer_cn):
    os.makedirs(d, exist_ok=True)
    key_path = os.path.join(d, "signer.pem.key")
    if os.path.exists(key_path):
        return
    now = datetime.datetime(2026, 1, 1, tzinfo=datetime.timezone.utc)
    later = now + datetime.timedelta(days=3650)
    root_key = ec.generate_private_key(ec.SECP256R1())
    root = (
        x509.CertificateBuilder()
        .subject_name(_name("Throwaway test root"))
        .issuer_name(_name("Throwaway test root"))
        .public_key(root_key.public_key())
        .serial_number(x509.random_serial_number())
        .not_valid_before(now)
        .not_valid_after(later)
        .add_extension(x509.BasicConstraints(ca=True, path_length=None), critical=True)
        .sign(root_key, hashes.SHA256())
    )
    key = ec.generate_private_key(ec.SECP256R1())
    cert = (
        x509.CertificateBuilder()
        .subject_name(_name(signer_cn))
        .issuer_name(root.subject)
        .public_key(key.public_key())
        .serial_number(x509.random_serial_number())
        .not_valid_before(now)
        .not_valid_after(later)
        .add_extension(x509.BasicConstraints(ca=False, path_length=None), critical=True)
        .add_extension(
            x509.KeyUsage(True, True, False, False, False, False, False, False, False), critical=True
        )
        .add_extension(x509.ExtendedKeyUsage([ExtendedKeyUsageOID.CODE_SIGNING]), critical=False)
        .sign(root_key, hashes.SHA256())
    )
    with open(os.path.join(d, "root.crt"), "wb") as f:
        f.write(root.public_bytes(serialization.Encoding.PEM))
    with open(os.path.join(d, "signer.crt"), "wb") as f:
        f.write(cert.public_bytes(serialization.Encoding.PEM))
    with open(key_path, "wb") as f:
        f.write(
            key.private_bytes(
                serialization.Encoding.PEM,
                serialization.PrivateFormat.PKCS8,
                serialization.NoEncryption(),
            )
        )


PERMS = {"1": MDPPerm.NO_CHANGES, "2": MDPPerm.FILL_FORMS, "3": MDPPerm.ANNOTATE}


def main(pki, src, out, level, signer_cn, field):
    make_pki(pki, signer_cn)
    signer = signers.SimpleSigner.load(
        os.path.join(pki, "signer.pem.key"),
        os.path.join(pki, "signer.crt"),
        ca_chain_files=(os.path.join(pki, "root.crt"),),
    )
    meta = signers.PdfSignatureMetadata(
        field_name=field, certify=True, docmdp_permissions=PERMS[level], name=signer_cn
    )
    with open(src, "rb") as f:
        data = f.read()
    try:
        # One revision: the form copied into a fresh writer, then signed, so the signature covers the whole file.

        writer = copy_into_new_writer(PdfFileReader(io.BytesIO(data), strict=False))
        mode = "one revision"
    except Exception as error:  # pragma: no cover - the fallback is printed, so the caller sees which ran
        writer = IncrementalPdfFileWriter(io.BytesIO(data), strict=False)
        mode = f"appended ({error})"
    with open(out + ".part", "wb") as o:
        signers.sign_pdf(writer, meta, signer=signer, output=o, existing_fields_only=True)
    os.replace(out + ".part", out)
    print(f"signed {out}: {mode}")


if __name__ == "__main__":
    if len(sys.argv) != 7 or sys.argv[4] not in PERMS:
        sys.exit("usage: sign.py <pki dir> <in.pdf> <out.pdf> 1|2|3 <signer name> <field full name>")
    main(*sys.argv[1:])
