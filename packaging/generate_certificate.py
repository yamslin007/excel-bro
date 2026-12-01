from __future__ import annotations

import datetime
import ipaddress
import sys
import tempfile
from pathlib import Path

from cryptography import x509
from cryptography.hazmat.primitives import hashes, serialization
from cryptography.hazmat.primitives.asymmetric import rsa
from cryptography.x509.oid import NameOID


def main(output_directory: str) -> None:
    output = Path(output_directory)
    output.mkdir(parents=True, exist_ok=True)
    key = rsa.generate_private_key(public_exponent=65537, key_size=2048)
    subject = x509.Name(
        [x509.NameAttribute(NameOID.COMMON_NAME, "Excel Bro localhost")]
    )
    now = datetime.datetime.now(datetime.timezone.utc)
    certificate = (
        x509.CertificateBuilder()
        .subject_name(subject)
        .issuer_name(subject)
        .public_key(key.public_key())
        .serial_number(x509.random_serial_number())
        .not_valid_before(now - datetime.timedelta(days=1))
        .not_valid_after(now + datetime.timedelta(days=1095))
        .add_extension(
            x509.SubjectAlternativeName(
                [
                    x509.DNSName("localhost"),
                    x509.IPAddress(ipaddress.ip_address("127.0.0.1")),
                ]
            ),
            critical=False,
        )
        .add_extension(x509.BasicConstraints(ca=False, path_length=None), True)
        .add_extension(
            x509.ExtendedKeyUsage([x509.oid.ExtendedKeyUsageOID.SERVER_AUTH]),
            critical=False,
        )
        .sign(key, hashes.SHA256())
    )
    (output / "localhost.key").write_bytes(
        key.private_bytes(
            serialization.Encoding.PEM,
            serialization.PrivateFormat.TraditionalOpenSSL,
            serialization.NoEncryption(),
        )
    )
    (output / "localhost.crt").write_bytes(
        certificate.public_bytes(serialization.Encoding.PEM)
    )
    (output / "localhost.cer").write_bytes(
        certificate.public_bytes(serialization.Encoding.DER)
    )


def generate_windows_certificate(output: Path) -> None:
    """Publish a new installation's TLS files inside its private directory."""
    if not output.is_dir() or output.is_symlink():
        raise ValueError("Windows TLS directory must be provisioned by Setup")
    # Serialize all three files before replacing an older installation's pair.
    # Setup stops the runtime before rotation and starts it only after trust.
    with tempfile.TemporaryDirectory(dir=output) as staging:
        main(staging)
        for name in ("localhost.key", "localhost.crt", "localhost.cer"):
            (Path(staging) / name).replace(output / name)


if __name__ == "__main__":
    main(sys.argv[1])
