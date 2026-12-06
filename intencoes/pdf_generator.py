import io
import os
import shutil
import subprocess
import tempfile
from pathlib import Path
from typing import Optional

from .docx_generator import gerar_docx_missa


class ConversorPDFIndisponivelError(RuntimeError):
    """Erro levantado quando nenhum conversor de PDF está instalado ou disponível."""


def encontrar_libreoffice() -> Optional[str]:
    """
    Localiza o executável do LibreOffice no Linux ou Windows (incluindo Windows 7).
    Permite override via variável de ambiente LIBREOFFICE_BIN.
    """
    bin_env = os.environ.get("LIBREOFFICE_BIN", "").strip()
    if bin_env and os.path.isfile(bin_env):
        return bin_env

    for cmd in ("libreoffice", "soffice"):
        encontrado = shutil.which(cmd)
        if encontrado:
            return encontrado

    if os.name == "nt":
        bases = [
            os.environ.get("ProgramFiles", r"C:\Program Files"),
            os.environ.get("ProgramFiles(x86)", r"C:\Program Files (x86)"),
            os.environ.get("LOCALAPPDATA", ""),
        ]
        subpastas = (
            "LibreOffice",
            "LibreOffice 7",
            "LibreOffice 6",
            "LibreOffice 5",
        )
        for base in bases:
            if not base:
                continue
            for sub in subpastas:
                candidato = os.path.join(base, sub, "program", "soffice.exe")
                if os.path.isfile(candidato):
                    return candidato

    return None


def _converter_via_libreoffice(libreoffice_bin: str, docx_path: str, temp_dir: str) -> bytes:
    """Converte um .docx para PDF usando LibreOffice headless."""
    user_profile_dir = os.path.join(temp_dir, "lo_profile")
    os.makedirs(user_profile_dir, exist_ok=True)
    profile_uri = Path(user_profile_dir).resolve().as_uri()

    cmd = [
        libreoffice_bin,
        f"-env:UserInstallation={profile_uri}",
        "--headless",
        "--norestore",
        "--convert-to",
        "pdf",
        "--outdir",
        temp_dir,
        docx_path,
    ]

    kwargs = {
        "capture_output": True,
        "text": True,
        "timeout": 45,
    }
    if os.name == "nt":
        kwargs["creationflags"] = getattr(subprocess, "CREATE_NO_WINDOW", 0)

    result = subprocess.run(cmd, **kwargs)
    pdf_path = os.path.join(temp_dir, "documento.pdf")

    if result.returncode != 0 or not os.path.exists(pdf_path):
        raise RuntimeError(
            f"Erro na conversão do documento para PDF via LibreOffice: {result.stderr or result.stdout}"
        )

    with open(pdf_path, "rb") as f:
        return f.read()


def _converter_via_word_windows(docx_path: str, pdf_path: str) -> Optional[bytes]:
    """
    Fallback no Windows: utiliza o Microsoft Word via automação COM (PowerShell)
    caso o LibreOffice não esteja instalado. Retorna os bytes do PDF ou None.
    """
    if os.name != "nt":
        return None

    ps_exe = shutil.which("powershell") or shutil.which("powershell.exe")
    if not ps_exe:
        return None

    docx_esc = docx_path.replace("'", "''")
    pdf_esc = pdf_path.replace("'", "''")
    script_ps = (
        "$ErrorActionPreference = 'Stop'; "
        "$word = $null; $doc = $null; "
        "try { "
        "$word = New-Object -ComObject Word.Application; "
        "$word.Visible = $false; "
        "$word.DisplayAlerts = 0; "
        f"$doc = $word.Documents.Open('{docx_esc}', $false, $true); "
        f"$doc.SaveAs([ref]'{pdf_esc}', [ref]17); "
        "} finally { "
        "if ($doc -ne $null) { $doc.Close($false) }; "
        "if ($word -ne $null) { $word.Quit() } "
        "}"
    )

    kwargs = {
        "capture_output": True,
        "text": True,
        "timeout": 45,
        "creationflags": getattr(subprocess, "CREATE_NO_WINDOW", 0),
    }
    result = subprocess.run(
        [ps_exe, "-NoProfile", "-NonInteractive", "-Command", script_ps],
        **kwargs,
    )
    if result.returncode != 0 or not os.path.exists(pdf_path):
        return None

    with open(pdf_path, "rb") as f:
        return f.read()


def gerar_pdf_missa(missa):
    """
    Gera o documento PDF formatado para a Missa informada,
    mantendo rigorosamente a mesma formatação visual do arquivo Word (.docx).
    Utiliza o LibreOffice em modo headless (Linux/Windows) ou Microsoft Word (Windows).
    Retorna um buffer io.BytesIO pronto para download.
    """
    docx_buffer = gerar_docx_missa(missa)

    with tempfile.TemporaryDirectory() as temp_dir:
        docx_path = os.path.join(temp_dir, "documento.docx")
        pdf_path = os.path.join(temp_dir, "documento.pdf")
        with open(docx_path, "wb") as f:
            f.write(docx_buffer.getvalue())

        libreoffice_bin = encontrar_libreoffice()
        pdf_bytes = None

        if libreoffice_bin:
            pdf_bytes = _converter_via_libreoffice(libreoffice_bin, docx_path, temp_dir)
        elif os.name == "nt":
            pdf_bytes = _converter_via_word_windows(docx_path, pdf_path)

        if not pdf_bytes:
            raise ConversorPDFIndisponivelError(
                "Nenhum conversor de PDF (LibreOffice ou Microsoft Word) foi encontrado "
                "neste computador. Utilize a opção 'Documento Word (.docx)' para abrir e imprimir diretamente."
            )

    buffer = io.BytesIO(pdf_bytes)
    buffer.seek(0)
    return buffer
