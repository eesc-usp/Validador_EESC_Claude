"""Como outras pessoas acessam o Verificador: endereços, QR code e folha para imprimir.

O endereço oficial (um nome como verificador.eesc.usp.br, criado pela STI) fica em rede.json, gravado pelo
definir_endereco.bat (instalar.ps1 -Endereco ... -PortaWeb ...). Sem ele, valem o nome do computador e o IP.
"""
import base64
import html
import io
import json
import socket
import uuid
from pathlib import Path

PASTA = Path(__file__).resolve().parent.parent
REDE = PASTA / "rede.json"                  # {"endereco": "verificador.eesc.usp.br", "porta": 8501}
LINK_PUBLICO = PASTA / "compartilhar" / "link_publico.txt"
CFG_PUBLICO = PASTA / "publico.json"
PORTA_PADRAO = 8501


def _json(p):
    try:
        return json.loads(p.read_text(encoding="utf-8-sig"))
    except Exception:
        return {}


def rede():
    """Endereço oficial e porta do servidor da rede (rede.json)."""
    r = _json(REDE)
    try:
        porta = int(r.get("porta") or PORTA_PADRAO)
    except (TypeError, ValueError):
        porta = PORTA_PADRAO
    return {"endereco": (r.get("endereco") or "").strip(), "porta": porta}


def url(host, porta):
    return f"http://{host}" + ("" if porta == 80 else f":{porta}")


def ips():
    nome = socket.gethostname()
    out = set()
    try:
        for info in socket.getaddrinfo(nome, None, socket.AF_INET):
            if not info[4][0].startswith(("127.", "169.254.")):
                out.add(info[4][0])
    except Exception:
        pass
    try:  # IP da placa usada para sair para a rede (não envia nada)
        with socket.socket(socket.AF_INET, socket.SOCK_DGRAM) as s:
            s.connect(("10.255.255.255", 1))
            ip = s.getsockname()[0]
            if not ip.startswith(("127.", "169.254.")):
                out.add(ip)
    except Exception:
        pass
    return sorted(out)


def enderecos(porta=None):
    """[(rótulo, url)] do mais fácil ao mais garantido: nome oficial, nome do computador, IP."""
    r = rede()
    porta = porta or r["porta"]
    out = []
    if r["endereco"]:
        out.append(("Endereço oficial", url(r["endereco"], porta)))
    out.append(("Nome do computador", url(socket.gethostname().lower(), porta)))
    out += [("Pelo número (IP)", url(ip, porta)) for ip in ips()]
    return out


def link_publico():
    """(link do site público para os alunos, se muda a cada reinício)."""
    try:
        link = LINK_PUBLICO.read_text(encoding="utf-8-sig").strip()
    except Exception:
        return None, False
    return (link or None), _json(CFG_PUBLICO).get("tunel") == "rapido"


def qr_png(texto, escala=8):
    """QR code em PNG (bytes) ou None se a biblioteca não estiver instalada."""
    try:
        import segno
    except ImportError:
        return None
    buf = io.BytesIO()
    segno.make(texto, error="m").save(buf, kind="png", scale=escala, border=2)
    return buf.getvalue()


def _img(texto, tam="5cm"):
    png = qr_png(texto, 10)
    if not png:
        return ""
    return (f"<img alt='QR code' style='width:{tam};height:{tam}' "
            f"src='data:image/png;base64,{base64.b64encode(png).decode()}'>")


def folha_html():
    """Folha A4 para imprimir ou mandar por e-mail: endereço grande, QR code e plano B."""
    ends = enderecos()
    principal = ends[0][1]
    outros = "".join(f"<li>{html.escape(r)}: <b>{html.escape(u)}</b></li>" for r, u in ends[1:])
    pub, rapido = link_publico()
    bloco_pub = ""
    if pub:
        aviso = "<p class='obs'>Este link muda quando o servidor reinicia; imprima de novo se mudar.</p>" if rapido else ""
        bloco_pub = (f"<section><h2>Para os alunos (pela internet)</h2><div class='linha'>{_img(pub, '4cm')}"
                     f"<p class='url'>{html.escape(pub)}</p></div>{aviso}</section>")
    return f"""<!DOCTYPE html><html lang="pt-BR"><head><meta charset="utf-8">
<title>Acesso ao Verificador ABNT</title>
<style>
  @page {{ size: A4; margin: 2cm; }}
  body {{ font-family: Arial, Helvetica, sans-serif; color: #1f2937; max-width: 17cm; margin: 1.5cm auto; }}
  h1 {{ font-size: 26pt; margin: 0 0 .2cm; color: #0f3a5f; }}
  .sub {{ font-size: 13pt; color: #4b5563; margin: 0 0 1cm; }}
  .linha {{ display: flex; gap: 1cm; align-items: center; }}
  .url {{ font-size: 22pt; font-weight: bold; word-break: break-all; color: #0f3a5f; }}
  h2 {{ font-size: 14pt; margin: 1cm 0 .3cm; border-top: 1px solid #d1d5db; padding-top: .6cm; }}
  ol, ul {{ font-size: 12pt; line-height: 1.6; }}
  .obs {{ font-size: 10pt; color: #6b7280; }}
</style></head><body>
<h1>Verificador ABNT</h1>
<p class="sub">Biblioteca da EESC-USP · confere o trabalho (.docx ou PDF) segundo a ABNT e as Diretrizes USP</p>
<div class="linha">{_img(principal)}<div><p>Abra no navegador (Chrome, Edge, Firefox):</p>
<p class="url">{html.escape(principal)}</p><p class="obs">ou aponte a câmera do celular para o QR code</p></div></div>
<h2>Como usar</h2>
<ol><li>Abra o endereço acima. Não precisa instalar nada.</li>
<li>Arraste o arquivo do trabalho para a área indicada.</li>
<li>Veja os pontos marcados e baixe o arquivo com os comentários.</li></ol>
<h2>Se o endereço não abrir</h2>
<ul>{outros}</ul>
<p class="obs">Funciona nos computadores ligados à rede da USP. O servidor fica no computador
{html.escape(socket.gethostname())}, que precisa estar ligado.</p>
{bloco_pub}
</body></html>"""


def dados_para_sti():
    """Dados técnicos que a STI pede para criar um nome (DNS) e fixar o IP do servidor."""
    mac = uuid.getnode()
    mac_txt = ":".join(f"{(mac >> s) & 0xff:02X}" for s in range(40, -1, -8))
    r = rede()
    return "\n".join([
        "Verificador ABNT - dados do servidor (para a STI)",
        "",
        f"Nome do computador: {socket.gethostname()}",
        f"IP atual: {', '.join(ips()) or '(não identificado)'}",
        f"Endereço físico (MAC) da placa de rede: {mac_txt}",
        f"Porta do serviço: {r['porta']} (TCP, só na rede interna)",
        "",
        "Pedido: um nome na rede (ex.: verificador.eesc.usp.br) apontando para este computador e um IP fixo",
        "(ou reserva de IP no DHCP) para ele. Quando o nome existir, rodar definir_endereco.bat neste computador.",
    ]) + "\n"


def gravar_folhas():
    """Atualiza a pasta compartilhar/ (chamado pelo servidor ao iniciar). Erros não param o servidor."""
    try:
        d = PASTA / "compartilhar"
        d.mkdir(exist_ok=True)
        (d / "Acesso ao Verificador (imprimir).html").write_text(folha_html(), encoding="utf-8")
        (d / "para_STI.txt").write_text(dados_para_sti(), encoding="utf-8")
    except Exception:
        pass
