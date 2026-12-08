"""Compartilhar o acesso: endereços (oficial, nome do computador, IP), QR code e folha para imprimir."""
import json

from verificador import acesso


def _rede(tmp_path, monkeypatch, conteudo):
    arq = tmp_path / "rede.json"
    if conteudo is not None:
        arq.write_text(json.dumps(conteudo), encoding="utf-8")
    monkeypatch.setattr(acesso, "REDE", arq)
    monkeypatch.setattr(acesso, "LINK_PUBLICO", tmp_path / "link.txt")


def test_sem_endereco_oficial_usa_nome_do_computador(tmp_path, monkeypatch):
    _rede(tmp_path, monkeypatch, None)
    ends = acesso.enderecos()
    assert ends[0][0] == "Nome do computador" and ends[0][1].endswith(":8501")


def test_endereco_oficial_vem_primeiro_e_porta_80_some_do_endereco(tmp_path, monkeypatch):
    _rede(tmp_path, monkeypatch, {"endereco": "verificador.eesc.usp.br", "porta": 80})
    ends = acesso.enderecos()
    assert ends[0] == ("Endereço oficial", "http://verificador.eesc.usp.br")
    assert all(":" not in u.removeprefix("http://") for _, u in ends)


def test_folha_para_imprimir(tmp_path, monkeypatch):
    _rede(tmp_path, monkeypatch, {"endereco": "verificador.eesc.usp.br", "porta": 8501})
    folha = acesso.folha_html()
    assert "http://verificador.eesc.usp.br:8501" in folha
    assert "data:image/png;base64," in folha            # QR code embutido
    assert "Para os alunos" not in folha                # sem site público, sem o bloco dele
    (tmp_path / "link.txt").write_text("https://exemplo.trycloudflare.com", encoding="utf-8")
    assert "https://exemplo.trycloudflare.com" in acesso.folha_html()


def test_dados_para_a_sti(tmp_path, monkeypatch):
    _rede(tmp_path, monkeypatch, None)
    txt = acesso.dados_para_sti()
    assert "Nome do computador:" in txt and "MAC" in txt and "definir_endereco.bat" in txt
