import re
import shutil
import subprocess
import sys
import tempfile
from datetime import datetime, timedelta
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path

from docx import Document
from docx.shared import Pt
import holidays
from num2words import num2words
import pdfplumber

# --- Constantes ---
PERCENTUAL_LC = 0.03
PERCENTUAL_JW = 0.05

MESES = [
    "",
    "JANEIRO",
    "FEVEREIRO",
    "MARÇO",
    "ABRIL",
    "MAIO",
    "JUNHO",
    "JULHO",
    "AGOSTO",
    "SETEMBRO",
    "OUTUBRO",
    "NOVEMBRO",
    "DEZEMBRO",
]


# --- Helpers Utilitários ---
def parse_float(val) -> float:
  """Converte string formatada em BRL (ex: '1.234,56') para float."""
  clean = re.sub(r"[^\d,.-]", "", str(val or "")).replace(".", "").replace(",", ".")
  return float(clean) if clean else 0.0


def parse_valor_mesclado(val) -> float:
  """Extrai o primeiro valor monetário (0.000,00) de uma célula.

  Em algumas notas o pdfplumber mescla várias colunas numéricas em uma só
  célula de tabela (ex: 'VALOR TOTAL', 'B.CALC. ICMS' etc. viram
  '1.350,75 0,00 0,00 0,00 0,00'). Nesses casos usamos apenas o primeiro
  valor, que corresponde à coluna desejada.
  """
  texto = str(val or "")
  if m := re.search(r"-?\d{1,3}(?:\.\d{3})*,\d{2}", texto):
    return parse_float(m.group(0))
  return parse_float(texto)


def parece_codigo_item(valor) -> bool:
  """Identifica se a célula é um código de item de tabela (linha de dado).

  Aceita tanto códigos totalmente numéricos ('2000000000576') quanto
  códigos com separadores, como '2-2' ou '12.3' (comuns em notas de
  combustível/serviço), mas rejeita células de cabeçalho como
  'COD.\\nPROD.'.
  """
  texto = str(valor or "").strip()
  if not texto:
    return False
  return bool(re.fullmatch(r"\d+([./\-]\d+)*", texto))


def format_brl(val: float) -> str:
  return f"{val:,.2f}".translate(str.maketrans(",.", ".,"))


def format_extenso(val: float) -> str:
  return num2words(val, lang="pt_BR", to="currency").upper()


def retroceder_dias_uteis(data_ref: datetime, dias: int = 3) -> datetime:
  """Retrocede dias úteis considerando feriados estaduais do Ceará."""
  feriados = holidays.BR(subdiv="CE", years=data_ref.year)
  feriados.update({
      datetime(data_ref.year, 4, 13).date(): "Aniversário Fortaleza",
      datetime(data_ref.year, 8, 15).date(): "Nossa Senhora",
  })

  atual = data_ref
  while dias > 0:
    atual -= timedelta(days=1)
    if atual.weekday() < 5 and atual.date() not in feriados:
      dias -= 1
  return atual


# --- Processamento de PDF ---


def limpar_descricao_servico(descricao: str) -> str:
  """Remove da descrição do serviço o que é específico da nota e não deve
  ir para a proposta: valores, cálculo qtd x unitário, duração e o local
  de execução (residência inclusiva / unidade).

  Ex.: '... da equipe com duração de 2 dias. 01 x 12.000,00 = 12.000,00'
       -> '... da equipe'
       '... DE ESGOTO NA RESIDENCIA INCLUSIVA I NO VALOR DE R$ 1.860,00'
       -> '... DE ESGOTO'
  """
  flags = re.IGNORECASE
  texto = re.sub(r"\s+", " ", descricao or "").strip()

  # Valores: "NO VALOR DE R$ 1.860,00", "NO VALOR VALOR DE R$ ...", "R$ 682,80"
  texto = re.sub(r"\s*\bNO\s+VALOR(?:\s+VALOR)?(?:\s+DE)?\s*R\$\s*[\d.,]*\d", "", texto, flags=flags)
  texto = re.sub(r"\s*R\$\s*[\d.,]*\d", "", texto)
  # Cálculo "01 x 12.000,00 = 12.000,00"
  texto = re.sub(r"\s*\b\d+\s*[xX]\s*[\d.,]*\d\s*=\s*[\d.,]*\d", "", texto)
  # Duração: "com duração de 2 dias"
  texto = re.sub(
      r"\s*,?\s*\bcom\s+dura[çc][ãa]o\s+de\s+\d+\s*(?:dias?|horas?|meses|m[êe]s|semanas?)\b",
      "",
      texto,
      flags=flags,
  )
  # Local: "NA UNIDADE DE RESIDÊNCIA INCLUSIVA II", "DA RESIDENCIA INCLUSIVA V"
  texto = re.sub(
      r"\s*\b(?:NA|NO|DA|DO|EM)\s+(?:UNIDADE\s+(?:DE\s+|DA\s+)?)?RESID[ÊE]NCIA\s+INCLUSIVA\s+[IVX]+\b",
      "",
      texto,
      flags=flags,
  )
  # Local no fim: "DA UNIDADE DE MORRINHOS", "da unidade de São Luiz do Curu"
  texto = re.sub(r"\s*\b(?:NA|DA|EM)\s+UNIDADE\s+DE\s+[^,.;]+$", "", texto, flags=flags)

  texto = re.sub(r"\s+([,.;])", r"\1", texto)
  texto = re.sub(r"\s+", " ", texto)
  return texto.strip(" ,.;-")


def separar_obs(descricao: str) -> tuple[str, str]:
  """Separa o 'OBS: ...' da descrição do serviço, para que ele vá para a
  linha do cliente (como nas NF-e de produto) e não para o item da tabela.

  Ex.: 'SERVIÇO DE PINTURA ... - OBS: CRECHE CANTINHO FELIZ II.'
       -> ('SERVIÇO DE PINTURA ...', 'CRECHE CANTINHO FELIZ II')
  """
  partes = re.split(r"\bOBS\s*:", descricao or "", maxsplit=1, flags=re.IGNORECASE)
  if len(partes) < 2:
    return descricao or "", ""
  obs = re.sub(r"\s+", " ", partes[1]).strip(" ,.;-")
  return partes[0].strip(" ,.;-"), obs



def extrair_dados_pdf_produto(caminho_pdf: Path, txt_extraido: str) -> dict:
  """Lógica original para notas fiscais de produtos (NF-e)."""
  dados = {
      "numero_nf": "000",
      "cliente": "",
      "cnpj": "",
      "data_emissao": datetime.now(),
      "itens": [],
      "obs": "",
  }
  
  # Extração de tabelas
  itens_encontrados = {}
  with pdfplumber.open(caminho_pdf) as pdf:
    for page in pdf.pages:
      for table in page.extract_tables():
        if not table:
          continue

        header_index = next(
            (
                i
                for i, row in enumerate(table)
                if row and any(
                    "DESCRIÇÃO DO PRODUTO" in str(c or "").upper()
                    for c in row
                )
            ),
            None,
        )
        if header_index is not None:
          header_row = table[header_index]
          headers = [str(c or "").upper() for c in header_row]
          desc_col = next((i for i, h in enumerate(headers) if "DESCRIÇÃO" in h), 0)
          qtd_col = next((i for i, h in enumerate(headers) if "QTD" in h), None)
          unit_col = next((i for i, h in enumerate(headers) if "VLR UNIT" in h or "VL. UNIT" in h), None)
          total_col = next((i for i, h in enumerate(headers) if "VLR TOTAL" in h or "VL. TOTAL" in h), None)

          if qtd_col is not None and unit_col is not None and total_col is not None:
            for row in table[header_index + 1:]:
              if not row or desc_col >= len(row):
                continue
              descricao_bruta = str(row[desc_col] or "").strip()
              codigo = re.match(r"^(\d{10,})\s*-\s*", descricao_bruta)
              if not codigo:
                continue

              descricao = re.sub(r"^\d{10,}\s*-\s*", "", descricao_bruta)
              descricao = re.sub(r"\n*\s*\[NCM\s+\d+\]\s*$", "", descricao, flags=re.IGNORECASE)
              descricao = re.sub(r"\n+", " ", descricao)
              descricao = re.sub(r"\s+", " ", descricao).strip()
              if not descricao:
                continue

              qtd_txt = str(row[qtd_col] or "")
              unit_txt = str(row[unit_col] or "")
              total_txt = str(row[total_col] or "")

              compact_qtd = re.sub(r"[.\s]", "", qtd_txt)
              qtd_match = re.search(r"-?\d+,\d+", compact_qtd)
              qtd = parse_float(qtd_match.group(0)) if qtd_match else parse_float(qtd_txt)

              compact_unit = re.sub(r"[.\s]", "", unit_txt)
              compact_total = re.sub(r"[.\s]", "", total_txt)
              vlr_unit = parse_float(
                  re.search(r"-?\d+,\d+", compact_unit).group(0)
                  if re.search(r"-?\d+,\d+", compact_unit)
                  else unit_txt
              )
              total_match = re.search(r"-?\d+,\d+", compact_total)
              vlr_total = parse_float(total_match.group(0) if total_match else total_txt)

              und_match = re.search(r"\b(UN|UNID|ME|MT|PA|PC|KG|M)\b", qtd_txt, re.IGNORECASE)
              und = und_match.group(1).upper() if und_match else ""
              if not und:
                compact_letters = re.sub(r"[\.\s\[\]]", "", qtd_txt)
                und_match = re.search(r"(UN|ME|MT|PA|PC|KG)$", compact_letters, re.IGNORECASE)
                und = und_match.group(1).upper() if und_match else "UN"

              chave = f"{codigo.group(1)}|{descricao}|{qtd}|{vlr_unit}|{vlr_total}"
              if chave not in itens_encontrados:
                itens_encontrados[chave] = {
                    "descricao": descricao,
                    "und": und,
                    "qtd": qtd,
                    "vlr_unit": vlr_unit,
                    "vlr_total": vlr_total,
                }

        for row in table:
          if row and len(row) >= 9 and parece_codigo_item(row[0]):
            try:
              descricao = re.sub(r"\s+", " ", str(row[1] or "").replace("\n", " ")).strip()
              # Remove nota legal (ex: "ICMS monofásico...Convênio ICMS...")
              # que às vezes fica colada na descrição por quebra de linha na tabela do PDF.
              descricao = re.split(r"\s+ICMS monofásico", descricao, flags=re.IGNORECASE)[0].strip()
              dados["itens"].append({
                  "descricao": descricao,
                  "und": str(row[5] or ""),
                  "qtd": parse_float(row[6]),
                  "vlr_unit": parse_float(row[7]),
                  "vlr_total": parse_valor_mesclado(row[8]),
              })
            except (ValueError, TypeError):
              continue

  if itens_encontrados:
    dados["itens"] = list(itens_encontrados.values())

  # Extração de cabeçalho via Regex
  if m := re.search(r"Nº[:\s]*([\d.]+)", txt_extraido):
    numero_limpo = m.group(1).replace(".", "").lstrip("0")
    dados["numero_nf"] = numero_limpo or "0"

  # A data de emissão fica na linha seguinte ao cabeçalho "DATA DE/DA EMISSÃO",
  # na mesma posição relativa (última data da linha de valores).
  linhas_txt = txt_extraido.split("\n")
  data_encontrada = False
  for i, linha in enumerate(linhas_txt):
    if re.search(r"DATA D[AE] EMISS[ÃA]O", linha, re.IGNORECASE) and i + 1 < len(linhas_txt):
      if datas := re.findall(r"\d{2}/\d{2}/\d{4}", linhas_txt[i + 1]):
        dados["data_emissao"] = datetime.strptime(datas[-1], "%d/%m/%Y")
        data_encontrada = True
      break
  if not data_encontrada and (m := re.search(r"\d{2}/\d{2}/\d{4}", txt_extraido)):
    dados["data_emissao"] = datetime.strptime(m.group(0), "%d/%m/%Y")

  bloco_destinatario = ""
  if m := re.search(
      r"DESTINAT[ÁA]RIO\s*/\s*REMETENTE(.*?)(?=TOTAL DOS|C[ÁA]LCULO DO IMPOSTO|FATURA|TRANSPORTADOR|DADOS ADICIONAIS|$)",
      txt_extraido,
      re.DOTALL | re.IGNORECASE,
  ):
    bloco_destinatario = m.group(1)

  cnpjs_destinatario = re.findall(
      r"\d{2}\.\d{3}\.\d{3}/\d{4}-\d{2}",
      bloco_destinatario,
  )
  if cnpjs_destinatario:
    dados["cnpj"] = cnpjs_destinatario[0]
  elif m := re.search(
      r"CNPJ\s*/\s*CPF[^\d]*(\d{2}\.\d{3}\.\d{3}/\d{4}-\d{2})",
      txt_extraido,
      re.IGNORECASE,
  ):
    dados["cnpj"] = m.group(1)
  elif m := re.search(r"CNPJ/CPF[^\d]*(\d{2}\.\d{3}\.\d{3}/\d{4}-\d{2})", txt_extraido):
    dados["cnpj"] = m.group(1).strip()
  if m := re.search(r"OBS:\s*([^\n]+)", txt_extraido, re.IGNORECASE):
    dados["obs"] = re.sub(
        r"\s*\.?\s*DOCUMENTO EMITIDO POR ME OU EPP OPTANTE PELO SIMPLES\b.*$",
        "",
        m.group(1).strip(),
        flags=re.IGNORECASE,
    ).strip()

  linhas = txt_extraido.split("\n")
  if bloco_destinatario:
    if m := re.search(
        r"NOME\s*/\s*RAZ[ÃA]O\s+SOCIAL[^\n]*\n([^\n]+)",
        bloco_destinatario,
        re.IGNORECASE,
    ):
      nome_linha = m.group(1).strip()
      nome_linha = re.split(
          r"\s+\d{2}\.\d{3}\.\d{3}/\d{4}-\d{2}",
          nome_linha,
          maxsplit=1,
      )[0].strip()
      dados["cliente"] = nome_linha

  for i, linha in enumerate(linhas):
    if "NOME/RAZÃO SOCIAL" in linha:
      resto = linha.split("NOME/RAZÃO SOCIAL")[-1].strip()
      dados["cliente"] = (
          resto if (resto and "CNPJ" not in resto)
          else (re.sub(r"\s*\d{2}\.\d{3}\.\d{3}/.*", "", linhas[i + 1]).strip() if i + 1 < len(linhas) else "")
      )
      break

  return dados

def extrair_dados_pdf_servico(txt_extraido: str) -> dict:
  """Nova lógica dedicada à Nota Fiscal de Serviço (NFS-e) de Fortaleza."""
  dados = {
      "numero_nf": "000",
      "cliente": "",
      "cnpj": "",
      "data_emissao": datetime.now(),
      "itens": [],
      "obs": "",
  }

  # 1. Número da NFS-e
  if m := re.search(r"Número da\s*NFS-e\s*(\d+)", txt_extraido, re.IGNORECASE):
      dados["numero_nf"] = m.group(1)
  elif m := re.search(r"NFS-e\s*(\d+)", txt_extraido):
      dados["numero_nf"] = m.group(1)

  # 2. Data de Emissão
  if m := re.search(r"(\d{2}/\d{2}/\d{4})", txt_extraido):
      dados["data_emissao"] = datetime.strptime(m.group(1), "%d/%m/%Y")

  # 3. CNPJ do Tomador
  if m := re.search(r"(\d{2}\.\d{3}\.\d{3}/\d{4}-\d{2})", txt_extraido):
      dados["cnpj"] = m.group(1)

  # 4. Cliente e Observação a partir da discriminação
  descricao_bruta = ""
  if m := re.search(r"DISCRIMINAÇÃO DOS SERVIÇOS\n(.*?)(?=\n(-)?[A-Z]|\nValor|\nCálculo)", txt_extraido, re.DOTALL | re.IGNORECASE):
      descricao_bruta = m.group(1).replace("\n", " ").strip()
  else:
      if m := re.search(r"DISCRIMINAÇÃO DOS SERVIÇOS(.*?)Valor", txt_extraido, re.DOTALL | re.IGNORECASE):
           descricao_bruta = m.group(1).replace("\n", " ").strip()

  descricao_limpa, dados["obs"] = separar_obs(descricao_bruta)
  descricao_limpa = limpar_descricao_servico(descricao_limpa)

  # 5. Nome do Cliente (Tomador)
  if m := re.search(r"DADOS DO TOMADOR DE SERVIÇOS[^\n]*\n([^\n]+)\n", txt_extraido):
      linhas = txt_extraido.split("\n")
      for i, linha in enumerate(linhas):
          if "DADOS DO TOMADOR DE SERVIÇOS" in linha:
              for possivel_cliente in linhas[i+1:i+5]:
                  if possivel_cliente and len(possivel_cliente) > 5 and "CNPJ" not in possivel_cliente:
                      # CORREÇÃO 2: Remove o prefixo "Razão Social/Nome" se o PDF aglutinar na mesma linha
                      cliente_limpo = re.sub(r"^Razão Social/Nome\s*", "", possivel_cliente.strip(), flags=re.IGNORECASE)
                      dados["cliente"] = cliente_limpo.strip()
                      break
              break

  # 6. Valor Líquido ou Valor do Serviço
  vlr_total = 0.0
  if m := re.search(r"Valor Líquido R\$\s*([\d.,]+)", txt_extraido):
       vlr_total = parse_float(m.group(1))
  elif m := re.search(r"Valor dos Serviços R\$\s*([\d.,]+)", txt_extraido):
       vlr_total = parse_float(m.group(1))

  # 7. Registra o serviço na tabela (Qtde: 1)
  dados["itens"].append({
      "descricao": descricao_limpa if descricao_limpa else "PRESTAÇÃO DE SERVIÇOS",
      "und": "SV",
      "qtd": 1.0,
      "vlr_unit": vlr_total,
      "vlr_total": vlr_total
  })

  return dados

def extrair_dados_pdf_danfse(txt_extraido: str) -> dict:
  """Extrai dados do Documento Auxiliar da NFS-e (DANFSe v2.0) - modelo nacional.

  Layout diferente da NFS-e "antiga": não há "DISCRIMINAÇÃO DOS SERVIÇOS" nem
  "DADOS DO TOMADOR DE SERVIÇOS". O item de serviço fica descrito no bloco
  "Descrição do Serviço", dentro da seção "SERVIÇO PRESTADO", e o tomador
  fica na seção "TOMADOR/ADQUIRENTE".
  """
  dados = {
      "numero_nf": "000",
      "cliente": "",
      "cnpj": "",
      "data_emissao": datetime.now(),
      "itens": [],
      "obs": "",
  }

  flags = re.IGNORECASE

  # 1. Número da NFS-e (primeiro valor da linha logo após o cabeçalho)
  if m := re.search(r"N[ÚU]MERO DA NFS-e[^\n]*\n(\d+)", txt_extraido, flags):
      dados["numero_nf"] = m.group(1)

  # 2. Data de Emissão: a linha traz [número | competência | emissão | hora];
  # pegamos a data associada ao horário (emissão), não a da competência.
  if m := re.search(
      r"N[ÚU]MERO DA NFS-e[^\n]*\n\d+\s+\d{2}/\d{2}/\d{4}\s+(\d{2}/\d{2}/\d{4})\s*\d{2}:\d{2}:\d{2}",
      txt_extraido,
      flags,
  ):
      dados["data_emissao"] = datetime.strptime(m.group(1), "%d/%m/%Y")
  elif m := re.search(r"(\d{2}/\d{2}/\d{4})", txt_extraido):
      dados["data_emissao"] = datetime.strptime(m.group(1), "%d/%m/%Y")

  # 3. Município do documento ("Município: Fortaleza - CE" ou "Fortaleza/CE"),
  # usado para "limpar" a linha de nome do tomador (nas colunas mescladas o
  # município/UF/CEP ficam colados ao nome).
  cidade_doc, uf_doc = "", ""
  if m := re.search(r"Munic[íi]pio:\s*(.+?)\s*[-/]\s*([A-Z]{2})\b", txt_extraido):
      cidade_doc, uf_doc = m.group(1).strip(), m.group(2)

  # 4. Bloco do Tomador/Adquirente (CNPJ e Nome)
  bloco_tomador = ""
  if m := re.search(
      r"TOMADOR\s*/\s*ADQUIRENTE(.*?)(?=DESTINAT[ÁA]RIO DA OPERA[ÇC][ÃA]O|SERVI[ÇC]O PRESTADO|$)",
      txt_extraido,
      re.DOTALL | flags,
  ):
      bloco_tomador = m.group(1)

  if m := re.search(
      r"(\d{2}\.\d{3}\.\d{3}/\d{4}-\d{2}|\d{3}\.\d{3}\.\d{3}-\d{2})", bloco_tomador
  ):
      dados["cnpj"] = m.group(1)

  if m := re.search(r"Nome\s*/\s*Nome Empresarial[^\n]*\n([^\n]+)", bloco_tomador, flags):
      nome_linha = m.group(1).strip()
      if cidade_doc and re.search(rf"\s+{re.escape(cidade_doc)}\s*/\s*{uf_doc}\b", nome_linha, flags):
          nome_linha = re.split(
              rf"\s+{re.escape(cidade_doc)}\s*/\s*{uf_doc}\b", nome_linha, flags=flags
          )[0].strip()
      else:
          nome_linha = re.sub(
              r"\s+\S+\s*/\s*[A-Z]{2}\s+[\d.]+\s*/\s*[\d.\-]+$", "", nome_linha
          ).strip()
      dados["cliente"] = nome_linha

  # 5. Descrição do Serviço (item único da nota)
  descricao_limpa = "PRESTAÇÃO DE SERVIÇOS"
  if m := re.search(
      r"Descri[çc][ãa]o do Servi[çc]o\s*\n(.*?)\nTRIBUTA[ÇC][ÃA]O MUNICIPAL",
      txt_extraido,
      re.DOTALL | flags,
  ):
      descricao_bruta, dados["obs"] = separar_obs(m.group(1))
      descricao_bruta = limpar_descricao_servico(descricao_bruta)
      if descricao_bruta:
          descricao_limpa = descricao_bruta

  # 6. Valor Líquido da NFS-e. A linha de totais tem 4 colunas:
  # "Total das Retenções | VALOR LÍQUIDO | Total do IBS/CBS | LÍQUIDO + IBS/CBS".
  # Colunas vazias aparecem como "-", então tokenizamos a linha em vez de
  # contar apenas os valores "R$" (que mudam de posição conforme as retenções).
  vlr_total = 0.0
  if m := re.search(
      r"VALOR L[ÍI]QUIDO DA NFS-e\s+Total do IBS/CBS[^\n]*\n([^\n]+)",
      txt_extraido,
      flags,
  ):
      tokens = re.sub(r"R\$\s*", "", m.group(1)).split()
      if len(tokens) >= 4:
          vlr_total = parse_float(tokens[1])
      else:
          valores = re.findall(r"R\$\s*([\d.,]+)", m.group(1))
          if valores:
              vlr_total = parse_float(valores[0])
  if not vlr_total and (
      m := re.search(r"VALOR DA OPERA[ÇC][ÃA]O\s*/\s*SERVI[ÇC]O[^\n]*\n([^\n]+)", txt_extraido, flags)
  ):
      valores_linha = re.findall(r"R\$\s*([\d.,]+)", m.group(1))
      if valores_linha:
          vlr_total = parse_float(valores_linha[0])

  dados["itens"].append({
      "descricao": descricao_limpa,
      "und": "SV",
      "qtd": 1.0,
      "vlr_unit": vlr_total,
      "vlr_total": vlr_total,
  })

  return dados


def extrair_dados_pdf(caminho_pdf: Path) -> dict:
  """Função roteadora: extrai o texto base e direciona para a função correta."""
  txt_extraido = ""
  with pdfplumber.open(caminho_pdf) as pdf:
      for page in pdf.pages:
          txt_extraido += (page.extract_text() or "") + "\n"

  txt_upper = txt_extraido.upper()
  is_danfse = "DANFSE" in txt_upper
  is_servico = (
      is_danfse
      or "NOTA FISCAL DE SERVIÇO" in txt_upper
      or "NFS-e" in txt_extraido
  )

  if is_danfse:
      # Alguns DANFSe saem do pdfplumber sem espaços entre as palavras
      # ("NÚMERODANFS-e"). Reextrai com tolerância menor para recuperá-los.
      with pdfplumber.open(caminho_pdf) as pdf:
          txt_danfse = "\n".join(
              (page.extract_text(x_tolerance=1.5) or "") for page in pdf.pages
          )
      return extrair_dados_pdf_danfse(txt_danfse)
  elif is_servico:
      return extrair_dados_pdf_servico(txt_extraido)
  else:
      return extrair_dados_pdf_produto(caminho_pdf, txt_extraido)
  

def _dec(val) -> Decimal:
  """Converte para Decimal a partir da representação em string (evita ruído de float)."""
  return Decimal(str(val))


def _arred(val: Decimal) -> Decimal:
  """Arredonda para centavos no padrão comercial (0,005 -> 0,01)."""
  return val.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def reajustar_valores(itens: list, percentual: float) -> tuple[list, float]:
  """Aplica a margem garantindo que a proposta feche: em cada linha
  unitário × quantidade = total, e o total da proposta = soma das linhas."""
  fator = 1 + _dec(percentual)
  novos_itens, soma = [], Decimal("0")

  for i in itens:
    unit = _arred(_dec(i["vlr_unit"]) * fator)
    total = _arred(unit * _dec(i["qtd"]))
    novos_itens.append({**i, "vlr_unit": float(unit), "vlr_total": float(total)})
    soma += total

  return novos_itens, float(soma)


# --- Manipulação de Word ---
def substituir_texto(paragrafo, novo_texto: str):
  """Substitui o texto preservando a formatação do primeiro run."""
  if not paragrafo.runs:
    paragrafo.text = novo_texto
    return
  paragrafo.runs[0].text = novo_texto
  for r in paragrafo.runs[1:]:
    r.text = ""


def style_table(tabela, is_jw: bool):
  """Aplica Mongolian Baiti 9pt em toda a tabela. Se for JW, define TODA a tabela em negrito."""
  for idx_row, row in enumerate(tabela.rows):
    is_header = idx_row == 0
    for cell in row.cells:
      for p in cell.paragraphs:
        for r in p.runs:
          r.font.name = "Mongolian Baiti"
          r.font.size = Pt(9)
          r.font.bold = True if is_jw else is_header


def preencher_tabela(tabela, itens: list, is_jw: bool):
  """Preenche os dados da tabela, mantendo alinhamentos e aplicando estilo."""
  if not tabela.rows:
    return

  headers = [c.text.upper() for c in tabela.rows[0].cells]
  col_map = {
      "num": next(
          (
              i
              for i, h in enumerate(headers)
              if any(x in h for x in ["ORDEM", "ITEM", "Nº"])
          ),
          0,
      ),
      "desc": next(
          (
              i
              for i, h in enumerate(headers)
              if any(x in h for x in ["DESC", "PRODUTO", "SERVIÇO"])
          ),
          1,
      ),
      "und": next(
          (
              i
              for i, h in enumerate(headers)
              if any(x in h for x in ["UND", "UNID"])
          ),
          2,
      ),
      "qtd": next(
          (
              i
              for i, h in enumerate(headers)
              if any(x in h for x in ["QTD", "QUANT"])
          ),
          3,
      ),
      "unit": next(
          (
              i
              for i, h in enumerate(headers)
              if any(x in h for x in ["UNIT", "PR. UNIT"])
          ),
          4,
      ),
      "total": next(
          (
              i
              for i, h in enumerate(headers)
              if any(x in h for x in ["TOTAL", "PR. TOTAL"])
          ),
          5,
      ),
  }

  alinhamentos = {
      col_idx: tabela.rows[1].cells[col_idx].paragraphs[0].alignment
      for col_idx in col_map.values()
      if len(tabela.rows) > 1 and tabela.rows[1].cells[col_idx].paragraphs
  }

  for idx, item in enumerate(itens):
    if idx + 1 >= len(tabela.rows):
      tabela.add_row()
    cells = tabela.rows[idx + 1].cells

    valores = {
        "num": str(idx + 1),
        "desc": item["descricao"],
        "und": item["und"],
        "qtd": (
            f"{item['qtd']:.0f}"
            if item["qtd"].is_integer()
            else f"{item['qtd']:.2f}".replace(".", ",")
        ),
        "unit": f"R$ {format_brl(item['vlr_unit'])}",
        "total": f"R$ {format_brl(item['vlr_total'])}",
    }

    for chave, col_idx in col_map.items():
      if col_idx < len(cells):
        cells[col_idx].text = valores[chave]
        if align := alinhamentos.get(col_idx):
          if cells[col_idx].paragraphs:
            cells[col_idx].paragraphs[0].alignment = align

  style_table(tabela, is_jw)


def preencher_word(
    template_path: Path,
    output_path: Path,
    dados: dict,
    itens: list,
    total: float,
    is_jw: bool,
):
  """Gera a proposta preenchendo os dados no Word."""
  doc = Document(template_path)
  dt = retroceder_dias_uteis(dados["data_emissao"], 3)
  data_fmt = f"{dt.strftime('%d')} DE {MESES[dt.month]} DE {dt.year}"
  val_str, ext_str = format_brl(total), format_extenso(total)

  for p in doc.paragraphs:
    txt = p.text.upper()
    if txt.startswith("FORTALEZA") and " DE " in txt:
      substituir_texto(
          p, f"{'FORTALEZA' if p.text.isupper() else 'Fortaleza'}, {data_fmt}"
      )
    elif "CLIENTE:" in txt and dados.get("cliente"):
      partes = [f"Cliente: {dados['cliente']}"] + (
          [dados["obs"]] if dados.get("obs") else []
      )
      if is_jw and dados.get("cnpj"):
        partes.append(f"CNPJ: {dados['cnpj']}")
      substituir_texto(p, "\n".join(partes))
    elif "CNPJ:" in txt and not is_jw and dados.get("cnpj"):
      substituir_texto(p, f"CNPJ: {dados['cnpj']}")
    elif is_jw and "VALOR DA PROPOSTA" in txt:
      substituir_texto(p, f"Valor da Proposta R$ {val_str} ({ext_str})")
    elif not is_jw and "VALOR TOTAL DA PROPOSTA:" in txt:
      substituir_texto(p, f"VALOR TOTAL DA PROPOSTA:  R$ {val_str}")

  if doc.tables:
    preencher_tabela(doc.tables[0], itens, is_jw)

  doc.save(output_path)


# --- PDF Consolidado ---
def localizar_libreoffice() -> str | None:
  """Localiza o executável do LibreOffice/soffice no PATH."""
  for comando in ("libreoffice", "soffice"):
    if caminho := shutil.which(comando):
      return caminho
  return None


def localizar_word_windows() -> bool:
  """Indica se estamos no Windows; a conversão usa o Microsoft Word via COM."""
  return sys.platform == "win32"


def converter_docx_para_pdf_com_word(docx_path: Path, pasta_saida: Path) -> Path:
  """Converte DOCX para PDF usando o Microsoft Word instalado no Windows."""
  try:
    import pythoncom
    import win32com.client
  except ImportError as exc:
    raise RuntimeError(
        "Microsoft Word está disponível no Windows, mas a integração COM não está "
        "instalada. Execute 'pip install pywin32'."
    ) from exc

  pdf_path = pasta_saida / f"{docx_path.stem}.pdf"
  word = None
  documento = None
  pythoncom.CoInitialize()
  try:
    word = win32com.client.DispatchEx("Word.Application")
    word.Visible = False
    word.DisplayAlerts = 0
    documento = word.Documents.Open(
        str(docx_path.resolve()),
        ReadOnly=True,
        AddToRecentFiles=False,
    )
    # 17 = wdExportFormatPDF. Não dependemos do módulo win32com.client.constants.
    documento.ExportAsFixedFormat(str(pdf_path.resolve()), 17)
  except Exception as exc:
    raise RuntimeError(
        f"Não foi possível converter '{docx_path.name}' pelo Microsoft Word: {exc}"
    ) from exc
  finally:
    if documento is not None:
      try:
        documento.Close(False)
      except Exception:
        pass
    if word is not None:
      try:
        word.Quit()
      except Exception:
        pass
    pythoncom.CoUninitialize()

  if not pdf_path.exists():
    raise RuntimeError(
        f"O Microsoft Word não gerou o PDF esperado para '{docx_path.name}'."
    )
  return pdf_path


def converter_docx_para_pdf_com_libreoffice(
    docx_path: Path, pasta_saida: Path, libreoffice: str
) -> Path:
  """Converte um DOCX em PDF usando LibreOffice em modo headless."""
  resultado = subprocess.run(
      [
          libreoffice,
          "--headless",
          "--convert-to",
          "pdf",
          "--outdir",
          str(pasta_saida),
          str(docx_path),
      ],
      capture_output=True,
      text=True,
      check=False,
  )

  pdf_path = pasta_saida / f"{docx_path.stem}.pdf"
  if resultado.returncode != 0 or not pdf_path.exists():
    detalhes = (resultado.stderr or resultado.stdout or "").strip()
    raise RuntimeError(
        f"Não foi possível converter '{docx_path.name}' para PDF pelo LibreOffice."
        + (f" Detalhes: {detalhes}" if detalhes else "")
    )

  return pdf_path


def converter_docx_para_pdf(docx_path: Path, pasta_saida: Path) -> Path:
  """Escolhe automaticamente Word (Windows) ou LibreOffice como conversor."""
  erros = []

  if localizar_word_windows():
    try:
      return converter_docx_para_pdf_com_word(docx_path, pasta_saida)
    except RuntimeError as exc:
      erros.append(str(exc))

  libreoffice = localizar_libreoffice()
  if libreoffice:
    try:
      return converter_docx_para_pdf_com_libreoffice(
          docx_path, pasta_saida, libreoffice
      )
    except RuntimeError as exc:
      erros.append(str(exc))

  if localizar_word_windows():
    raise RuntimeError(
        "Não foi possível converter o DOCX para PDF. No Windows, instale o "
        "Microsoft Word e execute 'pip install pywin32'."
        + (f" Detalhes: {' | '.join(erros)}" if erros else "")
    )

  raise RuntimeError(
      "Não foi encontrado um conversor DOCX→PDF. Instale o LibreOffice e deixe "
      "'libreoffice' ou 'soffice' no PATH, ou execute o programa em Windows com "
      "Microsoft Word + 'pip install pywin32'."
      + (f" Detalhes: {' | '.join(erros)}" if erros else "")
  )


def gerar_pdf_unico(propostas_docx: list[Path], output_path: Path) -> None:
  """Gera um único PDF concatenando todas as propostas na ordem recebida."""
  if not propostas_docx:
    return

  try:
    from pypdf import PdfReader, PdfWriter
  except ImportError as exc:
    raise RuntimeError(
        "A biblioteca 'pypdf' não está instalada. Execute 'pip install pypdf' "
        "para habilitar a geração do PDF consolidado."
    ) from exc

  writer = PdfWriter()

  with tempfile.TemporaryDirectory(prefix="propostas_pdf_") as temp_dir:
    pasta_temp = Path(temp_dir)

    for docx_path in propostas_docx:
      pdf_path = converter_docx_para_pdf(docx_path, pasta_temp)
      reader = PdfReader(str(pdf_path))
      for page in reader.pages:
        writer.add_page(page)

  writer.add_metadata(
      {
          "/Title": "Propostas Comerciais Consolidadas",
          "/Author": "Gerador de Propostas",
      }
  )

  # Grava primeiro em arquivo temporário para não deixar o PDF anterior
  # parcialmente sobrescrito caso a escrita falhe.
  caminho_temporario = output_path.with_suffix(".tmp.pdf")
  try:
    with caminho_temporario.open("wb") as arquivo_pdf:
      writer.write(arquivo_pdf)
    caminho_temporario.replace(output_path)
  finally:
    if caminho_temporario.exists():
      caminho_temporario.unlink()


# --- Fluxo Principal ---
def processar_notas():
  entrada, saida = Path("notas_entrada"), Path("propostas_saida")
  tpl_lc = (
      Path("template_lc.docx")
      if Path("template_lc.docx").exists()
      else Path("template.docx")
  )
  tpl_jw = Path("template_jw.docx")

  if not entrada.exists():
    entrada.mkdir()
    return print(
        f"Criando pasta '{entrada}'. Adicione os PDFs nela e execute novamente."
    )

  saida.mkdir(exist_ok=True)
  arquivos = sorted(entrada.glob("*.pdf"), key=lambda p: p.name.lower())

  if not arquivos:
    return print("Nenhum PDF encontrado em 'notas_entrada'.")

  # Mantém a ordem exata das propostas geradas para montar o PDF consolidado.
  propostas_docx = []

  for arquivo in arquivos:
    print(f"\n--- Processando: {arquivo.name} ---")
    dados = extrair_dados_pdf(arquivo)
    pasta_nf = saida / f"NF {dados['numero_nf']}"
    pasta_nf.mkdir(exist_ok=True)

    if tpl_lc.exists():
      itens_lc, tot_lc = reajustar_valores(dados["itens"], PERCENTUAL_LC)
      caminho_lc = pasta_nf / f"LC COMERCIAL NF {dados['numero_nf']}.docx"
      preencher_word(
          tpl_lc,
          caminho_lc,
          dados,
          itens_lc,
          tot_lc,
          is_jw=False,
      ) 
      propostas_docx.append(caminho_lc)
      print(
          f"  ✓ LC criada (+3.0%) - Data:"
          f" {dados['data_emissao'].strftime('%d/%m/%Y')}"
      )

    if tpl_jw.exists():
      margem_jw = PERCENTUAL_JW
      itens_jw, tot_jw = reajustar_valores(dados["itens"], margem_jw)
      caminho_jw = pasta_nf / f"JW COMERCIAL NF {dados['numero_nf']}.docx"
      preencher_word(
          tpl_jw,
          caminho_jw,
          dados,
          itens_jw,
          tot_jw,
          is_jw=True,
      )
      propostas_docx.append(caminho_jw)
      print(
          f"  ✓ JW criada (+{margem_jw*100:.2f}%) - Data:"
          f" {dados['data_emissao'].strftime('%d/%m/%Y')}"
      )

  if propostas_docx:
    caminho_pdf_unico = saida / "TODAS AS PROPOSTAS.pdf"
    try:
      gerar_pdf_unico(propostas_docx, caminho_pdf_unico)
      print(f"\n✓ PDF consolidado criado: {caminho_pdf_unico}")
    except RuntimeError as exc:
      print(f"\n⚠ Não foi possível gerar o PDF consolidado: {exc}")


if __name__ == "__main__":
  processar_notas()