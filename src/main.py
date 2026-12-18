import sys
import re
from pathlib import Path

try:
    from openpyxl import Workbook
    from openpyxl.styles import Font
    from openpyxl.styles import PatternFill
except ImportError:
    Workbook = None


SETORES = {
    "SEMS",
    "SEDUC",
    "SEMOSP",
    "SEFIN",
    "SARH",
    "SECOM",
    "SEDEC",
    "SEMAP",
    "SEMOB",
    "SESP",
    "SEMCI",
    "SEDESO",
    "SEGOV",
    "PGM",
    "SEMMADA",
    "SEPLAN",
    "SESMT",
    "SELTC",
    "SEG",
    # Siglas históricas encontradas nas portarias de 2009.
    "SEMA",
    "SIC",
    # Siglas presentes nas portarias de 2008.
    "SEMASCAD",
    "SEDES",
    "SEMEAR",
    "SEMMA",
}

def listar_arquivos(pasta):
    # output fica na raiz do projeto
        output_dir = Path(__file__).resolve().parent.parent / "output"
        output_dir.mkdir(exist_ok=True)
    
        arquivo_saida = output_dir / "arquivos.txt"
    
        # Percorre também as subpastas e grava caminhos relativos para
        # distinguir arquivos com o mesmo nome em diretórios diferentes.
        arquivos = sorted(
            arquivo.relative_to(pasta).as_posix()
            for arquivo in pasta.rglob("*")
            if arquivo.is_file()
        )
    
        with arquivo_saida.open("w", encoding="utf-8") as f:
            for nome in arquivos:
                f.write(nome + "\n")
    
        print(f"Concluído: {len(arquivos)} arquivos encontrados.")
        print(f"Arquivo gerado: {arquivo_saida}")


def interpretar_portaria(arquivo, ano):
    """Extrai os campos disponíveis no padrão dos nomes dos arquivos."""
    stem = arquivo.stem
    match = re.search(
        r"portaria\s*n[ºo°.]?\s*(\d+)\s*[-/]\s*(\d{4})",
        stem,
        re.IGNORECASE,
    )
    if not match or match.group(2) != ano:
        return None

    numero = int(match.group(1))
    titulo = stem[match.end():].strip(" -_")
    partes = [parte.strip() for parte in titulo.split(" - ") if parte.strip()]
    complemento = ""
    if partes and (
        partes[-1].casefold() in {"conversão", "descanso"}
        or re.fullmatch(r"FG\s*\d+", partes[-1], re.IGNORECASE)
    ):
        complemento = partes.pop()
    setores = {setor.casefold(): setor for setor in SETORES}
    setores_ato = []
    partes_sem_setor = partes[:1]
    padrao_setor_final = re.compile(
        r"\s*\(\s*([A-Za-z]+)\s*\)$",
        re.IGNORECASE,
    )
    for parte in partes[1:]:
        chave = parte.strip().strip("()").casefold()
        if chave in setores:
            setores_ato.append(setores[chave])
            continue
        sufixo_setor = padrao_setor_final.search(parte)
        setor_final = sufixo_setor.group(1) if sufixo_setor else None
        if setor_final and setor_final.casefold() in setores:
            setores_ato.append(setores[setor_final.casefold()])
            parte = parte[:sufixo_setor.start()].strip(" -")
        if parte:
            partes_sem_setor.append(parte)
    partes = partes_sem_setor

    tipo = partes[0] if partes else ""
    partes_nome = partes[1:]
    candidato = " - ".join(partes_nome).strip()
    titulo_observacao = " - ".join(partes[1:]).strip() if len(partes) > 1 else titulo
    nome = ""
    secretaria = setores_ato[0] if setores_ato else ""
    secretaria_relotacao = ""
    observacao = ""

    if tipo.casefold().startswith("relota"):
        # Algumas relotações informam a origem e o destino no próprio texto
        # ("da SARH para SELT"), enquanto outras repetem as siglas no fim.
        transferencia = re.search(
            r"\bda\s+([A-Za-z]+)\s+para\s+([A-Za-z]+)\b",
            titulo,
            re.IGNORECASE,
        )
        if transferencia:
            origem, destino = (sigla.upper() for sigla in transferencia.groups())
            secretaria = setores.get(origem.casefold(), origem)
            secretaria_relotacao = setores.get(destino.casefold(), destino)
            nome = re.sub(
                r"\s*-?\s*da\s+[A-Za-z]+\s+para\s+[A-Za-z]+\s*$",
                "",
                " - ".join(partes_nome),
                flags=re.IGNORECASE,
            ).strip(" -")
        elif candidato:
            secretaria = setores_ato[0] if setores_ato else ""
            secretaria_relotacao = setores_ato[1] if len(setores_ato) > 1 else ""
            nome = candidato
        else:
            observacao = titulo
    elif tipo.casefold() == "tornar sem efeito":
        texto = " - ".join(partes[1:]).strip()
        match_nome = re.search(r"nomea[cç][aã]o\s+(.+?)\s+cargo\b", texto, re.IGNORECASE)
        if not match_nome:
            match_nome = re.search(
                r"nomea[cç][aã]o\s+(.+?)\s+fiscal\s+de\s+transporte\b",
                texto,
                re.IGNORECASE,
            )
        if match_nome:
            nome = match_nome.group(1).strip(" -")
        elif " - " in texto:
            nome = texto.rsplit(" - ", 1)[-1].strip()
        else:
            observacao = titulo_observacao or titulo
    elif tipo.casefold() == "retificação":
        texto = " - ".join(partes[1:]).strip()
        match_nome = re.search(r"nome\s+da\s+(.+)$", texto, re.IGNORECASE)
        if not match_nome:
            match_nome = re.search(
                r"\bport(?:aria)?\s*\d+(?:\s+\d{4})?\s*-?\s*(.+)$",
                texto,
                re.IGNORECASE,
            )
        nome_candidato = match_nome.group(1).strip(" -") if match_nome else ""
        if nome_candidato and not re.search(r"\b(asg|classifica[cç][aã]o)\b", nome_candidato, re.IGNORECASE):
            nome = nome_candidato
        else:
            observacao = titulo_observacao or titulo
    elif tipo.casefold() == "designação" and candidato:
        cargo_antes_nome = re.match(r"^Diretor\s+Dmtt\s*-\s*(.+)$", candidato, re.IGNORECASE)
        match_nome = re.match(r"(.+?)\s*\((.+)\)$", candidato)
        if cargo_antes_nome:
            nome = cargo_antes_nome.group(1).strip()
            observacao = "Diretor Dmtt"
        elif match_nome:
            nome = match_nome.group(1).strip()
            observacao = match_nome.group(2).strip()
        else:
            nome = candidato
    elif tipo.casefold() == "comissão":
        texto = titulo_observacao or titulo
        match_nome = re.search(r"desi(?:gnar|ganr)\s+(.+?)\s+empenho\b", texto, re.IGNORECASE)
        if not match_nome:
            match_nome = re.search(r"nomeia\s+substitutos\s+(.+)$", texto, re.IGNORECASE)
        if match_nome:
            nome = match_nome.group(1).strip(" -")
        else:
            observacao = texto
    elif tipo.casefold().startswith("licença para atividade política"):
        # Nesses títulos, o cargo fica entre o nome e a secretaria.
        # O nome é o primeiro bloco depois do tipo do ato.
        nome = partes[1] if len(partes) > 1 else ""
        observacao = " - ".join(partes[2:])
        if not nome:
            observacao = titulo_observacao or titulo
    elif tipo.casefold().startswith("aposentadoria"):
        # Os títulos seguem o padrão tipo do ato - nome - secretaria.
        if candidato:
            nome = candidato
            observacao = complemento
        else:
            observacao = titulo_observacao or titulo
    elif tipo.casefold() in {
        "nomeação", "nomeacao", "exoneração", "exoneracao", "relotação",
        "ferias prêmio", "férias prêmio", "licença saúde", "licenca saude",
        "licença adoção", "licenca adocao",
        "função gratificada", "funcao gratificada",
        "licença sem remuneração", "licenca sem remuneracao",
        "licença doença família", "licenca doenca familia",
        "abono de permanência", "abono de permanencia",
        "pensão", "pensao", "disponibilização", "disponibilizacao",
        "reenquadramento",
        "demissão", "demissao", "licença gestação", "licenca gestacao",
        "licença por acidente de trabalho", "licenca por acidente de trabalho",
        "apostilamento", "interrupção de licença sem remuneração",
        "interrupcao de licenca sem remuneracao", "licença remunerada",
        "licenca remunerada", "repreensão", "repreensao",
        "reintegração", "reintegracao", "readaptação", "readaptacao",
        "afastamento temporário", "afastamento temporario",
    } and candidato:
        nome = candidato
        observacao = complemento
    else:
        # Para atos sem pessoa indicada no título, preserva o texto do título.
        observacao = titulo_observacao or titulo

    # Títulos de nomeação coletiva e alguns cargos sem separador explícito
    # não indicam uma pessoa no campo Nome.
    if nome and re.match(r"^\d+\s+(?:professores?|dentistas)\b", nome, re.IGNORECASE):
        observacao = " - ".join(item for item in (observacao, nome) if item)
        nome = ""
    elif nome:
        cargo_embutido = re.search(
            r"(?:^|\s+)(Diretor\s+Dmtt|M[eé]dico-\s*Ginecologista)$",
            nome,
            re.IGNORECASE,
        )
        if cargo_embutido:
            observacao = " - ".join(
                item for item in (observacao, cargo_embutido.group(1)) if item
            )
            nome = nome[:cargo_embutido.start()].strip()

    # " - " separa campos no nome do arquivo e nunca deve permanecer no
    # campo Nome. Sem secretaria identificada, o texto dividido vai para
    # ObservaÃ§Ã£o; com secretaria, o primeiro bloco Ã© o nome e o restante
    # vira observaÃ§Ã£o.
    if tipo.casefold().startswith("retifica"):
        texto_retificacao = " - ".join(partes[1:]).strip()
        padroes_retificacao = (
            r"aposentadoria\s+a\s+(.+?)(?:\s*-\s*(?:lei|cargo|proventos)\b.*)?$",
            r"nome\s+da\s+(.+)$",
            r"admiss(?:ao|\u00e3o)\s+de\s+(.+)$",
            r"fun[c\u00e7][a\u00e3]o\s+de\s+(?:eng\s+resp\s+)?(.+)$",
            r"f[e\u00e9]rias\s+pr[e\u00ea]mio\s+(.+)$",
        )
        captura = next(
            (m for padrao in padroes_retificacao
             if (m := re.search(padrao, texto_retificacao, re.IGNORECASE))),
            None,
        )
        blocos = [p for p in partes[1:] if p.strip()]
        if captura:
            nome = captura.group(1).strip(" -")
            observacao = texto_retificacao[:captura.start()].strip(" -")
        elif blocos:
            nome = blocos[-1].strip(" -")
            observacao = " - ".join(blocos[:-1]).strip(" -")

    if tipo.casefold() == "tornar sem efeito":
        texto_efeito = " - ".join(partes[1:]).strip()
        captura = re.search(
            r"(?:concedeu\s+.+?\s+a|nomeou)\s+(.+)$",
            texto_efeito,
            re.IGNORECASE,
        )
        if captura:
            nome = captura.group(1).strip(" -")
            observacao = texto_efeito[:captura.start()].strip(" -")

    if " - " in nome:
        blocos_nome = [bloco.strip() for bloco in nome.split(" - ") if bloco.strip()]
        nome = blocos_nome[0] if blocos_nome else ""
        complemento_nome = " - ".join(blocos_nome[1:])
        if complemento_nome:
            observacao = " - ".join(
                item for item in (observacao, complemento_nome) if item
            )

    return numero, [f"{numero}/{ano}", tipo, nome, secretaria, secretaria_relotacao, observacao]


def listar_excel(pasta):
    if Workbook is None:
        print("Erro: o modo --listar-excel requer a biblioteca openpyxl.")
        print("Instale com: python -m pip install openpyxl")
        sys.exit(1)

    ano_pasta = re.search(r"\d{4}", pasta.name)
    anos_encontrados = {ano_pasta.group(0)} if ano_pasta else set()
    arquivos = [arquivo for arquivo in pasta.rglob("*") if arquivo.is_file()]
    if not anos_encontrados:
        anos_encontrados.update(
            match.group(1)
            for arquivo in arquivos
            for match in re.finditer(
                r"portaria\s*n[ºo°.]?\s*\d+\s*[-/]\s*(\d{4})",
                arquivo.stem,
                re.IGNORECASE,
            )
        )
    if len(anos_encontrados) != 1:
        print("Erro: não foi possível identificar um único ano nas portarias ou no nome da pasta.")
        sys.exit(1)
    ano = anos_encontrados.pop()

    por_numero = {}
    for arquivo in arquivos:
        registro = interpretar_portaria(arquivo, ano)
        if registro:
            numero, linha = registro
            por_numero.setdefault(numero, []).append(linha)

    if not por_numero:
        print(f"Erro: nenhuma portaria de {ano} encontrada em {pasta}.")
        sys.exit(1)

    workbook = Workbook()
    planilha = workbook.active
    planilha.title = f"Portarias {ano}"
    planilha.append([
        "PORTARIA", "TIPO", "NOME", "SECRETARIA",
        "SECRETARIA (SÓ PREENCHIDA EM RELOT.)", "OBSERVAÇÃO",
    ])
    for cell in planilha[1]:
        cell.font = Font(bold=True)

    for numero in range(1, max(por_numero) + 1):
        linhas = por_numero.get(numero)
        if linhas:
            for linha in linhas:
                planilha.append(linha)
        else:
            planilha.append([f"{numero}/{ano}", "", "", "", "", ""])

    preenchimento_verde = PatternFill(fill_type="solid", fgColor="D9EAD3")
    preenchimento_vermelho = PatternFill(fill_type="solid", fgColor="F4CCCC")
    preenchimento_amarelo = PatternFill(fill_type="solid", fgColor="FFF2CC")
    for numero, linhas in por_numero.items():
        if len(linhas) > 1:
            # As linhas são geradas em ordem numérica, após o cabeçalho.
            primeira_linha = numero + 1 + sum(
                max(0, len(por_numero.get(n, [])) - 1)
                for n in range(1, numero)
            )
            for indice in range(primeira_linha, primeira_linha + len(linhas)):
                for celula in planilha[indice]:
                    celula.fill = preenchimento_amarelo

    for linha in planilha.iter_rows(min_row=2):
        sem_conteudo = not any(celula.value for celula in linha[1:])
        sem_nome = not linha[2].value
        preenchimento = preenchimento_vermelho if sem_conteudo else preenchimento_verde if sem_nome else None
        if preenchimento:
            for celula in linha:
                if not celula.fill.fill_type:
                    celula.fill = preenchimento

    for coluna, largura in {"A": 16, "B": 24, "C": 34, "D": 20, "E": 42, "F": 70}.items():
        planilha.column_dimensions[coluna].width = largura
    planilha.freeze_panes = "A2"
    planilha.auto_filter.ref = planilha.dimensions

    arquivo_saida = pasta / "Portarias.xlsx"
    try:
        workbook.save(arquivo_saida)
    except PermissionError:
        arquivo_saida = pasta / "Portarias_corrigida.xlsx"
        workbook.save(arquivo_saida)
        print("Aviso: Portarias.xlsx estÃ¡ aberto ou sem permissÃ£o; foi salva uma cÃ³pia corrigida.")
    print(f"Concluído: planilha gerada para {ano}.")
    print(f"Arquivo gerado: {arquivo_saida}")

def identificar_setor(nome_arquivo):
    nome = nome_arquivo.upper()

    for setor in sorted(SETORES, key=len, reverse=True):
        if re.search(rf"(?:^|[ -]){re.escape(setor)}(?:\s+\(\d+\))?$", Path(nome).stem):
            return setor

    return None

def verificar_arquivos(pasta):
    corretos = 0
    incorretos = 0
    sem_setor = 0

    for pasta_setor in pasta.iterdir():
        if not pasta_setor.is_dir():
            continue

        setor_pasta = pasta_setor.name.upper()

        # Ignora pastas que não são setores
        if setor_pasta not in SETORES:
            continue

        for arquivo in pasta_setor.iterdir():
            if not arquivo.is_file():
                continue

            setor_arquivo = identificar_setor(arquivo.name)

            if setor_arquivo is None:
                print(f"[SEM SETOR] {pasta_setor.name} -> {arquivo.name}")
                sem_setor += 1

            elif setor_arquivo != setor_pasta:
                print(
                    f"[INCORRETO] {arquivo.name} "
                    f"| Pasta: {setor_pasta} "
                    f"| Identificado: {setor_arquivo}"
                )
                incorretos += 1

            else:
                corretos += 1

    print()
    print(f"Arquivos corretos: {corretos}")
    print(f"Arquivos incorretos: {incorretos}")
    print(f"Arquivos sem setor identificado: {sem_setor}")

def organizar_arquivos(pasta):
    arquivos = [
        arquivo
        for arquivo in pasta.iterdir()
        if arquivo.is_file()
    ]

    organizados = 0
    sem_setor = 0

    for arquivo in arquivos:
        setor = identificar_setor(arquivo.name)

        if setor is None:
            print(f"Setor não identificado: {arquivo.name}")
            sem_setor += 1
            continue

        pasta_setor = pasta / setor
        pasta_setor.mkdir(exist_ok=True)

        destino = pasta_setor / arquivo.name

        arquivo.rename(destino)

        print(f"{arquivo.name} -> {setor}")
        organizados += 1

    print()
    print(f"Concluído: {organizados} arquivos organizados.")

    if sem_setor:
        print(f"Arquivos sem setor identificado: {sem_setor}")    

def desagrupar_arquivos(pasta):
    """Move os arquivos das subpastas para a pasta informada."""
    arquivos = sorted(
        (arquivo for arquivo in pasta.rglob("*") if arquivo.is_file()),
        key=lambda arquivo: str(arquivo).casefold(),
    )
    movidos = 0

    for arquivo in arquivos:
        if arquivo.parent == pasta:
            continue

        destino = pasta / arquivo.name
        if destino.exists():
            base, extensao = arquivo.stem, arquivo.suffix
            indice = 1
            while destino.exists():
                destino = pasta / f"{base} ({indice}){extensao}"
                indice += 1

        arquivo.rename(destino)
        print(f"{arquivo.relative_to(pasta)} -> {destino.name}")
        movidos += 1

    # Remove diretórios que ficaram vazios, começando pelos mais internos.
    for subpasta in sorted(
        (item for item in pasta.rglob("*") if item.is_dir()),
        key=lambda item: len(item.parts),
        reverse=True,
    ):
        try:
            subpasta.rmdir()
        except OSError:
            pass

    print(f"Concluído: {movidos} arquivos movidos para {pasta}.")

def main():
    if len(sys.argv) != 3:
        print("Uso:")
        print("  python src/main.py <pasta> listar")
        print("  python src/main.py <pasta> --listar")
        print("  python src/main.py <pasta> --listar-excel")
        print("  python src/main.py <pasta> organizar")
        print("  python src/main.py <pasta> --desagrupar")
        print("  python src/main.py <pasta> verificar")
        sys.exit(1)

    pasta = Path(sys.argv[1])
    modo = sys.argv[2].lower()

    if not pasta.exists():
        print(f"Erro: a pasta não existe: {pasta}")
        sys.exit(1)

    if not pasta.is_dir():
        print(f"Erro: o caminho informado não é uma pasta: {pasta}")
        sys.exit(1)

    if modo in {"listar", "--listar"}:
        listar_arquivos(pasta)

    elif modo == "--listar-excel":
        listar_excel(pasta)

    elif modo == "organizar":
        organizar_arquivos(pasta)

    elif modo == "--desagrupar":
        desagrupar_arquivos(pasta)

    elif modo == "verificar":
        verificar_arquivos(pasta)

    else:
        print(f"Erro: modo inválido: {modo}")
        print("Use 'listar', 'organizar' ou 'verificar'.")
        sys.exit(1)


if __name__ == "__main__":
    main()
