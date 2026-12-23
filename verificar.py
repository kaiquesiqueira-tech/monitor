"""
Verifica uma vez se a pasta 'dados' mudou e, se mudou, publica.

Com --loop SEGUNDOS, fica rodando pelo tempo indicado e confere a pasta de 5 em 5
segundos. É assim que a tarefa agendada trabalha: o Windows a chama de minuto em
minuto e cada chamada cobre o minuto inteiro, então a troca de arquivo é percebida
em segundos. Se a execução morrer por qualquer motivo, a do minuto seguinte assume.

Com --sempre, gera e publica sem comparar nada.
Com --agora, é o publicar.bat: gera e publica uma vez, mostrando cada passo na tela,
e devolve código 0 só quando não resta nada a enviar (2: a base não pôde ser gerada).

Foi feito para o Agendador de Tarefas do Windows chamar de dois em dois minutos,
sem janela aberta e sem ninguém apertar nada. Quem prefere acompanhar na tela
continua podendo usar o sincronizar.bat, que faz a mesma coisa de forma visível.

Para ligar o agendamento: dois cliques em agendar.bat (uma vez só).
Para desligar: dois cliques em desagendar.bat.
O que aconteceu em cada passada fica registrado em publicacao.log.
"""

import hashlib
import json
import os
import re
import subprocess
import sys
import time
from datetime import datetime
from pathlib import Path

BASE = Path(__file__).parent
ENTRADA = BASE / "dados"
ESTADO = BASE / ".estado_publicacao.json"
PULSO = BASE / "pulso.json"
LOG = BASE / "publicacao.log"

TRAVA = BASE / ".git" / "monitor.trava"
JUNCAO = BASE / ".git" / "monitor.juncao"      # commit do GitHub que este programa está juntando

INICIOS = ["mata121", "mata110", "PROD_EM_PP", "SALDO", "SB1", "CENTRO", "CLASSE"]
PLANILHAS = (".xlsx", ".xlsm", ".xls")
ESPERA_COPIA = 3          # segundos para conferir se o arquivo parou de mudar
INTERVALO_MAXIMO = 2      # a tarefa já agendada pede 5; olhar a pasta não custa nada
TRAVA_VELHA = 600         # segundos até uma trava ser considerada esquecida
RAJADA = 120              # publicou há menos que isso: as próximas planilhas esperam juntar...
SOSSEGO = 15              # ...até a pasta ficar estes segundos sem planilha nova
NOVA_TENTATIVA = 600      # segundos até tentar de novo planilhas que não geraram base


def mostrar(texto):
    try:
        print(texto, flush=True)
    except (UnicodeEncodeError, OSError):
        pass


def log(msg):
    linha = f"[{datetime.now().strftime('%d/%m/%Y %H:%M:%S')}] {msg}"
    mostrar(linha)
    try:
        antigas = LOG.read_text(encoding="utf-8").splitlines() if LOG.exists() else []
        antigas.append(linha)
        LOG.write_text("\n".join(antigas[-300:]) + "\n", encoding="utf-8")
    except OSError:
        pass


def impressao_digital():
    if not ENTRADA.exists():
        return []
    marcas = []
    for arquivo in sorted(ENTRADA.iterdir()):
        if (arquivo.is_file()
                and arquivo.suffix.lower() in PLANILHAS
                and not arquivo.name.startswith("~$")
                and any(arquivo.name.lower().replace(" ", "_").startswith(i.lower()) for i in INICIOS)):
            info = arquivo.stat()
            marcas.append([arquivo.name, info.st_size, round(info.st_mtime)])
    return marcas


def rodar(comando, ambiente=None):
    return subprocess.run(comando, cwd=BASE, shell=True, capture_output=True, env=ambiente,
                          text=True, encoding="utf-8", errors="replace")


def motivo(saida):
    """O que o git ou o gerador disse, em uma linha, para o log explicar a falha."""
    linhas = [l.strip() for l in ((saida.stderr or "") + "\n" + (saida.stdout or "")).splitlines()]
    linhas = [l for l in linhas if l and not l.lower().startswith(("warning:", "hint:", "to "))]
    return " / ".join(linhas[:4])[:400] or "sem explicação"


GERADOS = ["dados.js", "historico.js"]
FEITOS_AQUI = GERADOS + ["pulso.json", "resumo_do_dia.txt"]
PULSO_MINUTOS = 60      # de quanto em quanto tempo o batimento vai para o GitHub


def bater_pulso(publicando):
    """Registra que a verificação automática rodou. O arquivo é gravado em toda
    passada, mas só sobe junto com uma publicação ou uma vez por hora — assim o
    monitor consegue mostrar que a automação está viva sem encher o repositório."""
    agora = datetime.now()
    PULSO.write_text(json.dumps({
        "verificado": agora.strftime("%Y-%m-%d %H:%M"),
        "intervalo": 5,
    }, ensure_ascii=False), encoding="utf-8")

    ultimo = estado().get("pulso_enviado")
    if publicando:
        guardar_estado(pulso_enviado=agora.isoformat(timespec="minutes"))
        return True
    if ultimo:
        try:
            if (agora - datetime.fromisoformat(ultimo)).total_seconds() < PULSO_MINUTOS * 60:
                return False
        except ValueError:
            pass

    rodar("git add pulso.json")
    if rodar("git diff --cached --quiet").returncode == 0:
        return False
    carimbo = agora.strftime("%d/%m/%Y %H:%M")
    if rodar('git commit -m "pulso ' + carimbo + '"').returncode != 0:
        return False
    if rodar("git push").returncode != 0:
        return False
    guardar_estado(pulso_enviado=agora.isoformat(timespec="minutes"))
    return True


def conteudo_util():
    """Impressão digital do que foi gerado, ignorando data e hora. Serve para saber
    se a base realmente mudou: sem isso, publicando de 5 em 5 minutos, o carimbo de
    hora sozinho geraria um commit a cada passada."""
    partes = []
    for nome in GERADOS:
        arq = BASE / nome
        if arq.exists():
            texto = arq.read_text(encoding="utf-8")
            texto = re.sub(r'"(hora|gerado)":"[^"]*",?', "", texto)
            partes.append(texto)
    return hashlib.sha1("".join(partes).encode("utf-8")).hexdigest()


# ---------------- uma publicação por vez, e recuperação de paradas no meio ----------------

def pegar_trava():
    """Agendador, publicar.bat e sincronizar.bat podem agir ao mesmo tempo. Devolve a
    senha da trava, ou None quando outra publicação está em andamento."""
    senha = f"{os.getpid()} {time.time()}"      # só quem criou a trava pode apagá-la
    for _ in range(2):
        try:
            arq = os.open(str(TRAVA), os.O_CREAT | os.O_EXCL | os.O_WRONLY)
            os.write(arq, senha.encode("ascii"))
            os.close(arq)
            return senha
        except FileExistsError:
            try:
                if time.time() - TRAVA.stat().st_mtime <= TRAVA_VELHA:
                    return None
                TRAVA.unlink()
            except OSError:
                return None
    return None


def soltar_trava(senha):
    try:
        if TRAVA.read_text(encoding="ascii") == senha:
            TRAVA.unlink()
    except OSError:
        pass


def lista_git(comando):
    saida = rodar(comando)
    return [n for n in (saida.stdout or "").split("\0") if n] if saida.returncode == 0 else []


def ramo_atual():
    return rodar("git rev-parse --abbrev-ref HEAD").stdout.strip() or "main"


def contar(faixa):
    """Quantos commits há na faixa; None quando não deu para saber."""
    saida = rodar(f"git rev-list --count {faixa}")
    try:
        return int(saida.stdout.strip()) if saida.returncode == 0 else None
    except ValueError:
        return None


def presos():
    """Commits daqui que ainda não chegaram ao GitHub."""
    return contar(f"origin/{ramo_atual()}..HEAD")


def existe_em(onde, nome):
    return rodar(f'git cat-file -e "{onde}:{nome}"').returncode == 0


def ficar_com_o_daqui(nome):
    if existe_em("HEAD", nome):
        return rodar(f'git checkout HEAD -- "{nome}"').returncode == 0
    return rodar(f'git rm -q -f --ignore-unmatch -- "{nome}"').returncode == 0


def mudados_dos_dois_lados(de_la):
    """Devolve (mudados nos dois lados, mudados lá), comparando com o ponto em comum."""
    comum = rodar(f"git merge-base HEAD {de_la}").stdout.strip()
    aqui = set(lista_git(f"git diff --name-only --no-renames -z {comum} HEAD"))
    la = set(lista_git(f"git diff --name-only --no-renames -z {comum} {de_la}"))
    return aqui & la, la


def desfazer_merge():
    """Volta de um merge interrompido sem apagar arquivo que alguém gravou depois dele.
    O reset é o misto de propósito: ele não mexe nos arquivos da pasta."""
    if not juncao_aberta():
        return
    for nome in lista_git("git diff --name-only --diff-filter=U -z"):
        if not ficar_com_o_daqui(nome):
            rodar(f'git rm -q --cached --ignore-unmatch -- "{nome}"')
    # arquivo que o git misturou e ninguém tocou depois: volta ao daqui, inteiro
    for nome in mudados_dos_dois_lados("MERGE_HEAD")[0]:
        if rodar(f'git diff --quiet -- "{nome}"').returncode == 0:
            ficar_com_o_daqui(nome)
    rodar("git reset -q")


def recuperar():
    """Deixa o repositório em condição de trabalhar. False: não dá para seguir agora."""
    preso = BASE / ".git" / "index.lock"
    if preso.exists():
        if time.time() - preso.stat().st_mtime <= TRAVA_VELHA:
            log("O git está ocupado por outro programa (index.lock). Tento de novo na próxima passada.")
            return False
        preso.unlink()
        log("Havia uma trava esquecida do git (index.lock). Retirei e segui.")
    if ramo_atual() == "HEAD":
        log("O repositório está fora de um ramo (HEAD solto). Nada foi feito.")
        return False
    if juncao_aberta():
        if not juncao_daqui() and time.time() - ultima_mexida() <= TRAVA_VELHA:
            log("Há uma junção manual em andamento nesta pasta (git merge ou git pull). Não mexi em nada.")
            return False
        log("Havia uma junção com o GitHub parada no meio. Desfazendo para começar de novo.")
        desfazer_merge()
    fechar_juncao()                      # marca sem junção é sobra de uma parada
    return True


def juncao_aberta():
    return (BASE / ".git" / "MERGE_HEAD").exists()


def juncao_daqui():
    """A junção aberta é a que este programa começou?"""
    try:
        aberta = (BASE / ".git" / "MERGE_HEAD").read_text(encoding="ascii").strip()
        return JUNCAO.read_text(encoding="ascii").strip() == aberta
    except (OSError, ValueError):
        return False


def ultima_mexida():
    """Quem resolve conflito à mão usa 'git add', que muda o índice."""
    return max(a.stat().st_mtime for a in (BASE / ".git" / "MERGE_HEAD", BASE / ".git" / "index")
               if a.exists())


def fechar_juncao():
    if JUNCAO.exists():
        JUNCAO.unlink()


# ---------------- junção com o que foi publicado por outro caminho ----------------

def idade_da_base(texto):
    """(serve, emissão mais nova, gerado, hora), para saber qual base é a mais nova. A data
    de geração sozinha engana: reimportar planilha velha dá carimbo novo a dados antigos.
    Emissão depois da geração é erro de digitação e não conta."""
    try:
        base = json.loads(texto[texto.index("=") + 1:].strip().rstrip(";"))
        gerado, hora = str(base.get("gerado") or ""), str(base.get("hora") or "")
        if not gerado or not (base["pc"] or base["sc"]):
            return False, "", "", ""
        emissoes = [linha[base[t + "_cols"].index("emissao")] for t in ("pc", "sc") for linha in base[t]]
        return True, max((e for e in emissoes if e and e <= gerado), default=""), gerado, hora
    except (ValueError, TypeError, KeyError, IndexError, AttributeError):
        return False, "", "", ""


def dias_do_historico(texto):
    """{data: retrato}. Texto ilegível vale como vazio."""
    try:
        lista = json.loads(texto[texto.index("=") + 1:].strip().rstrip(";"))
        return {r["data"]: r for r in lista if isinstance(r, dict) and r.get("data")}
    except (ValueError, TypeError, AttributeError):
        return {}


def unir_historico(preferido, outro, dia_do_outro=None):
    """Une por dia, sem perder nenhum. No mesmo dia vale, nesta ordem: o retrato marcado
    com "removido", o que tem a contagem por documento e, empatando, o preferido, menos
    no dia da base que veio do outro lado."""
    def peso(retrato):
        return (retrato.get("removido") is True, "ped_vencidos" in retrato)

    unido = dict(outro)
    for dia, retrato in preferido.items():
        rival = outro.get(dia)
        if rival is not None:
            if peso(rival) > peso(retrato) or (peso(rival) == peso(retrato) and dia == dia_do_outro):
                continue
        unido[dia] = retrato
    return unido


def mostrar_do_git(onde, nome):
    saida = rodar(f'git show "{onde}:{nome}"')
    return saida.stdout if saida.returncode == 0 else ""


def guardar_alteracoes(mensagem):
    """Commita o que houver na pasta. Devolve 1 se commitou, 0 se não havia nada,
    None se falhou (com o motivo no log)."""
    saida = rodar("git add -A")
    if saida.returncode != 0:
        log("Não consegui preparar os arquivos para envio: " + motivo(saida))
        return None
    saida = rodar("git diff --cached --quiet")
    if saida.returncode == 0:
        return 0
    if saida.returncode == 1:
        saida = rodar(f'git commit -m "{mensagem}"')
        if saida.returncode == 0:
            return 1
    log("O commit falhou: " + motivo(saida))
    return None


def sincronizar():
    """Traz o que foi publicado pelo app antes de gerar. Sem isso, o push é recusado
    com 'fetch first': o GitHub tem commits que esta máquina não conhece.
    As alterações daqui são guardadas antes: com elas soltas na pasta, o git se recusa a
    juntar. Arquivo mudado dos dois lados fica inteiro como está aqui, nunca misturado."""
    if rodar("git fetch origin").returncode != 0:
        return True                      # sem rede agora; o push adiante dirá o que houve
    ramo = ramo_atual()
    atras = contar(f"HEAD..origin/{ramo}")
    if not atras:
        return True
    log(f"O GitHub tem {atras} publicacao(oes) que esta maquina nao tinha. Juntando antes de gerar.")

    historico = BASE / "historico.js"
    pasta = ""
    if historico.exists():
        pasta = historico.read_text(encoding="utf-8", errors="replace")
    daqui = unir_historico(dias_do_historico(pasta),
                           dias_do_historico(mostrar_do_git("HEAD", "historico.js")))

    agora = datetime.now().strftime("%d/%m/%Y %H:%M")
    if guardar_alteracoes(f"guarda alteracoes locais {agora}") is None:
        return False

    JUNCAO.write_text(rodar(f"git rev-parse origin/{ramo}").stdout.strip(), encoding="ascii")
    junta = rodar(f"git merge --no-ff --no-commit -X ours -X no-renames origin/{ramo}")
    if not juncao_aberta():
        fechar_juncao()
        log("Não consegui juntar com o GitHub: " + motivo(junta))
        return False

    falha, avisos = resolver_juncao(f"origin/{ramo}", historico, daqui)
    if not falha:
        saida = rodar(f'git commit -m "junta com o GitHub {agora}"')
        if saida.returncode != 0:
            falha = motivo(saida)
    if falha:
        desfazer_merge()
    fechar_juncao()
    if falha:
        log("Não consegui juntar com o GitHub: " + falha)
        return False
    for aviso in avisos:                 # só depois do commit: antes disso nada foi trocado
        log(aviso)
    return True


def resolver_juncao(la, historico, daqui):
    """Decide arquivo por arquivo depois do merge. Devolve (motivo da falha, avisos)."""
    dois_lados, mudou_la = mudados_dos_dois_lados(la)
    pendentes = set(lista_git("git diff --name-only --diff-filter=U -z"))
    avisos = []

    base_daqui, base_la = (idade_da_base(mostrar_do_git(o, "dados.js")) for o in ("HEAD", la))
    if not base_la[0]:
        base_de_la = False
        if not base_daqui[0]:
            avisos.append("ATENCAO: o dados.js daqui e o do GitHub estao ilegiveis. Ficou o daqui.")
    elif not base_daqui[0]:
        base_de_la = True
    else:
        base_de_la = "dados.js" in mudou_la and base_la > base_daqui

    for nome in sorted(dois_lados | pendentes | {"dados.js"}):
        if nome == "dados.js" and base_de_la:
            certo = rodar(f'git checkout {la} -- "{nome}"').returncode == 0
        else:
            certo = ficar_com_o_daqui(nome)
        if not certo:
            return "não consegui escolher a versão de " + nome, []
        if nome not in FEITOS_AQUI and rodar(f'git diff --quiet HEAD {la} -- "{nome}"').returncode != 0:
            onde = rodar(f'git rev-list -1 {la} -- "{nome}"').stdout.strip()[:7]
            if existe_em(la, nome):
                avisos.append(f"ATENCAO: o {nome} que estava no GitHub foi substituido pelo desta pasta. "
                              f"A versao substituida esta no commit {onde} do GitHub.")
            else:
                avisos.append(f"ATENCAO: o {nome} foi apagado no GitHub (commit {onde}) e mantido, "
                              "porque foi mudado nesta pasta.")

    unido = unir_historico(daqui, dias_do_historico(mostrar_do_git(la, "historico.js")),
                           base_la[2] if base_de_la else None)
    if unido:
        dias = [unido[d] for d in sorted(unido)][-120:]      # mesmo limite do gerador
        historico.write_text("window.HISTORICO=" + json.dumps(dias, ensure_ascii=False,
                             separators=(",", ":")) + ";\n", encoding="utf-8")
        saida = rodar("git add -- historico.js")
        if saida.returncode != 0:
            return motivo(saida), []

    sobrou = lista_git("git diff --name-only --diff-filter=U -z")
    return ("ficaram sem resolver: " + ", ".join(sobrou) if sobrou else ""), avisos


# ---------------- gerar e enviar ----------------

AVISOS_DO_GERADOR = ("nao consegui abrir", "nao tem as colunas", "sem coluna de saldo",
                     "sem as colunas", "nao tem nenhuma linha", "ficaram de fora")


geracao_falhou = False


def gerar(na_tela=False):
    global geracao_falhou
    ambiente = dict(os.environ, PYTHONIOENCODING="utf-8")
    saida = rodar(f'"{sys.executable}" gerar_dados.py', ambiente)
    if na_tela:
        mostrar((saida.stdout or "").rstrip())
    for linha in (saida.stdout or "").splitlines():
        if any(aviso in linha for aviso in AVISOS_DO_GERADOR):
            log("AVISO: " + linha.strip())
    if saida.returncode != 0:
        if saida.returncode == 3:            # planilha ruim ou faltando: o gerador diz qual
            ultima = (saida.stdout or "").strip().splitlines()
            log(ultima[-1] if ultima else "Planilha com defeito. Continua valendo a base anterior.")
        else:
            ultima = (saida.stderr or saida.stdout or "").strip().splitlines()
            log("Falhou ao gerar a base. " + (ultima[-1] if ultima else ""))
        geracao_falhou = True
        return False
    return True


def em_rajada(marcas):
    """Quem exporta tudo salva uma planilha atrás da outra. A primeira sai na hora; as
    seguintes saem juntas, porque o site do GitHub aceita poucas publicações por hora."""
    agora = time.time()
    return (0 <= agora - (estado().get("publicado_em") or 0) < RAJADA
            and 0 <= agora - max(m[2] for m in marcas) < SOSSEGO)


def segurando(marcas):
    """Estas mesmas planilhas acabaram de não servir: não adianta refazer a cada minuto."""
    guardado = estado()
    return (guardado.get("segura") == marcas
            and 0 <= time.time() - (guardado.get("segura_desde") or 0) < NOVA_TENTATIVA)


def enviar():
    """Só devolve True quando o GitHub ficou com tudo o que há aqui."""
    recado = "Publicado. Os aparelhos com o monitor aberto trocam de base em poucos minutos."
    envio = rodar("git push")
    if envio.returncode != 0 or presos() != 0:
        log("O envio não passou: " + motivo(envio) + ". Juntando e tentando de novo.")
        if not sincronizar():
            return False
        envio = rodar("git push")
        if envio.returncode != 0 or presos() != 0:
            log("O envio falhou. Tento de novo na próxima passada.")
            return False
        recado = "Publicado na segunda tentativa."
    guardar_estado(conteudo=conteudo_util(), commitado=None, publicado_em=time.time())
    log(recado)
    return True


def publicar(marcas, sempre=False, na_tela=False):
    """True só quando não resta nada a enviar."""
    if not sempre and not na_tela and estado().get("commitado") == marcas:
        return enviar()                  # já gerado e commitado; faltou só chegar ao GitHub

    if not sincronizar():
        return False
    if not gerar(na_tela):
        guardar_estado(segura=marcas, segura_desde=time.time())
        return False

    marca = conteudo_util()
    if sempre and marca == estado().get("conteudo"):
        rodar("git checkout -- " + " ".join(GERADOS))     # desfaz só a troca de horário
        if presos() != 0:
            return enviar()
        bater_pulso(publicando=False)
        return True

    bater_pulso(publicando=True)

    agora = datetime.now().strftime("%d/%m/%Y %H:%M")
    commitou = guardar_alteracoes(f"atualiza base {agora}")
    if commitou is None:
        return False
    if not commitou and presos() == 0:
        if not sempre:
            log("Arquivos novos, mas a base gerada é igual à publicada. Nada a enviar.")
        guardar_estado(conteudo=marca)
        return True
    guardar_estado(commitado=marcas)
    return enviar()


def com_trava(tarefa):
    """Roda a tarefa sozinha no repositório, depois de recuperar o que tiver parado no meio."""
    senha = pegar_trava()
    if senha is None:
        log("Outra publicação está em andamento agora. Nada foi feito; ela termina em poucos minutos.")
        return False
    try:
        return recuperar() and tarefa()
    finally:
        soltar_trava(senha)


def publicar_agora():
    """Publicação pedida por uma pessoa: publicar.bat e sincronizar.bat."""
    marcas = impressao_digital()

    def tarefa():
        if not publicar(marcas, na_tela=True):
            return False
        guardar_estado(marcas=marcas)
        return True
    return com_trava(tarefa)


def estado():
    if ESTADO.exists():
        try:
            guardado = json.loads(ESTADO.read_text(encoding="utf-8"))
            return guardado if isinstance(guardado, dict) else {"marcas": guardado}
        except (json.JSONDecodeError, OSError):
            pass
    return {}


def guardar_estado(**campos):
    atual = estado()
    atual.update(campos)
    try:
        ESTADO.write_text(json.dumps(atual), encoding="utf-8")
    except OSError:
        pass


def opcao(nome, padrao):
    """Lê --nome VALOR da linha de comando."""
    if nome in sys.argv:
        i = sys.argv.index(nome)
        if i + 1 < len(sys.argv):
            try:
                return int(sys.argv[i + 1])
            except ValueError:
                pass
    return padrao


def main():
    """Código de saída: 1 quando algo não deu certo; em --agora, 2 se foi na geração."""
    global geracao_falhou
    try:
        if "--agora" in sys.argv:
            return 0 if publicar_agora() else (2 if geracao_falhou else 1)
        if "--loop" not in sys.argv:
            return 0 if uma_passada() else 1

        duracao = opcao("--loop", 55)
        intervalo = min(opcao("--intervalo", 5), INTERVALO_MAXIMO)
        fim = time.time() + duracao
        primeira = True
        while True:
            geracao_falhou = False
            if not uma_passada(primeira) and not geracao_falhou:
                return 1                       # tenta de novo na chamada do minuto seguinte
            primeira = False
            if time.time() + intervalo >= fim:
                return 0
            time.sleep(intervalo)
    except Exception as erro:                  # sem janela, ninguém veria o erro
        log(f"Erro inesperado: {type(erro).__name__}: {erro}")
        return 1


def uma_passada(primeira=True):
    """False quando algo falhou e a chamada deve terminar."""
    sempre = "--sempre" in sys.argv

    atual = impressao_digital()
    if not atual:
        return True

    anterior = estado().get("marcas")
    if not sempre:
        if anterior is None:                    # primeira vez: só registra o que existe hoje
            guardar_estado(marcas=atual)
            log("Primeira verificação. Base atual registrada; a próxima troca de arquivo publica.")
            return True

        if atual == anterior:
            if primeira and presos():           # nada novo, mas um envio antigo não chegou
                return com_trava(enviar)
            return True                         # nada mudou, sai em silêncio

        if segurando(atual) or em_rajada(atual):
            return True                         # espera planilha nova ou a próxima tentativa

        log("Arquivo novo na pasta dados. Conferindo se a cópia terminou...")
        time.sleep(ESPERA_COPIA)
        if impressao_digital() != atual:
            log("Ainda estava copiando. Deixo para a próxima passada.")
            return True

    def tarefa():
        if not sempre and estado().get("marcas") == atual:
            return True                         # outra publicação cuidou disso na espera
        if not publicar(atual, sempre=sempre):
            return False
        guardar_estado(marcas=atual)
        return True
    return com_trava(tarefa)


if __name__ == "__main__":
    sys.exit(main())
