"""
Bot de Organização de Arquivos
Uso:
  python organizer.py           → organiza arquivos existentes + fica monitorando
  python organizer.py --limpar  → apenas organiza o que já existe e encerra
"""

import argparse
import logging
import shutil
import sys
import time
from datetime import datetime
from pathlib import Path

from watchdog.events import FileSystemEventHandler
from watchdog.observers import Observer

from config import (
    ARQUIVO_LOG,
    CATEGORIAS,
    IGNORAR_PASTAS,
    IGNORAR_PREFIXOS,
    ORGANIZAR_POR_MES,
    PASTA_DESTINO,
    PASTA_MONITORADA,
)

# ── LOGGING ───────────────────────────────────────────────────────────────────

_stream_handler = logging.StreamHandler(sys.stdout)
_stream_handler.stream = open(sys.stdout.fileno(), mode='w', encoding='utf-8', errors='replace', closefd=False)

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s  %(levelname)-8s  %(message)s",
    datefmt="%Y-%m-%d %H:%M:%S",
    handlers=[
        logging.FileHandler(ARQUIVO_LOG, encoding="utf-8"),
        _stream_handler,
    ],
)
log = logging.getLogger("organizador")


# ── LÓGICA DE ORGANIZAÇÃO ─────────────────────────────────────────────────────

def categoria_do_arquivo(path: Path) -> str:
    ext = path.suffix.lstrip(".").lower()
    for categoria, extensoes in CATEGORIAS.items():
        if ext in extensoes:
            return categoria
    return "Outros"


def destino_do_arquivo(path: Path) -> Path:
    categoria = categoria_do_arquivo(path)
    if ORGANIZAR_POR_MES:
        mes = datetime.fromtimestamp(path.stat().st_mtime).strftime("%Y-%m")
        return PASTA_DESTINO / categoria / mes / path.name
    return PASTA_DESTINO / categoria / path.name


def deve_ignorar(path: Path) -> bool:
    if not path.is_file():
        return True
    for parte in path.parts:
        if parte in IGNORAR_PASTAS:
            return True
    for prefixo in IGNORAR_PREFIXOS:
        if path.name.startswith(prefixo):
            return True
    return False


def mover_arquivo(path: Path) -> bool:
    """Move o arquivo para a pasta destino correta. Retorna True se moveu."""
    if deve_ignorar(path):
        return False

    destino = destino_do_arquivo(path)

    # Evita sobrescrever: adiciona sufixo numérico se necessário
    if destino.exists():
        stem, suffix = destino.stem, destino.suffix
        contador = 1
        while destino.exists():
            destino = destino.parent / f"{stem}_{contador}{suffix}"
            contador += 1

    destino.parent.mkdir(parents=True, exist_ok=True)
    shutil.move(str(path), str(destino))
    log.info(f"MOVIDO  {path.name}  ->  {destino.relative_to(PASTA_DESTINO.parent)}")
    return True


# ── ORGANIZAÇÃO INICIAL ───────────────────────────────────────────────────────

def organizar_existentes() -> dict:
    """Organiza todos os arquivos soltos na pasta monitorada."""
    contadores = {}
    arquivos = [f for f in PASTA_MONITORADA.iterdir() if f.is_file()]

    if not arquivos:
        log.info("Nenhum arquivo solto encontrado na pasta monitorada.")
        return contadores

    log.info(f"Organizando {len(arquivos)} arquivo(s) existente(s)...")
    for arquivo in arquivos:
        if mover_arquivo(arquivo):
            cat = categoria_do_arquivo(arquivo)
            contadores[cat] = contadores.get(cat, 0) + 1

    return contadores


# ── WATCHDOG ──────────────────────────────────────────────────────────────────

class ManipuladorDeArquivos(FileSystemEventHandler):
    def on_created(self, event):
        if event.is_directory:
            return
        path = Path(event.src_path)
        # Pequena pausa para garantir que o arquivo terminou de ser escrito
        time.sleep(1)
        if path.exists():
            mover_arquivo(path)

    def on_moved(self, event):
        if event.is_directory:
            return
        mover_arquivo(Path(event.dest_path))


# ── MAIN ──────────────────────────────────────────────────────────────────────

def main():
    parser = argparse.ArgumentParser(description="Bot de Organização de Arquivos")
    parser.add_argument("--limpar", action="store_true",
                        help="Organiza arquivos existentes e encerra (sem monitoramento)")
    args = parser.parse_args()

    PASTA_DESTINO.mkdir(parents=True, exist_ok=True)

    log.info("=" * 60)
    log.info("  Bot de Organização de Arquivos iniciado")
    log.info(f"  Monitorando : {PASTA_MONITORADA}")
    log.info(f"  Destino     : {PASTA_DESTINO}")
    log.info("=" * 60)

    contadores = organizar_existentes()
    if contadores:
        log.info("── Resumo da organização inicial ──────────────────────────")
        for cat, qtd in sorted(contadores.items(), key=lambda x: -x[1]):
            log.info(f"   {cat:<20} {qtd} arquivo(s)")
        log.info(f"   Total: {sum(contadores.values())} arquivo(s) movido(s)")
        log.info("───────────────────────────────────────────────────────────")

    if args.limpar:
        log.info("Modo --limpar: encerrando.")
        return

    # Monitoramento contínuo
    observer = Observer()
    observer.schedule(ManipuladorDeArquivos(), str(PASTA_MONITORADA), recursive=False)
    observer.start()
    log.info("Monitoramento ativo. Pressione Ctrl+C para encerrar.")

    try:
        while True:
            time.sleep(2)
    except KeyboardInterrupt:
        observer.stop()
        log.info("Bot encerrado pelo usuário.")

    observer.join()


if __name__ == "__main__":
    main()
