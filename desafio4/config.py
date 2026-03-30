from pathlib import Path

# ── Pastas ────────────────────────────────────────────────────────────────────
# Pasta que será monitorada (arquivos soltos chegam aqui)
PASTA_MONITORADA = Path.home() / "Downloads"

# Pasta onde os arquivos serão organizados (pode ser a mesma)
PASTA_DESTINO = Path.home() / "Downloads" / "_Organizado"

# ── Regras por tipo ───────────────────────────────────────────────────────────
# Formato: "Nome da Pasta": [lista de extensões]
CATEGORIAS = {
    "Imagens":      ["jpg", "jpeg", "png", "gif", "bmp", "svg", "webp", "ico", "tiff", "raw"],
    "Documentos":   ["pdf", "doc", "docx", "odt", "txt", "rtf", "md"],
    "Planilhas":    ["xls", "xlsx", "csv", "ods"],
    "Apresentações":["ppt", "pptx", "odp"],
    "Vídeos":       ["mp4", "avi", "mov", "mkv", "wmv", "flv", "webm", "m4v"],
    "Áudios":       ["mp3", "wav", "flac", "aac", "ogg", "wma", "m4a"],
    "Códigos":      ["py", "js", "ts", "html", "css", "java", "cpp", "c", "cs",
                     "json", "xml", "yaml", "yml", "sql", "sh", "bat", "ps1"],
    "Comprimidos":  ["zip", "rar", "7z", "tar", "gz", "bz2", "xz"],
    "Executáveis":  ["exe", "msi", "dmg", "apk", "deb"],
    "Fontes":       ["ttf", "otf", "woff", "woff2"],
    "Torrents":     ["torrent"],
}
# Extensões sem categoria acima → vão para "Outros"

# ── Subpasta por data ─────────────────────────────────────────────────────────
# True  → organiza em  Categoria/2025-03/arquivo.ext
# False → organiza em  Categoria/arquivo.ext
ORGANIZAR_POR_MES = False

# ── Log ───────────────────────────────────────────────────────────────────────
ARQUIVO_LOG = Path(__file__).parent / "organizador.log"

# ── Arquivos a ignorar ────────────────────────────────────────────────────────
IGNORAR_PREFIXOS = [".", "~$", "_"]          # temp, ocultos, nossa pasta destino
IGNORAR_PASTAS   = [PASTA_DESTINO.name]       # não organizar o que já está organizado
