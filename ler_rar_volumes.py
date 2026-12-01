"""Escreve na saída padrão o conteúdo de um RAR dividido em volumes (part01, part02, ...), usando a
biblioteca libarchive que já vem no Windows (C:\\Windows\\System32\\archiveint.dll). Não altera nada.
Uso: python ler_rar_volumes.py arquivo.part01.rar arquivo.part02.rar ... | python filtrar_base_trf1.py saida.xml"""
import ctypes, sys

L = ctypes.CDLL(r"C:\Windows\System32\archiveint.dll")
L.archive_read_new.restype = ctypes.c_void_p
L.archive_read_support_format_rar5.argtypes = [ctypes.c_void_p]
L.archive_read_open_filenames.argtypes = [ctypes.c_void_p, ctypes.POINTER(ctypes.c_char_p), ctypes.c_size_t]
L.archive_read_next_header.argtypes = [ctypes.c_void_p, ctypes.POINTER(ctypes.c_void_p)]
L.archive_read_data.argtypes = [ctypes.c_void_p, ctypes.c_void_p, ctypes.c_size_t]
L.archive_read_data.restype = ctypes.c_ssize_t
L.archive_error_string.argtypes = [ctypes.c_void_p]
L.archive_error_string.restype = ctypes.c_char_p
L.archive_entry_pathname.argtypes = [ctypes.c_void_p]
L.archive_entry_pathname.restype = ctypes.c_char_p

a = L.archive_read_new()
L.archive_read_support_format_rar5(a)
nomes = (ctypes.c_char_p * (len(sys.argv)))(*[s.encode("mbcs") for s in sys.argv[1:]], None)
if L.archive_read_open_filenames(a, nomes, 1 << 20) != 0:
    sys.exit("erro ao abrir: " + (L.archive_error_string(a) or b"").decode(errors="replace"))
ent = ctypes.c_void_p()
out = sys.stdout.buffer
buf = ctypes.create_string_buffer(1 << 22)
total = 0
while L.archive_read_next_header(a, ctypes.byref(ent)) == 0:
    sys.stderr.write("arquivo: %s\n" % L.archive_entry_pathname(ent).decode(errors="replace"))
    while True:
        n = L.archive_read_data(a, buf, len(buf))
        if n < 0:
            sys.exit("erro na leitura: " + (L.archive_error_string(a) or b"").decode(errors="replace"))
        if n == 0:
            break
        out.write(buf.raw[:n])
        total += n
sys.stderr.write("bytes lidos: %d\n" % total)
