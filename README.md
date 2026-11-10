# BackupPC

Ferramenta de **backup e restauração** para Windows, com interface gráfica, feita por Danilo Américo.

Faz backup das principais pastas do usuário, do perfil completo dos navegadores (favoritos, extensões, histórico e senhas) e dos arquivos `.PST` do Outlook — e restaura tudo de volta ao lugar de origem.

## Como usar (comando curto)

Abra o **PowerShell** e rode:

```powershell
irm "https://raw.githubusercontent.com/theamerico-hub/BackupPC/main/Backup-Automatico.ps1" | iex
```

Ou baixe o arquivo e execute:

```powershell
powershell -ExecutionPolicy Bypass -File .\Backup-Automatico.ps1
```

## O que faz

- **Backup**
  - Pastas do usuário: Desktop, Documentos, Downloads, Imagens, Vídeos, Músicas, Favoritos
  - Navegadores (Chrome, Edge, Brave, Firefox): favoritos, extensões, histórico e **senhas** (os arquivos cifrados são copiados como estão — nada é descriptografado). Pastas de cache são ignoradas.
  - Outlook: arquivos `.PST` (se o Outlook estiver instalado)
  - Barra de progresso e **verificação de tamanho** (origem × destino)
  - Arquivos "somente na nuvem" do OneDrive não são baixados à força — o app apenas avisa que continuam salvos no OneDrive
  - Gera um `manifest.json` com o caminho de origem de cada item
- **Restaurar**
  - Lê o `manifest.json` do backup escolhido e devolve cada coisa ao local original

## Avisos importantes

- **Feche os navegadores e o Outlook** antes de fazer backup ou restaurar (arquivos ficam travados com o programa aberto).
- As **senhas** só voltam a funcionar se a restauração for feita no **mesmo usuário do Windows / mesma máquina** — isso é uma proteção do Windows (DPAPI), não limitação do script. Para migrar senhas entre PCs, use a exportação nativa do navegador ou um gerenciador (Bitwarden, KeePass).

## Requisitos

- Windows 10/11
- Windows PowerShell 5.1 ou superior
