# Express Consumo OC APK — By Maicon

Aplicativo Android premium para **Cálculo de Consumo Semanal** e **Conferência de Ordem de Compra** da Express Colorado.

## Funções

- Abrir PDF do analítico pelo seletor nativo do Android, sem digitar caminho.
- Informar período da semana, exemplo: `11/06/2026 a 17/06/2026`.
- Escolher turno: A Almoço, B Janta, C Ceia ou Todos.
- Gerar relatório de consumo semanal em PDF e Excel.
- Abrir PDF da Ordem de Compra pelo seletor nativo.
- Conferir consumo necessário x OC.
- Gerar:
  - PDF de itens faltantes.
  - PDF de sobras/excedentes.
  - Excel de conferência.
- Escolher pasta de destino no Android via seletor de pasta.
- Rodapé dos relatórios: `dd/mm/aaaa - By Maicon`.

## Arquivos principais

```text
main.py                 Interface Android Kivy
analitico_consumo.py    Extração e relatório do analítico semanal
conferencia_oc.py       Conferência consumo x ordem de compra
buildozer.spec          Configuração do APK
.github/workflows/build-apk.yml  GitHub Actions para gerar APK
assets/icon.png         Ícone do aplicativo
assets/banner.webp      Banner visual do aplicativo
```

## Como subir pelo Termux

Coloque o ZIP na pasta Download do celular, depois rode:

```bash
cd /storage/emulated/0/Download
unzip express_consumo_oc_apk_by_maicon.zip -d .
cd express_consumo_oc_apk_by_maicon

pkg update -y && pkg upgrade -y
pkg install git gh unzip python -y

git config --global --add safe.directory /storage/emulated/0/Download/express_consumo_oc_apk_by_maicon
git config --global user.name "Maicon Rodrigo Pimentel"
git config --global user.email "digomaicon2023@gmail.com"

gh auth login

git init
git branch -M main
git add .
git commit -m "App Express Consumo OC APK By Maicon"

REPO="express-consumo-oc-apk-by-maicon"
gh repo create "$REPO" --public --source=. --remote=origin --push
```

## Como gerar o APK no GitHub

1. Abra o repositório no GitHub.
2. Vá em **Actions**.
3. Clique em **Build APK - Express Consumo OC**.
4. Clique em **Run workflow**.
5. Aguarde terminar.
6. Baixe o artifact chamado **Express-Consumo-OC-APK**.
7. Dentro dele estará o APK debug.

## Observações técnicas importantes

- O app usa SAF no Android para abrir PDFs e escolher pasta de destino.
- Se nenhuma pasta for escolhida, salva na pasta interna do aplicativo.
- A conferência usa preferencialmente o Excel de consumo gerado internamente, pois preserva nomes e códigos completos.
- Quando produto/código não bate com segurança, o sistema não inventa equivalência; ele envia para faltantes/sobras para revisão operacional.

## Teste local opcional

No computador:

```bash
python -m pip install -r requirements.txt
python main.py
```

No celular, o uso final é pelo APK gerado no GitHub Actions.
