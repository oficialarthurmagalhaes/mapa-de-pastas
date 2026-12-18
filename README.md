# Mapa de Pastas

Ferramenta para Windows que varre uma pasta e mostra a estrutura como um mapa em raízes no navegador. Exporta o resultado em texto, imagem PNG, imagem SVG ou planilha CSV.

Não precisa instalar nada: usa só o Windows PowerShell, que já vem no Windows. Não acessa a internet e só lê a pasta escolhida, sem alterar nada nela.

## Como usar

1. Baixe o arquivo `Mapa de Pastas.vbs`.
2. Dê dois cliques nele, ou arraste uma pasta para cima do arquivo.
3. Escolha a pasta (local ou de rede, como `\\servidor\pasta`), marque **Somente pastas** ou **Pastas + arquivos** e clique em **Varrer**.

O mapa abre no navegador e fica salvo em `Documentos\Mapa de Pastas`.

Se o `.vbs` for bloqueado por antivírus ou por política da empresa, use o `Mapa de Pastas.bat`. Ele faz a mesma coisa, mas mostra uma janela do cmd por um instante.

Na primeira vez, o Windows pode avisar que o arquivo veio da internet. Para liberar, clique com o botão direito no arquivo, abra **Propriedades**, marque **Desbloquear** e confirme.

## Opções da varredura

- **Somente pastas** ou **Pastas + arquivos**.
- Quantos níveis descer.
- Incluir ou não itens ocultos e de sistema.
- Pastas que não devem ser abertas, como `node_modules` e `.git`.
- Atalhos e junções não são seguidos, para evitar voltas infinitas.
- Pastas sem permissão ficam marcadas no mapa.

## O mapa

- Cada pasta principal tem uma cor, e a raiz fica mais grossa quanto mais itens há embaixo.
- Clique em uma pasta para abrir ou fechar, arraste para mover e use a roda do mouse para dar zoom.
- Há uma visualização em lista, busca por nome e o botão **Copiar caminho**.

## Exportar

| Formato | Para quê |
|---|---|
| Texto | Árvore recuada por nível, para colar em um chat com IA, e-mail ou documentação |
| PNG | Imagem comum. Pode ser copiada e colada direto |
| SVG | Imagem vetorial, nítida em qualquer tamanho. A melhor opção para árvores grandes |
| CSV | Uma linha por item, com caminho, nível, tamanho e contagens. Abre no Excel |

## Para desenvolver

O código fica em `src/`:

- `script.ps1`: a varredura e a janela.
- `modelo.html`: a página do mapa.

Depois de editar, gere os arquivos de distribuição com:

```
python build.py
```
