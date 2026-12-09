# Inventário pelo coletor

Abra a aba **Inventário** no painel ou acesse `/inventario` no mesmo endereço do frontend para uma tela dedicada ao coletor.

Para criar um inventário, preencha **Nome do operador do novo inventário** e clique em **Criar inventário**. O nome é obrigatório, fica salvo no banco e aparece no inventário, na consulta e na aba Resumo da planilha exportada. Inventários antigos mostram “Não informado”. Reinicie a API após esta atualização para adicionar automaticamente a coluna `operador_nome` ao banco e gere o novo build do frontend.

## Peso padrão

Ao criar o inventário, escolha o **Tipo do novo inventário**: **Peso variável** (padrão) ou **Peso padrão**. No peso padrão, caixas do mesmo produto têm o mesmo peso e, portanto, a mesma etiqueta: cada leitura é gravada direto, sem a pergunta de etiqueta repetida. Nesse modo, cada leitura conta uma caixa, então cuidado para não ler a mesma caixa duas vezes. O tipo não pode ser alterado depois de criado e aparece na seleção, na consulta e na aba Resumo da planilha. Inventários antigos são de peso variável. Reinicie a API após a atualização para adicionar a coluna `peso_padrao` ao banco.

## Reabrir inventário

Um inventário encerrado pode ser reaberto na aba **Inventário**: selecione-o e toque em **Reabrir inventário** (no lugar de **Encerrar inventário**). As caixas já registradas são mantidas. Os pallets antigos continuam encerrados; para registrar novas caixas, bipe o unitizador e o endereço para criar um novo pallet. Etiquetas já lidas antes do encerramento continuam valendo para a confirmação de etiqueta repetida. Ao reabrir, a data de encerramento é limpa e passa a ser a do novo encerramento.

## Apagar inventário

Na **Consulta de inventários**, abra o inventário e clique em **Apagar inventário**. Para confirmar, digite o número do inventário. O inventário é apagado junto com todos os pallets e caixas, sem possibilidade de recuperação; exporte a planilha antes se precisar guardar os dados. Aparelhos que estavam com esse inventário selecionado voltam para a seleção de inventário.

## Coletor ou celular

No topo da tela, escolha **Coletor (bipador)** ou **Celular (câmera)**. A escolha fica salva no aparelho e o fluxo é o mesmo nos dois modos: unitizador, endereço e caixas, gravados nas mesmas tabelas.

No modo celular, cada etapa tem um botão **Ler … com a câmera**, que lê QR Code, Data Matrix e códigos de barras (Code 128, EAN, ITF, Code 39). Depois de ler o unitizador, a câmera abre sozinha para o endereço e, em seguida, para as caixas. Na leitura de caixas a câmera fica aberta: cada etiqueta lida é gravada automaticamente e o aparelho vibra. A mesma etiqueta parada na frente da câmera não é gravada de novo; para contar outra caixa com o mesmo código, afaste a câmera e leia novamente. Toque em **Concluir** para fechar. Os campos de digitação continuam disponíveis para correções.

O navegador só libera a câmera em HTTPS. No celular, abra `https://IP-DO-SERVIDOR:5443/inventario` (porta `FRONTEND_HTTPS_PORT`). O certificado é autoassinado: na primeira vez, aceite o aviso do navegador (em “Avançado”, continuar para o site) e permita o uso da câmera. Se a tela for aberta em HTTP, o modo celular mostra um link para a versão HTTPS.

## Vários coletores

Cada aparelho acessa o mesmo endereço e informa seu nome no campo **Nome deste coletor**. O nome fica salvo no navegador e acompanha as novas caixas registradas. Registros antigos permanecem sem identificação de coletor.

Em cada tela, selecione explicitamente o inventário e o pallet. Para contar o mesmo inventário, os coletores selecionam o mesmo inventário e cada um cria ou seleciona seu pallet. Para contagens separadas, selecionam inventários diferentes. A seleção fica salva por aba do navegador e é restaurada ao recarregar; criar inventários ou pallets em outro aparelho não altera essa seleção.

O resumo dos pallets e as caixas são atualizados a cada três segundos, sem tirar o foco do campo de leitura. A coluna de coletores mostra quem já registrou caixas no pallet, não presença online. Os pallets não são reservados exclusivamente: os operadores devem escolher os pallets combinados para sua contagem. Cada leitura leva seu destino explícito e o banco coordena gravações e encerramentos simultâneos. Um inventário só pode ser encerrado depois de todos os seus pallets.

Teste de concorrência no PostgreSQL: defina `INVENTARIO_TEST_POSTGRES=1` e execute os testes abaixo. Eles usam schemas temporários isolados, sem gravar caixas nos inventários operacionais.

1. Clique em **Criar inventário**. Bipe o **Unitizador do novo pallet**, com Enter ou Tab: o número é salvo como texto, preservando zeros à esquerda, e cada leitura cria um novo pallet, inclusive se o unitizador se repetir.
2. Bipe o **Código de barras do endereço**. O sistema identifica e mostra o endereço abreviado; códigos desconhecidos bloqueiam a leitura de caixas até um endereço válido ser informado.
3. Toque no campo **Leitura da caixa** e bipe as etiquetas. Configure o coletor como teclado, com Enter ou Tab ao final da leitura.
4. Cada leitura é enviada ao banco com código, nome do produto, validade e peso. O campo permanece disponível para novas leituras enquanto a fila é salva. Confira a confirmação na tela.
5. Se os dados não forem identificados, use **Revisar leitura**, abra **Completar dados de uma etiqueta não identificada**, preencha os dados e clique em **Adicionar caixa**.
6. Use **Encerrar pallet** ao terminar. Toque em **Bipar novo unitizador** para iniciar outro pallet, ou encerre o inventário após encerrar todos os seus pallets. A criação de outro pallet não encerra o anterior automaticamente.

O cadastro contém os 400 endereços de `Export (25).xlsx`, armazenados em `backend/data/enderecos_inventario.json`, sem depender da pasta Downloads. O código é comparado como texto, removendo apenas espaços e terminadores nas extremidades. Unitizador, endereço abreviado e código do endereço ficam salvos no pallet e acompanham a exportação nas abas Pallets e Caixas. Um endereço confirmado não pode ser substituído nesse pallet.

Ao atualizar uma instalação existente, reinicie a API para adicionar as três colunas ao banco e publique o novo build do frontend. Pallets antigos permanecem consultáveis, com os campos ausentes indicados como não informados; para novas caixas, crie um pallet pelo fluxo de unitizador e endereço.

Na planilha exportada, a aba Caixas traz a coluna **Código do produto** antes do nome. O código é extraído da etiqueta gravada, inclusive em inventários antigos, e sai como número para ser cruzado com o `CODPROD`. Se a etiqueta não tiver um código identificável, a célula fica em branco.

Os seletores permitem consultar inventários anteriores e suas caixas por pallet. Os números de pallet são sequenciais entre inventários. Registros encerrados ficam disponíveis para consulta e não recebem novas caixas.

O nome do produto vem da planilha `produtos.xlsx`, na pasta principal do sistema (colunas `CODPROD` e `DESCRICAO`, localizadas pelo nome na primeira aba). Para atualizar os produtos, substitua o arquivo mantendo esse nome: a próxima leitura usa a nova versão, sem reiniciar. Se o novo arquivo não puder ser lido, a última versão válida carregada continua em uso até a API ser reiniciada e o erro aparece no log da API. O código da etiqueta precisa ser idêntico ao `CODPROD` (zeros à esquerda são ignorados); se não existir na planilha, a tela informa qual produto está faltando. Produtos fora de linha também são aceitos. A planilha não altera saldos: a importação de estoque continua responsável por eles.

A leitura usa o código cadastrado da caixa ou o formato de etiqueta já interpretado pelo sistema. As informações ausentes precisam ser preenchidas; nenhum nome, peso ou validade é inventado. Na etiqueta padrão (`02` + GTIN de 14 dígitos + `37` + peso + `15` + validade AAMMDD no final), o peso é lido pela posição: tudo entre o GTIN e os oito últimos caracteres. Assim, pesos que contêm `15` ou `37` (ex.: 22,15 kg ou 21,37 kg) são lidos corretamente. Códigos fora desse padrão continuam com a interpretação anterior.

O código da etiqueta contém apenas produto, peso e validade, então duas caixas iguais têm o mesmo código. Quando um código já está no inventário (em qualquer pallet), a leitura não é gravada de imediato: a tela mostra **Etiqueta repetida** com a caixa e o horário da leitura anterior, e o aparelho vibra três vezes. Confira fisicamente e toque em **É outra caixa** para registrar ou **Mesma caixa** para descartar. No modo câmera a pergunta aparece sobre a câmera; ler de novo a mesma etiqueta enquanto ela aguarda não gera outra pergunta. Em outro inventário o mesmo código é livre.

O inventário não depende do logcat/ADB e não dá baixa no estoque. As tabelas `inventarios`, `inventario_pallets` e `inventario_caixas` são criadas na inicialização da API. Após atualizar uma API já em execução, reinicie-a para disponibilizar as rotas e criar as tabelas.

É necessária conexão com a API. Leituras pendentes ficam apenas na memória da página até a confirmação do banco. Em caso de falha, confira a mensagem e revise a leitura; não feche a página com leituras pendentes ou não confirmadas.

Validação: ` .\.venv\Scripts\python.exe -m unittest backend.test_inventario backend.test_catalogo_produtos backend.test_conciliacao -v` (dependências em `requirements-dev.txt`). No frontend: `npx tsc --noEmit` e `npm run build`.
