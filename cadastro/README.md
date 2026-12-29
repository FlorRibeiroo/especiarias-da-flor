# Cadastro e área das assinantes

O site é estático e público, então os cadastros ficam numa **planilha privada do Google**, na conta de quem administra o clube. Nada de assinante entra neste repositório.

## Ligar (uma vez só, uns 5 minutos, no computador)

1. Entre no Google com a conta do clube e abra <https://script.new>.
2. Apague o que aparecer, cole todo o conteúdo de [`Codigo.gs`](Codigo.gs) e salve.
3. No alto, escolha a função **instalar** e toque em **Executar**. O Google pede autorização: ela é sua, para o seu próprio código. A planilha "PRIVADO - Assinantes do clube" aparece no seu Drive.
4. Toque em **Implantar > Nova implantação > App da Web**. Em "Executar como", escolha **Eu**. Em "Quem pode acessar", escolha **Qualquer pessoa**.
5. Copie o endereço que termina em `/exec` e coloque em `CADASTRO_URL`, no `index.html`.

## Área da administradora

Depois de rodar **instalar**, faça uma **segunda** implantação: *Implantar > Nova implantação > App da Web*, "Executar como" **Eu** e "Quem pode acessar" **Somente eu**. O endereço dela abre a página de confirmar pagamentos, e só com o seu login do Google. Os comprovantes ficam numa pasta privada do seu Drive.

## No dia a dia

- **Quem assina pela loja** abre o cadastro ao tocar em "Assinar" e depois finaliza pela sacola.
- **Assinou por fora do site?** Mande o link direto do formulário: <https://florribeiroo.github.io/especiarias-da-flor/#cadastro>
- **Cadastro novo** chega na aba *Assinantes* como "Aguardando pagamento". A pessoa recebe na hora um e-mail de confirmação, e você recebe um aviso.
- **Pagou?** Na área da administradora, cole a mensagem do pedido, confira, anexe o comprovante e confirme. O código sai por e-mail, e o pagamento fica na aba *Pagamentos*.
- **Prefere a planilha?** Mude o Status para **Ativa**. O código de acesso vai sozinho por e-mail e a validade é preenchida (2 meses ou 1 ano).
- **Renovou?** Mude a data em "Válida até".
- **Saiu?** Mude para **Encerrada**. Se ela pedir para apagar os dados, apague a linha.
- **Mural:** o que estiver com "Mostrar = Sim" na aba *Mural* aparece na área das assinantes.

Não compartilhe a planilha por link. Se mudar o código, use *Implantar > Gerenciar implantações > Editar > Nova versão*, para o endereço continuar o mesmo.
