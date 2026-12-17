# Gerador de Certificados — Uso interno da ANM

## GitFlow simplificado

- Mantenha `main` como única branch permanente.
- Crie uma branch a partir de `main` para cada implementação.
- Siga o padrão Conventional Branch (`tipo/descricao-em-hifens`), como `feature/exportar-relatorio` ou `bugfix/restaurar-horarios`.
- Use exclusivamente o GitHub CLI (`gh`) para operações remotas, inclusive consultas.
- Abra o PR pronto para revisão com `gh pr create --base main`.
- Envie o link do PR ao usuário e aguarde aprovação explícita antes do merge.

## Conventional Commits

- Use `tipo(escopo): descrição` ou `tipo: descrição` quando não houver escopo.
- Indique mudanças incompatíveis com `!` ou com o rodapé `BREAKING CHANGE:`.

## LGPD e segurança da informação

- Cumpra a LGPD, a LAI e as normas de segurança da informação da ANM.
- Mantenha dados pessoais e operacionais no ambiente local autorizado durante o desenvolvimento e os testes.
- Não envie dados reais a serviços de IA, GitHub, nuvem ou ferramentas externas.
- Não exponha dados pessoais ou credenciais em código, logs, capturas de tela ou anexos.
- Use apenas dados sintéticos nos testes, em pasta local isolada e sem sincronização.
- Simule o Outlook nos testes. Não envie e-mails nem crie rascunhos em contas reais.
