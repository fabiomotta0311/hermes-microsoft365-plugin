# Hermes core approval fix

Este documento descreve um **endurecimento recomendado** do host, não um pré-requisito das
escritas deste plugin. As escritas foram promovidas por decisão de produto: cada chamada recebe
uma decisão de aprovação do host antes do dispatch, o payload final é revalidado contra o
contrato da operação e a executabilidade é reavaliada no modo configurado.

O que o host ainda precisa garantir, e que o plugin sozinho não consegue: a aprovação precisa
continuar valendo depois que todo middleware terminar de modificar os argumentos. Caso
contrário, um hook pode aprovar um payload e o executor receber outro — e um payload final
*completo e válido* de outra operação será despachado como aquela operação.

O patch [`hermes-core-approval-final-args.patch`](hermes-core-approval-final-args.patch)
implementa essa garantia no Hermes core:

- revalida a decisão quando argumentos são modificados;
- não reaplica modifiers durante a revalidação;
- bloqueia se os argumentos finais não receberem uma aprovação válida;
- revalida novamente quando `tool execution middleware` altera o payload;
- registra teste adversarial para alteração pós-aprovação.

## Aplicação

O patch deve ser aplicado no checkout do Hermes Agent, não neste repositório:

```bash
git am docs/hermes-core-approval-final-args.patch
```

Depois, execute a suíte do Hermes e instale esse plugin no mesmo ambiente. O commit de
referência no checkout usado para produzir o patch é:

```text
97104da814a fix(approval): bind write approval to final tool arguments
```

## Limite atual

Aplicar o patch não é evidência de tenant. O que continua faltando, e não é suprido por nenhum
teste offline:

1. consentimento administrativo no tenant;
2. execução remota autorizada conforme o runbook
   [`tenant-smoke.md`](runbooks/tenant-smoke.md) — nenhuma escrita foi executada contra um
   tenant até hoje;
3. para `outlook.send` e `teams.send_messages`, que são irreversíveis, um smoke test autorizado
   antes de qualquer uso em produção.

Recomendação de rollout: habilite primeiro as capabilities reversíveis (`outlook.create_draft`,
`calendar.create_events`, uploads com `conflict_behavior: fail`) e só depois as de envio.
