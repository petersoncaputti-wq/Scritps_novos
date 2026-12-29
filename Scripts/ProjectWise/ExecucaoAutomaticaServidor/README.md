# Rotinas automáticas do ProjectWise

## Autenticação

As rotinas automáticas não armazenam mais senha no código. Antes de executá-las,
configure `ECORODOVIAS_PW_PASSWORD` no contexto da conta de serviço usada pelo
Agendador de Tarefas.

Na configuração definitiva, restrinja a leitura da variável à conta de serviço
e não registre seu valor em scripts, argumentos, logs ou histórico. Como a senha
anterior estava versionada, ela deve ser trocada no ProjectWise.

Na Central, a rotina 08 usa o login gráfico de cada etapa. A rotina 09
chama o V3 sem argumentos. Se a senha estiver ausente no processo, o V3 abre
o login gráfico. Ambas ignoram as preferências de login da Central.
