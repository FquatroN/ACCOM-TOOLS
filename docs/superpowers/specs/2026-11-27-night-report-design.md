# Night Report design

## Purpose

Provide staff with a daily report of completed night tasks and observations. Add Night Report to the main menu between Groups and Reviews, and add its configuration to Settings and Admin Users feature permissions.

## Workflow

- As with Bakery orders, staff press New Report. A new draft defaults to the current date in Europe/Lisbon, which can be edited.
- Only one draft may be open at a time; an unfinished draft remains available after midnight.
- Only one report is allowed per report date. A submitted report may be reopened, edited and resubmitted.
- The menu displays a red dot whenever no submitted report exists for the current Lisbon date. Changing a report date changes which day is considered submitted. Reopening today's report restores the dot until it is resubmitted.
- Show items grouped by Type (Task, Check, Other), with a completed checkbox and observations field per item. All checkboxes must be checked before submission. Observations are required where configured.
- History lists submitted reports; selecting one opens a detail popup. The report preserves its item labels, types, observation requirements, answers and submission information as a snapshot, so configuration changes do not alter history.

## Configuration and initial items

Settings manages the items (type, task text and whether observations are required), their display order within each type, and recipient email addresses. Users can reorder items in Settings; new reports show them in that saved order, grouped under Task, Check and Other. Initialize with the 17 Task, Check and Other items supplied in the request, in the supplied order. Observation-required flags default to off until configured. Preserve existing reports and their item order when configuration changes.

Initial items, in order:

**Task**

1. Noshows cancelados – indicar números
2. Noshows booking e expedia cancelados nos backoffices respetivos
3. Quadro da receção atualizado
4. Emails de agradecimento para hostel
5. Emails de agradecimento para apartamentos
6. Enviar email de boas vindas hostel
7. Tratar releases do dia
8. Pão e Bolos recebidos da panificação mecânica
9. Pequeno Almoço colocado
10. Cobrar cartões virtuais booking, expedia, agoda e edreams (hostel e apartamentos)

**Check**

1. Emails respondidos no dia verificados
2. Transfers marcados no dia corretos (email correto, google drive e charge)
3. Tours marcados no dia corretos (cityaccess/plataforma empresa, e charge na reserva)
4. Verificar valor FDM corresponde ao Fact (excel controlo)
5. Diferenças existentes na lavandaria recebida no dia anterior (colocar enviados e recebidos)

**Other**

1. Comportamentos incorretos a reportar
2. Outros temas a reportar (manutenção, etc..)

## Email and failure handling

Submit and resubmit send the completed report to configured recipients through Resend. Show delivery success or failure clearly; preserve the submitted report on delivery failure and provide a way to retry the email without creating another report. Validate recipients and required answers on the server.

## Data integrity and permissions

Store configuration and reports in Supabase. Enforce one report per date and one open draft in the database as well as in the UI, including concurrent requests. Provide separate app and settings permissions; Administrators have both. A migration is required and must be applied before deployment.

## Approaches

The user chose a manually opened draft matching Bakery over automatic creation at midnight. The alert is calculated from submitted report dates, independently of whether a draft exists. A background email scheduler is not needed: emails are triggered by submission.

## Verification

Test midnight/date behavior, editable dates and duplicate rejection, the single-draft rule and concurrent requests, reopen/resubmit, mandatory checkboxes and observations, saved item ordering, history snapshots, permissions, and email failure and retry. Do not send production emails during tests.
