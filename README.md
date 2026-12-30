# Staff Scheduling Automation | Excel VBA

A practical automation project developed to reduce the effort of preparing weekly kitchen staff schedules and make recurring task allocation more transparent.

## The problem

Weekly schedules were previously prepared manually for approximately 30 staff members. This involved remembering individual days off, alternating morning and afternoon shifts, and restructuring the schedule whenever someone requested a specific day off. Dishwashing (DISH) assignments also needed to be distributed fairly.

## The solution

I developed a scheduling tool in Microsoft Excel using VBA. It combines rule-based scheduling with a randomized heuristic to balance dishwashing assignments across weeks.

- Alternates AM and PM shifts according to the reference week.
- Incorporates requested days off and staffing constraints.
- Avoids consecutive DISH assignments, including across weeks when prior-week history is available.
- Uses previous and current DISH counts to prioritize people with fewer assignments, with a small random component.
- Generates formatted weekly schedules and updates a cumulative DISH tracker.
- Retries up to 3,000 times per shift and reports when it cannot find a feasible schedule.

## Impact

**Estimated time saved: 60–90 minutes per week** compared with the previous manual process. This is a retrospective estimate from practical experience, not a controlled benchmark.

The tool reduced repetitive mental work and made the distribution of dishwashing duties easier to explain and track. The heuristic promotes workload balance; it does not guarantee a globally optimal or perfectly equal schedule.

## Preview

### Weekly schedule (fictional example)

![Weekly schedule demonstration](images/Horario_demostracion.png)

### Cumulative DISH tracker (fictional example)

![Dishwashing tracker](images/Contador_demostracion.png)

### Original scheduling logic

![VBA assignment selection excerpt](images/Codigo_VBA.png)

## Repository contents

| File | Purpose |
| --- | --- |
| [src/StaffScheduling.bas](src/StaffScheduling.bas) | Original VBA scheduling module, with identifying sample data replaced. |
| [demo/Horario_demostracion.xlsx](demo/Horario_demostracion.xlsx) | Illustrative, macro-free workbook with 12 fictional rotating staff. |
| [images/](images/) | Visual demonstrations and an excerpt of the original algorithm. |

## How to explore the VBA

1. Create a new blank Excel macro-enabled workbook (.xlsm) in desktop Microsoft Excel.
2. Open the Visual Basic Editor and import `src/StaffScheduling.bas`.
3. Run `CrearPlantilla` once to create the example input sheets.
4. Review the fictional roster in `Personal` and update the reference date, target Monday and requested days off in `Config`.
5. Run `GenerarHorario` to generate the weekly schedule and update `Historico` and `Contador`.
6. Run `SiguienteSemana` to advance to the next week.

The demonstration .xlsx is a separate visual example, not a macro-enabled implementation or an automated test output. The redacted module has not been re-executed in desktop Excel as part of this publication; review its assumptions and test it on fictional data before adapting it to a new workplace.

## Privacy

The source code retains the original scheduling logic. Embedded employee names, example roster assignments, reference dates and the workplace label have been replaced with fictional or generic values. The original operational workbook and real personnel schedules are not distributed.

## Skills demonstrated

Excel VBA · Process automation · Constraint-based scheduling · Heuristic algorithms · Workload balancing · Operational reporting
