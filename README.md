# Automated Staff Scheduling and Workforce Optimisation

## Project Overview

A workforce scheduling tool developed using Microsoft Excel and TypeScript through Office Scripts to automate staff allocation across two operational sites.

Originally developed to manage a team of 27 employees, the tool allows managers to generate rotas for a configurable date range while accounting for individual availability, contractual working hours, staffing requirements and fair shift distribution.

The tool reduced rota preparation time from several weeks to a matter of hours, allowing managers to configure scheduling periods, employee availability and daily staffing requirements directly through Excel.

## Rota Preview

![Generated Staff Rota](rota-view.png)

Example of a generated two week rota for 27 employees across two operational sites.

🟧 City  🟦 Village

All employee data is fictional for demonstration purposes.
## Business Problem

Manually preparing staff rotas involved balancing several competing requirements. Employees had individual availability restrictions and contractual working hours, while each site required sufficient staffing throughout the week.

Additional operational requirements, including bank holidays, closure days, trips and open days, introduced further complexity. Changes to individual availability could also require adjustments across multiple employees to maintain adequate coverage.

The project was developed to:

* Reduce the time spent manually preparing and revising rotas.
* Maintain minimum staffing requirements across both sites.
* Ensure compliance with contractual working hours.
* Distribute weekend duties and site allocations fairly.
* Identify scheduling conflicts before rotas are published.
* Allow managers without programming experience to generate and manage schedules independently.

## Features and Functionality

### Dynamic Scheduling Periods

Managers can define the start and end dates of a rota directly within Excel. The scheduling period can be adjusted to accommodate changing operational requirements, with automatic validation of the selected dates.

### Staff Availability Management

* Recurring weekly availability for individual employees.
* Date specific availability and unavailability.
* Restrictions allowing employees to work exclusively at a particular site.
* Individual availability exceptions that override recurring availability.

### Staffing Requirements

* Configurable minimum and maximum staffing levels for each site.
* Independent staffing requirements for each day.
* Support for variable staffing demand throughout the scheduling period.
* Automatic validation of staffing inputs before rota generation.

### Special Operational Requirements

* Bank holidays and organisational closure days.
* Reduced staffing requirements during closure periods.
* Additional staffing requirements for open days.
* Staff allocation for organised trips.
* Configurable cover shift times.

### Fairness and Workload Distribution

* Balancing shift allocations across both sites.
* Distributing Saturday and Sunday duties across eligible employees.
* Monitoring contractual working hours.
* Limiting consecutive working days across weekly boundaries.

### Automated Validation and Error Reporting

* Detection of missing or invalid scheduling inputs.
* Identification of conflicting availability and staffing requirements.
* Reporting of scheduling constraints that cannot be satisfied.
* Preservation of the existing rota when generation fails.

### Automated Reporting

The tool generates a summary of individual staff allocations, allowing managers to review:

* Total shifts and physical working hours.
* Shift distribution across both sites.
* Differences in site allocation.
* Saturday and Sunday shift totals.
* Bank holiday and closure cover.
* Open day duties.
### Rota Summary Preview

![Staff Rota Summary](rota-summary.png)

The following results were generated using a fictional team of 27 employees over a two week scheduling period.

### Demonstration Results

* 162 shifts allocated across two operational sites.
* 810 working hours scheduled.
* 100% of employees allocated their required 30 hours.
* 15 of 27 employees received an equal distribution of shifts across both sites.
* No employee received more than two weekend shifts.
* No employee had a difference greater than two shifts between sites.

The summary allows managers to assess workload distribution, identify potential imbalances and verify individual working hours before publishing the rota.
## Scheduling Constraints

The scheduling algorithm incorporates hard and soft constraints to balance operational requirements, contractual obligations and fairness across the workforce.

### Hard Constraints

The following conditions must be satisfied before a generated rota is accepted.

* Each employee must receive exactly 15 credited hours per week.
* Employees cannot be assigned multiple physical shifts on the same day.
* Standard shifts, trips and closure cover must respect individual availability and site restrictions.
* Daily staffing levels must remain within the specified minimum and maximum requirements for each site on standard days and closure days.
* Employees cannot exceed four consecutive credited working days, including across weekly boundaries.
* Open days require full team participation with a predefined allocation across both sites.
* Trips require exactly four employees, with two allocated to each site, working from 08:00 to 18:00.

### Soft Constraints

The algorithm uses weighted penalties to encourage a fair distribution of shifts across the scheduling period.

* Balance the number of shifts worked at each site.
* Distribute Saturday and Sunday shifts fairly across eligible employees.
* Minimise repeated weekend allocations.
* Balance participation in organised trips.
* Distribute bank holiday and closure cover fairly.

### Conflict Management

If the scheduling algorithm cannot produce a rota that satisfies all mandatory constraints, the generation process stops and retains the existing rota.

A dedicated issues report identifies scheduling conflicts, allowing managers to review staffing requirements and employee availability before attempting generation again.

## Algorithm and Optimisation Methodology

The scheduling engine is implemented in TypeScript using Microsoft Office Scripts. It combines a Minimum Cost Maximum Flow algorithm with weighted penalties, candidate selection and constraint validation to generate staff rotas.

### Minimum Cost Maximum Flow

The standard shift allocation process is modelled as a network flow problem. Employees, available working days and staffing requirements are represented as interconnected nodes within a directed graph.

The network consists of five layers:

1. Source node representing the supply of available shift allocations.
2. Employee nodes representing individual weekly working requirements.
3. Employee availability nodes representing eligible working days.
4. Site nodes representing daily staffing requirements at each location.
5. Sink node representing completed shift allocations.

Each connection within the network has an associated capacity and cost. Capacities restrict the number of assignments permitted, while costs influence which eligible assignments are preferred.

The algorithm repeatedly identifies the lowest cost available path through the network until the required number of shifts has been allocated or no further valid path exists.

Reverse connections allow previously selected assignments to be reconsidered when alternative allocations improve the overall solution.

### Weighted Cost Function

The algorithm assigns numerical costs to potential shift allocations using historical scheduling data from the generated period.

The following weights are applied during standard shift allocation.

* A reward of 1000 for satisfying mandatory employee and site minimum requirements.
* A penalty of 20 for each previous Saturday allocation when considering another Saturday.
* A penalty of 20 for each previous Sunday allocation when considering another Sunday.
* A penalty of 5 for each previous weekend allocation when considering additional weekend work.
* A weight of 8 applied to the change in the absolute difference between individual site allocations.

These weights encourage the algorithm to distribute shifts fairly while prioritising mandatory staffing requirements.

Mandatory requirements are independently validated before the generated schedule is accepted.

### Special Scheduling Requirements

Trips, open days and organisational closures introduce additional constraints that require separate allocation procedures.

Trip assignments use a recursive search to evaluate eligible combinations of employees. Candidate teams are assessed against remaining staffing capacity, availability and contractual working requirements.

Open days use a dedicated allocation procedure to distribute employees between sites and shift types.

Closure periods use a separate credit and cover allocation process to distinguish between physical working hours and credited contractual hours.

### Sequential Weekly Optimisation

The scheduling period is processed one week at a time. Cumulative allocation statistics are maintained throughout the generation process to inform subsequent scheduling decisions.

These include:

* Total shifts worked at each site.
* Saturday and Sunday allocations.
* Weekend workload.
* Previous trip assignments.
* Closure cover assignments.
* Consecutive credited working days.

This allows previous scheduling decisions to influence future allocations throughout the selected period.

### Solution Validation

Each generated week undergoes a series of validation checks before the final rota is written to Excel.

The validation process checks contractual hours, staffing requirements, individual availability, duplicate assignments and consecutive working days.

If any mandatory requirement is violated, the generation process stops and records the issue while preserving the existing rota.

### Limitations

The algorithm optimises standard shift allocation within individual weeks. As subsequent weeks depend on previous scheduling decisions, the approach does not guarantee a globally optimal solution across the entire scheduling period.

Special scheduling requirements also use dedicated allocation procedures with bounded search limits.

The relative importance of each fairness objective is determined by manually configured numerical weights.

## Installation and Usage

### Requirements

* Microsoft Excel with Office Scripts enabled.
* Access to the Automate tab within Excel.
* The Excel demonstration workbook and TypeScript source code provided in this repository.

### Installation

1. Download the demonstration workbook and open it in Excel.
2. Open the TypeScript source file provided in this repository and copy its contents.
3. Navigate to the Automate tab in Excel.
4. Select New Script and Create in Code Editor.
5. Replace the default code with the copied TypeScript code.
6. Save the script as Generate Rota.

### Configuring the Rota

The workbook contains several worksheets that control the scheduling process.

* **Rota Settings** allows users to specify the scheduling period.
* **Weekly Availability** records recurring availability and site restrictions using colour coded cells.
* **Specific Unavailability** records individual exceptions for particular dates.
* **Requirement inputs** defines daily staffing requirements, special events and cover arrangements.
* **Shift requirements** automatically retrieves and validates staffing requirements for the selected period.

Scheduling periods must begin on a Monday and end on a Sunday.

### Generating a Rota

1. Select the required scheduling period.
2. Configure employee availability and staffing requirements.
3. Confirm that the date and staffing validation checks have passed.
4. Open the Automate tab and run the saved script.
5. Review the generated rota and accompanying reports.

### Output Worksheets

* **Rota View** displays the generated schedule with colour coded site allocations.
* **Rota Summary** provides individual workload statistics and allocation breakdowns.
* **Rota Issues** reports scheduling conflicts and validation errors.

### Demonstration Data

The workbook includes a completed example using 27 fictional employees across two operational sites.

Users can explore the existing schedule without running the script.

No additional programming libraries or external software installations are required.
