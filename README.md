# Automated Staff Scheduling and Workforce Optimisation

## Project Overview

A workforce scheduling tool developed using Microsoft Excel and TypeScript through Office Scripts to automate staff allocation across two operational sites.

Originally developed to manage a team of 27 employees, the tool allows managers to generate rotas for a configurable date range while accounting for individual availability, contractual working hours, staffing requirements and fair shift distribution.

The tool reduced rota preparation time from several weeks to a matter of hours, with all scheduling requirements configurable directly through Excel.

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
