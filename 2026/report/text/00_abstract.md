# ABSTRACT

The report describes maintplan, a decision support component for planning preventive maintenance of nodes in managed computing infrastructure. It was developed during the training practice, variant 5 (economic activity code 62.03).

The component helps a managed service provider decide which servers, storage systems and hypervisors of its clients should be serviced first. This reduces unplanned downtime. It is a Python application backed by PostgreSQL. It ranks nodes with a weighted sum of five factors: maintenance overdue, growth of SMART errors, incidents, disk usage and SLA criticality. It explains every recommendation and assigns work to maintenance windows within window capacity and without taking two nodes of one cluster offline at once. The final decision stays with an engineer and a manager.

The report contains 78 pages, 5 figures, 11 tables and 5 appendices. The research stage covers the domain, the main business process, sources and the history of the field. The analytical stage presents BPMN AS-IS, ER and DFD models, ethics and an availability calculation. The organizational stage covers development tools, 34 passing tests and a containerized stand deployed with Ansible. The design stage proposes the TO-BE process, infrastructure and the choice of PostgreSQL.
