UPDATE ministry_files mf
SET
    initial_office_id = o.id
FROM offices o
WHERE o.name = mf.initial_office;

UPDATE ministry_files mf
SET
    current_office_id = o.id
FROM offices o
WHERE o.name = mf.current_office;