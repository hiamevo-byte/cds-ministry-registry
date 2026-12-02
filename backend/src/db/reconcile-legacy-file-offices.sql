
BEGIN;

UPDATE ministry_files
SET
    initial_office_id = CASE
        WHEN LOWER(TRIM(initial_office)) = 'permanent-secretary'
            THEN '7efe20a3-570e-44c4-8933-5ca9ad6f954b'::uuid
        WHEN LOWER(TRIM(initial_office)) = 'commissioner'
            THEN '8428e71d-231d-4f91-8245-75154a89e0eb'::uuid
        WHEN LOWER(TRIM(initial_office)) = 'registry'
            THEN '801d9824-fb77-43bb-9051-07847cc8a8c2'::uuid
        ELSE initial_office_id
    END,
    current_office_id = CASE
        WHEN LOWER(TRIM(current_office)) = 'permanent-secretary'
            THEN '7efe20a3-570e-44c4-8933-5ca9ad6f954b'::uuid
        WHEN LOWER(TRIM(current_office)) = 'commissioner'
            THEN '8428e71d-231d-4f91-8245-75154a89e0eb'::uuid
        WHEN LOWER(TRIM(current_office)) = 'registry'
            THEN '801d9824-fb77-43bb-9051-07847cc8a8c2'::uuid
        ELSE current_office_id
    END
WHERE
    (
        LOWER(TRIM(COALESCE(initial_office, ''))) IN (
            'permanent-secretary',
            'commissioner',
            'registry'
        )
        AND initial_office_id IS NULL
    )
    OR
    (
        LOWER(TRIM(COALESCE(current_office, ''))) IN (
            'permanent-secretary',
            'commissioner',
            'registry'
        )
        AND current_office_id IS NULL
    );

SELECT
    file_reference,
    file_name,
    initial_office,
    initial_office_id,
    current_office,
    current_office_id
FROM ministry_files
WHERE file_reference IN ('MYD001', 'MYD002', 'MYD008', 'MYD009')
ORDER BY file_reference;

ROLLBACK;
