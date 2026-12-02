ALTER TABLE matters
ADD CONSTRAINT fk_matters_origin_office
FOREIGN KEY (origin_office_id)
REFERENCES offices(id);

ALTER TABLE matters
ADD CONSTRAINT fk_matters_created_by
FOREIGN KEY (created_by)
REFERENCES users(id);