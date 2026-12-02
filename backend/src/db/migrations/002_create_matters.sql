CREATE TABLE IF NOT EXISTS matters (
    id UUID PRIMARY KEY DEFAULT gen_random_uuid(),

    matter_reference TEXT UNIQUE,

    title TEXT NOT NULL,

    description TEXT,

    origin_type TEXT NOT NULL,

    origin_office_id UUID,

    status TEXT NOT NULL DEFAULT 'Open',

    is_historical BOOLEAN NOT NULL DEFAULT FALSE,

    original_date DATE,

    created_by UUID,

    created_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),

    updated_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),

    closed_at TIMESTAMPTZ
);