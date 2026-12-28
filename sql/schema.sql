-- Facts keep the document, page, period and unit they were printed with.
CREATE TABLE source (
    doc_id VARCHAR PRIMARY KEY, file VARCHAR, title VARCHAR, issuer VARCHAR,
    published VARCHAR, stage VARCHAR CHECK (stage IN ('announcement', 'later')), url VARCHAR, sha256 VARCHAR
);

CREATE TABLE fact (
    entity VARCHAR NOT NULL, statement VARCHAR NOT NULL, line VARCHAR NOT NULL, period VARCHAR NOT NULL,
    value DOUBLE NOT NULL, unit VARCHAR NOT NULL, doc_id VARCHAR NOT NULL REFERENCES source,
    pdf_page INTEGER NOT NULL, printed_page VARCHAR, printed_as VARCHAR NOT NULL, note VARCHAR,
    -- The same line and period may appear in two documents: that is how restatements are found.
    PRIMARY KEY (entity, statement, line, period, doc_id)
);

-- A printed total and the lines that should add up to it.
CREATE TABLE component (
    entity VARCHAR NOT NULL, statement VARCHAR NOT NULL, total_line VARCHAR NOT NULL,
    line VARCHAR NOT NULL, sign INTEGER NOT NULL CHECK (sign IN (-1, 1)),
    -- 'yes' for a line some reports don't print. Leaving out a non-zero one still breaks the sum.
    optional VARCHAR CHECK (optional = 'yes'),
    PRIMARY KEY (entity, statement, total_line, line)
);

CREATE VIEW reconciliation AS
SELECT t.entity, t.statement, t.line AS total_line, t.period, t.doc_id,
       t.value AS printed, sum(c.sign * f.value) AS added_up,
       round(t.value - sum(c.sign * f.value), 3) AS difference,
       count(f.value) AS lines_found, count(*) FILTER (c.optional IS NULL OR f.value IS NOT NULL) AS lines_expected
FROM fact t
JOIN component c ON (c.entity, c.statement, c.total_line) = (t.entity, t.statement, t.line)
LEFT JOIN fact f ON (f.entity, f.statement, f.line, f.period, f.doc_id)
                  = (c.entity, c.statement, c.line, t.period, t.doc_id)
GROUP BY t.entity, t.statement, t.line, t.period, t.doc_id, t.value;

-- A figure that a later document prints differently. Both stay; neither is overwritten.
CREATE VIEW restatement AS
SELECT a.entity, a.statement, a.line, a.period,
       a.doc_id AS first_doc, a.value AS first_value,
       b.doc_id AS later_doc, b.value AS later_value, b.value - a.value AS change
FROM fact a
JOIN fact b USING (entity, statement, line, period)
JOIN source sa ON sa.doc_id = a.doc_id
JOIN source sb ON sb.doc_id = b.doc_id
WHERE sa.published < sb.published AND a.value <> b.value;
