UPDATE
  TempiRecordEu
SET
  TempiRecordEu.TempoRecord = 10000
WHERE
  (
    (
      (TempiRecordEu.TempoRecord) Is Null
      Or (TempiRecordEu.TempoRecord) = 0
    )
  );
