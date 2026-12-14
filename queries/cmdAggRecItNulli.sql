UPDATE
  TempiRecordIt
SET
  TempiRecordIt.TempoRecord = 10000
WHERE
  (
    (
      (TempiRecordIt.TempoRecord) Is Null
      Or (TempiRecordIt.TempoRecord) = 0
    )
  );
