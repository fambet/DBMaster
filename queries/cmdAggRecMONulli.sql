UPDATE
  TempiRecordMondiali
SET
  TempiRecordMondiali.TempoRecord = 10000
WHERE
  (
    (
      (
        TempiRecordMondiali.TempoRecord
      ) Is Null
      Or (
        TempiRecordMondiali.TempoRecord
      ) = 0
    )
  );
