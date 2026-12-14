UPDATE
  TempiRecordImp
  INNER JOIN TempiRecord ON (
    TempiRecordImp.Sesso = TempiRecord.Sesso
  )
  AND (
    TempiRecordImp.Gara = TempiRecord.Gara
  )
  AND (
    TempiRecordImp.Cat = TempiRecord.Cat
  )
  AND (
    TempiRecordImp.IdLocalità = TempiRecord.IdLocalità
  )
SET
  TempiRecordImp.IdRecord = TempiRecord!IdRecord;
