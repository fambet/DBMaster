INSERT INTO TempiRecordEsp (
  IdRecord, IdLocalità, Cat, Gara, Sesso,
  Atleta, Societa, TempoRecord, AnnoRif,
  Localita, DataRif, Vasca
)
SELECT
  TempiRecord.Idrecord,
  TempiRecordAtleti.IdLocalità,
  TempiRecord.Cat,
  TempiRecord.Gara,
  TempiRecord.Sesso,
  TempiRecordAtleti.Atleta,
  TempiRecordAtleti.Societa,
  TempiRecord.TempoRecord,
  TempiRecordAtleti.AnnoRif,
  TempiRecordAtleti.Localita,
  TempiRecordAtleti.DataRif,
  TempiRecordAtleti.Vasca
FROM
  (
    TempiRecord
    LEFT JOIN TempiRecordEsp ON TempiRecord.Idrecord = TempiRecordEsp.IdRecord
  )
  INNER JOIN TempiRecordAtleti ON TempiRecord.Idrecord = TempiRecordAtleti.IdRecord
WHERE
  (
    (
      (TempiRecord.IdLocalità) = [forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
    AND (
      (TempiRecordEsp.IdRecord) Is Null
    )
  );
