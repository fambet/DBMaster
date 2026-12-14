INSERT INTO TempiRecordAtleti (
  IdLocalità, IdRecord, Atleta, Societa,
  AnnoRif, Localita, DataRif, Vasca
)
SELECT
  TempiRecordImp.IdLocalità,
  TempiRecordImp.IdRecord,
  TempiRecordImp.Atleta,
  TempiRecordImp.Societa,
  TempiRecordImp.AnnoRif,
  TempiRecordImp.Localita,
  TempiRecordImp.DataRif,
  TempiRecordImp.Vasca
FROM
  TempiRecordImp;
