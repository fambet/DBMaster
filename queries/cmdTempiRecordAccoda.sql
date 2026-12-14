INSERT INTO TempiRecord (
  IdLocalità, Cat, Gara, Sesso, TempoRecord
)
SELECT
  TempiRecordImp.IdLocalità,
  TempiRecordImp.Cat,
  TempiRecordImp.Gara,
  TempiRecordImp.Sesso,
  [Ore] * 3600 + [Min] * 60 + [Sec] + [Cent] / 100 AS TempoRecord
FROM
  TempiRecordImp
GROUP BY
  TempiRecordImp.IdLocalità,
  TempiRecordImp.Cat,
  TempiRecordImp.Gara,
  TempiRecordImp.Sesso,
  [Ore] * 3600 + [Min] * 60 + [Sec] + [Cent] / 100;
