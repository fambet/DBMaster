SELECT
  TempiRecordEsp.Cat,
  Format(TempiRecordEsp!Sesso, ">") AS Sesso,
  TempiRecordEsp.Gara,
  Format(TempiRecordEsp!Atleta, ">") AS Atleta,
  TempiRecordEsp.Societa,
  IIf(
    Int([TempoRecord] / 3600) > 0,
    Format(
      Int([TempoRecord] / 3600),
      "0"
    )& ":" & Format(
      Int(
        modvba(
          Int([TempoRecord]),
          3600
        ) / 60
      ),
      "00"
    )& ":" & Format(
      modvba(
        Int([TempoRecord]),
        60
      ),
      "00"
    )& ":" & Format(
      (
        [TempoRecord] - Int([TempoRecord])
      ) * 100,
      "00"
    ),
    Format(
      Int([TempoRecord] / 60),
      "00"
    )& ":" & Format(
      modvba(
        Int([TempoRecord]),
        60
      ),
      "00"
    )& ":" & Format(
      (
        [TempoRecord] - Int([TempoRecord])
      ) * 100,
      "00"
    )
  ) AS Tempo,
  IIf(
    Int([TempoRecord] / 3600) > 0,
    Format(
      Int([TempoRecord] / 3600),
      "0"
    )& ":" & Format(
      Int(
        Int([TempoRecord]) Mod 3600 / 60
      ),
      "00"
    )& ":" & Format(
      Int([TempoRecord]) Mod 60,
      "00"
    )& ":" & Format(
      (
        [TempoRecord] - Int([TempoRecord])
      ) * 100,
      "00"
    ),
    Format(
      Int([TempoRecord] / 60),
      "00"
    )& ":" & Format(
      Int([TempoRecord]) Mod 60,
      "00"
    )& ":" & Format(
      (
        [TempoRecord] - Int([TempoRecord])
      ) * 100,
      "00"
    )
  ) AS Tempo_old,
  TempiRecordEsp.AnnoRif,
  TempiRecordEsp.Vasca,
  TempiRecordEsp.Localita,
  TempiRecordEsp.DataRif
FROM
  Distanze
  INNER JOIN (
    DescCategorie
    INNER JOIN TempiRecordEsp ON DescCategorie.Categoria = TempiRecordEsp.Cat
  ) ON Distanze.IdGara = TempiRecordEsp.Gara
ORDER BY
  DescCategorie.Ordinamento,
  TempiRecordEsp.Sesso,
  Distanze.Ordinamento,
  DescCategorie.Ordinamento;
