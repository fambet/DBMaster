UPDATE
  (
    GareLocalità
    INNER JOIN TempiRecord ON (
      GareLocalità.Sesso = TempiRecord.Sesso
    )
    AND (
      GareLocalità.IdGara = TempiRecord.Gara
    )
    AND (
      GareLocalità.IdLocalità = TempiRecord.IdLocalità
    )
  )
  INNER JOIN Staffette ON (
    GareLocalità.IdGaraLocalità = Staffette.IdGaraLocalità
  )
  AND (
    Staffette.CategoriaStaffetta = TempiRecord.Cat
  )
  AND (
    Staffette.Sesso = TempiRecord.Sesso
  )
SET
  Staffette.IdRecord = TempiRecord!IdRecord
WHERE
  (
    (
      (GareLocalità.IdLocalità) = [forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
  );
