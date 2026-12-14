UPDATE
  GareLocalità
  INNER JOIN (
    Staffette
    INNER JOIN TempiRecord ON Staffette.IdRecord = TempiRecord.Idrecord
  ) ON (
    GareLocalità.IdLocalità = TempiRecord.IdLocalità
  )
  AND (
    GareLocalità.IdGaraLocalità = Staffette.IdGaraLocalità
  )
SET
  Staffette.Primato = 4,
  Staffette.PrimatoPrec = [TempiRecord]![TempoRecord],
  Staffette.PrimatoCat = [Staffette]![CategoriaStaffetta]
WHERE
  (
    (
      (Staffette.TempoStaffetta) <= [TempiRecord]![TempoRecord]
    )
    AND (
      (Staffette.EsitoGara) = 1
    )
    AND (
      (Staffette.Piazzamento) = 1
    )
    AND (
      (GareLocalità.IdLocalità) = [forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
    AND (
      (Staffette.Valida) = True
    )
  );
