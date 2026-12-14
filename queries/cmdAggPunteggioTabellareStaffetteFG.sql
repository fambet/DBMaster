UPDATE
  GareLocalità
  INNER JOIN (
    Staffette
    INNER JOIN TempoBaseStaffette ON (
      Staffette.CategoriaStaffetta = TempoBaseStaffette.IdCategoria
    )
    AND (
      Staffette.Sesso = TempoBaseStaffette.Sesso
    )
  ) ON (
    GareLocalità.IdGara = TempoBaseStaffette.Gara
  )
  AND (
    GareLocalità.IdVasca = TempoBaseStaffette.IdVasca
  )
  AND (
    GareLocalità.IdGaraLocalità = Staffette.IdGaraLocalità
  )
SET
  Staffette.Punteggio = 0
WHERE
  (
    (
      (Staffette.TempoStaffetta) > 0
    )
    AND (
      (GareLocalità.IdLocalità) = [forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
    AND (
      (Staffette.Valida) = False
    )
  );
