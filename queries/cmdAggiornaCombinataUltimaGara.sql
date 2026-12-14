UPDATE
  (
    CombinataDettaglio
    INNER JOIN MeetingIscrizioni ON (
      CombinataDettaglio.IdCombinata = MeetingIscrizioni.IdCombinata
    )
    AND (
      CombinataDettaglio.CodiceAtleta = MeetingIscrizioni.CodiceAtleta
    )
    AND (
      CombinataDettaglio.IdLocalità = MeetingIscrizioni.IdLocalità
    )
  )
  INNER JOIN GareLocalità ON (
    CombinataDettaglio.IdGara = GareLocalità.IdGara
  )
  AND (
    GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
  )
SET
  CombinataDettaglio.OreG = 0,
  CombinataDettaglio.MinG = 0,
  CombinataDettaglio.SecG = 0,
  CombinataDettaglio.CentG = 0,
  CombinataDettaglio.TempoGara = 0
WHERE
  (
    (
      (GareLocalità.Turno) >= [forms]![Inizio]![Turno]
    )
    AND (
      (GareLocalità.GaraNum) > [Forms]![Inizio]![GaraNum]
    )
    AND (
      (GareLocalità.IdLocalità) = [forms]![ImpostaLocalitàmeeting]![CercaLocalità]
    )
  );
