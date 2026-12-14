UPDATE
  (
    GareLocalità
    INNER JOIN GareLocalità AS GareLocalità_1 ON (
      GareLocalità.IdGara = GareLocalità_1.IdGara
    )
    AND (
      GareLocalità.Sesso = GareLocalità_1.Sesso
    )
    AND (
      GareLocalità.IdLocalità = GareLocalità_1.IdLocalità
    )
  )
  INNER JOIN MeetingIscrizioni ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
SET
  MeetingIscrizioni.IdGaraDest = [GareLocalità_1]![IdGaraLocalità]
WHERE
  (
    (
      (GareLocalità.Livello) = "b"
      Or (GareLocalità.Livello) = "d"
    )
    AND (
      (GareLocalità_1.Livello) = "f"
    )
    AND (
      (GareLocalità.IdLocalità) = [forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
    AND (
      (MeetingIscrizioni.EsitoGara) = 1
    )
  );
