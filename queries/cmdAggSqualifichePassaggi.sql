UPDATE
  GareLocalità
  INNER JOIN (
    MeetingIscrizioni
    INNER JOIN Passaggi ON (
      MeetingIscrizioni.IdGaraLocalità = Passaggi.IdGaraLocalità
    )
    AND (
      MeetingIscrizioni.CodiceAtleta = Passaggi.CodiceAtleta
    )
  ) ON GareLocalità.IdgaraLocalità = MeetingIscrizioni.IdGaraLocalità
SET
  Passaggi.Squalifica = True
WHERE
  (
    (
      (MeetingIscrizioni.EsitoGara) = 3
    )
    AND (
      (Passaggi.NumPassaggio) >= [MeetingIscrizioni]![SqualificaDalNumPassaggio]
    )
    AND (
      (GareLocalità.IdLocalità) = [forms]![LocalitàDati]![IdLocalità]
    )
  );
