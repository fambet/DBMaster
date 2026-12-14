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
    AND (
      Passaggi.NumPassaggio = MeetingIscrizioni.NumPassaggi
    )
  ) ON GareLocalità.IdgaraLocalità = MeetingIscrizioni.IdGaraLocalità
SET
  Passaggi.UltimoPassaggio = True
WHERE
  (
    (
      (GareLocalità.IdLocalità) = [forms]![ImpostaLocalitàmeeting]![CercaLocalità]
    )
  );
