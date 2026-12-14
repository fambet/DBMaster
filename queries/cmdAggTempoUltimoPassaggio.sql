UPDATE
  (
    GareLocalità
    INNER JOIN (
      MeetingIscrizioni
      INNER JOIN MeetingAtleti ON MeetingIscrizioni.CodiceAtleta = MeetingAtleti.CodiceAtleta
    ) ON GareLocalità.IdgaraLocalità = MeetingIscrizioni.IdGaraLocalità
  )
  INNER JOIN Passaggi ON (
    MeetingIscrizioni.IdGaraLocalità = Passaggi.IdGaraLocalità
  )
  AND (
    MeetingIscrizioni.CodiceAtleta = Passaggi.CodiceAtleta
  )
SET
  Passaggi.Tempo = Format([ming], "00")& "." & Format([secg], "00")& "." & Format([centg], "00"),
  Passaggi.Min = [ming],
  Passaggi.Sec = [secg],
  Passaggi.Cent = [centg]
WHERE
  (
    (
      (Passaggi.Tempo) <> Format([ming], "00")& "." & Format([secg], "00")& "." & Format([centg], "00")
    )
    AND (
      (Passaggi.UltimoPassaggio) = True
    )
    AND (
      (MeetingIscrizioni.IdLocalità) = [forms]![ImpostaLocalitàmeeting]![CercaLocalità]
    )
  );
