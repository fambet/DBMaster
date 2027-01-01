UPDATE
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
SET
  Passaggi.UltimoPassaggio = True
WHERE
  (
    (
      (
        MeetingIscrizioni.IdGaraLocalità
      ) = PassaggiGaraInUso()
    )
    AND (
      (MeetingIscrizioni.CodiceAtleta) = PassaggiAtletaInUso()
    )
  );
