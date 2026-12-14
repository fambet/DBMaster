DELETE MeetingIscrizioni.*,
MeetingIscrizioni.EsitoGara
FROM
  MeetingIscrizioni
  INNER JOIN TabCancIscrizioniOnLineEliminate ON (
    MeetingIscrizioni.IdGaraLocalità = TabCancIscrizioniOnLineEliminate.IdGaraLocalità
  )
  AND (
    MeetingIscrizioni.CodiceAtleta = TabCancIscrizioniOnLineEliminate.CodiceAtleta
  )
WHERE
  (
    (
      (MeetingIscrizioni.EsitoGara) = 2
    )
  );
