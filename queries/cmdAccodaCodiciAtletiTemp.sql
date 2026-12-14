INSERT INTO CodiciAtletiTemp (CodiceAtleta)
SELECT
  MeetingAtleti.CodiceAtleta
FROM
  IscrittiAtletiTemp
  INNER JOIN MeetingAtleti ON (
    IscrittiAtletiTemp.Atleta = MeetingAtleti.Atleta
  )
  AND (
    IscrittiAtletiTemp.Sesso = MeetingAtleti.Sesso
  )
  AND (
    IscrittiAtletiTemp.Anno = MeetingAtleti.AnnoNascita
  )
WHERE
  (
    (
      (MeetingAtleti.CodSocietà) = [Forms]![Importaiscrizioni]![CodSocietà]
    )
  );
