INSERT INTO CodiciAtletiTemp (CodiceAtleta)
SELECT
  MeetingAtleti.CodiceAtleta
FROM
  IscrittiAtletiTemp
  INNER JOIN MeetingAtleti ON IscrittiAtletiTemp.CodiceAtleta = MeetingAtleti.CodiceAtleta
WHERE
  (
    (
      (MeetingAtleti.CodSocietà) = [Forms]![Importaiscrizioni]![CodSocietà]
    )
  );
