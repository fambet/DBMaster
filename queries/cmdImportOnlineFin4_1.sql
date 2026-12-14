INSERT INTO MeetingAtleti (
  CodiceAtleta, Atleta, Cognome, Nome,
  DataNascita, CodSocietà, Sesso, AnnoNascita
)
SELECT
  ImportOnlineNew.CodiceAtleta1,
  [ImportOnlineNew]![CognomeAtleta1] & " " & [ImportOnlineNew]![NomeAtleta1] AS Atleta,
  ImportOnlineNew.CognomeAtleta1,
  ImportOnlineNew.NomeAtleta1,
  ImportOnlineNew.DataNascita1,
  ImportOnlineNew.CodiceSocieta,
  ImportOnlineNew.SessoAtleta1,
  DatePart(
    "yyyy", [ImportOnlinenew]![DataNascita1]
  ) AS Anno
FROM
  ImportOnlineNew
  LEFT JOIN MeetingAtleti ON ImportOnlineNew.CodiceAtleta1 = MeetingAtleti.CodiceAtleta
WHERE
  (
    (
      (
        DatePart(
          "yyyy", [ImportOnlinenew]![DataNascita1]
        )
      ) > 0
    )
    AND (
      (MeetingAtleti.CodiceAtleta) Is Null
    )
  );
