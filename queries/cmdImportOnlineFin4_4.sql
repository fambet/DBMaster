INSERT INTO MeetingAtleti (
  CodiceAtleta, Atleta, Cognome, Nome,
  DataNascita, CodSocietà, Sesso, AnnoNascita
)
SELECT
  ImportOnlineNew.CodiceAtleta4,
  [ImportOnlineNew]![CognomeAtleta4] & " " & [ImportOnlineNew]![NomeAtleta4] AS Atleta,
  ImportOnlineNew.CognomeAtleta4,
  ImportOnlineNew.NomeAtleta4,
  ImportOnlineNew.DataNascita4,
  ImportOnlineNew.CodiceSocieta,
  ImportOnlineNew.SessoAtleta4,
  DatePart(
    "yyyy", [ImportOnlinenew]![DataNascita4]
  ) AS Anno
FROM
  ImportOnlineNew
  LEFT JOIN MeetingAtleti ON ImportOnlineNew.CodiceAtleta4 = MeetingAtleti.CodiceAtleta
WHERE
  (
    (
      (
        DatePart(
          "yyyy", [ImportOnlinenew]![DataNascita4]
        )
      ) > 0
    )
    AND (
      (MeetingAtleti.CodiceAtleta) Is Null
    )
  );
