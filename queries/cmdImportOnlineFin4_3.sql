INSERT INTO MeetingAtleti (
  CodiceAtleta, Atleta, Cognome, Nome,
  DataNascita, CodSocietà, Sesso, AnnoNascita
)
SELECT
  ImportOnlineNew.CodiceAtleta3,
  [ImportOnlineNew]![CognomeAtleta3] & " " & [ImportOnlineNew]![NomeAtleta3] AS Atleta,
  ImportOnlineNew.CognomeAtleta3,
  ImportOnlineNew.NomeAtleta3,
  ImportOnlineNew.DataNascita3,
  ImportOnlineNew.CodiceSocieta,
  ImportOnlineNew.SessoAtleta3,
  DatePart(
    "yyyy", [ImportOnlinenew]![DataNascita3]
  ) AS Anno
FROM
  ImportOnlineNew
  LEFT JOIN MeetingAtleti ON ImportOnlineNew.CodiceAtleta3 = MeetingAtleti.CodiceAtleta
WHERE
  (
    (
      (
        DatePart(
          "yyyy", [ImportOnlinenew]![DataNascita3]
        )
      ) > 0
    )
    AND (
      (MeetingAtleti.CodiceAtleta) Is Null
    )
  );
