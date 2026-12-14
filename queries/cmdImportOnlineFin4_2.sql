INSERT INTO MeetingAtleti (
  CodiceAtleta, Atleta, Cognome, Nome,
  DataNascita, CodSocietà, Sesso, AnnoNascita
)
SELECT
  ImportOnlineNew.CodiceAtleta2,
  [ImportOnlineNew]![CognomeAtleta2] & " " & [ImportOnlineNew]![NomeAtleta2] AS Atleta,
  ImportOnlineNew.CognomeAtleta2,
  ImportOnlineNew.NomeAtleta2,
  ImportOnlineNew.DataNascita2,
  ImportOnlineNew.CodiceSocieta,
  ImportOnlineNew.SessoAtleta2,
  DatePart(
    "yyyy", [ImportOnlinenew]![DataNascita2]
  ) AS Anno
FROM
  ImportOnlineNew
  LEFT JOIN MeetingAtleti ON ImportOnlineNew.CodiceAtleta2 = MeetingAtleti.CodiceAtleta
WHERE
  (
    (
      (
        DatePart(
          "yyyy", [ImportOnlinenew]![DataNascita2]
        )
      ) > 0
    )
    AND (
      (MeetingAtleti.CodiceAtleta) Is Null
    )
  );
