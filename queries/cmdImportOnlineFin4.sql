INSERT INTO MeetingAtleti (
  CodiceAtleta, Atleta, Cognome, Nome,
  DataNascita, CodSocietà, Sesso, AnnoNascita
)
SELECT
  ImportOnlineNew.CodiceAtleta,
  [ImportOnlineNew]![Cognome] & " " & [ImportOnlineNew]![Nome] AS Atleta,
  ImportOnlineNew.Cognome,
  ImportOnlineNew.Nome,
  ImportOnlineNew.DataNascita,
  ImportOnlineNew.CodiceSocieta,
  ImportOnlineNew.SessoAtleta,
  DatePart(
    "yyyy", [ImportOnlinenew]![DataNascita]
  ) AS Anno
FROM
  ImportOnlineNew
  LEFT JOIN MeetingAtleti ON ImportOnlineNew.CodiceAtleta = MeetingAtleti.CodiceAtleta
WHERE
  (
    (
      (
        DatePart(
          "yyyy", [ImportOnlinenew]![DataNascita]
        )
      ) > 0
    )
    AND (
      (MeetingAtleti.CodiceAtleta) Is Null
    )
  );
