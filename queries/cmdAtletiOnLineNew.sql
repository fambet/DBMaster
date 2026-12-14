INSERT INTO MeetingAtleti (
  CodiceAtleta, Atleta, Sesso, AnnoNascita,
  CodSocietà, Cognome, Nome, CodiceRegione
)
SELECT
  qryAtletiOnLineNew.CodiceAtleta,
  qryAtletiOnLineNew.Atleta,
  qryAtletiOnLineNew.Sesso,
  qryAtletiOnLineNew.Anno,
  qryAtletiOnLineNew.CodSocietà,
  qryAtletiOnLineNew.Cognome,
  qryAtletiOnLineNew.Nome,
  qryAtletiOnLineNew.CodiceRegione
FROM
  qryAtletiOnLineNew
  LEFT JOIN MeetingAtleti ON qryAtletiOnLineNew.CodiceAtleta = MeetingAtleti.CodiceAtleta
WHERE
  (
    (
      (
        qryAtletiOnLineNew.CodiceAtleta
      ) <> ""
    )
    AND (
      (MeetingAtleti.CodiceAtleta) Is Null
    )
  );
