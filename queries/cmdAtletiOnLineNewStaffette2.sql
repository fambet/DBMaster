INSERT INTO MeetingAtleti (
  CodiceAtleta, Atleta, Sesso, AnnoNascita,
  CodSocietà, Cognome, Nome, CodiceRegione
)
SELECT
  qryAtletiOnLineNewStaffette2.CodiceAtleta,
  qryAtletiOnLineNewStaffette2.Atleta,
  qryAtletiOnLineNewStaffette2.Sesso,
  qryAtletiOnLineNewStaffette2.Anno,
  qryAtletiOnLineNewStaffette2.CodSocietà,
  qryAtletiOnLineNewStaffette2.Cognome,
  qryAtletiOnLineNewStaffette2.Nome,
  qryAtletiOnLineNewStaffette2.CodiceRegione
FROM
  qryAtletiOnLineNewStaffette2
  LEFT JOIN MeetingAtleti ON qryAtletiOnLineNewStaffette2.CodiceAtleta = MeetingAtleti.CodiceAtleta
WHERE
  (
    (
      (MeetingAtleti.CodiceAtleta) Is Null
    )
  );
