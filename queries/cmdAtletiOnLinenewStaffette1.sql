INSERT INTO MeetingAtleti (
  CodiceAtleta, Atleta, Sesso, AnnoNascita,
  CodSocietà, Cognome, Nome, CodiceRegione
)
SELECT
  qryAtletiOnLineNewStaffette1.CodiceAtleta,
  qryAtletiOnLineNewStaffette1.Atleta,
  qryAtletiOnLineNewStaffette1.Sesso,
  qryAtletiOnLineNewStaffette1.Anno,
  qryAtletiOnLineNewStaffette1.CodSocietà,
  qryAtletiOnLineNewStaffette1.Cognome,
  qryAtletiOnLineNewStaffette1.Nome,
  qryAtletiOnLineNewStaffette1.CodiceRegione
FROM
  qryAtletiOnLineNewStaffette1
  LEFT JOIN MeetingAtleti ON qryAtletiOnLineNewStaffette1.CodiceAtleta = MeetingAtleti.CodiceAtleta
WHERE
  (
    (
      (MeetingAtleti.CodiceAtleta) Is Null
    )
  );
