INSERT INTO MeetingAtleti (
  CodiceAtleta, Atleta, Sesso, AnnoNascita,
  CodSocietà, Cognome, Nome, CodiceRegione
)
SELECT
  qryAtletiOnLineNewStaffette4.CodiceAtleta,
  qryAtletiOnLineNewStaffette4.Atleta,
  qryAtletiOnLineNewStaffette4.Sesso,
  qryAtletiOnLineNewStaffette4.Anno,
  qryAtletiOnLineNewStaffette4.CodSocietà,
  qryAtletiOnLineNewStaffette4.Cognome,
  qryAtletiOnLineNewStaffette4.Nome,
  qryAtletiOnLineNewStaffette4.CodiceRegione
FROM
  qryAtletiOnLineNewStaffette4
  LEFT JOIN MeetingAtleti ON qryAtletiOnLineNewStaffette4.CodiceAtleta = MeetingAtleti.CodiceAtleta
WHERE
  (
    (
      (MeetingAtleti.CodiceAtleta) Is Null
    )
  );
