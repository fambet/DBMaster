INSERT INTO MeetingAtleti (
  CodiceAtleta, Atleta, Sesso, AnnoNascita,
  CodSocietà, Cognome, Nome, CodiceRegione
)
SELECT
  qryAtletiOnLineNewStaffette3.CodiceAtleta,
  qryAtletiOnLineNewStaffette3.Atleta,
  qryAtletiOnLineNewStaffette3.Sesso,
  qryAtletiOnLineNewStaffette3.Anno,
  qryAtletiOnLineNewStaffette3.CodSocietà,
  qryAtletiOnLineNewStaffette3.Cognome,
  qryAtletiOnLineNewStaffette3.Nome,
  qryAtletiOnLineNewStaffette3.CodiceRegione
FROM
  qryAtletiOnLineNewStaffette3
  LEFT JOIN MeetingAtleti ON qryAtletiOnLineNewStaffette3.CodiceAtleta = MeetingAtleti.CodiceAtleta
WHERE
  (
    (
      (MeetingAtleti.CodiceAtleta) Is Null
    )
  );
