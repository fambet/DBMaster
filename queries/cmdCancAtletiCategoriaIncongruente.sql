DELETE MeetingAtleti.*,
MeetingAtleti.CodiceAtleta,
Categorie.TipoAtleta,
Categorie.Sesso,
Categorie.AnnoNascita
FROM
  MeetingAtleti
  LEFT JOIN Categorie ON (
    MeetingAtleti.Sesso = Categorie.Sesso
  )
  AND (
    MeetingAtleti.TipoAtleta = Categorie.TipoAtleta
  )
  AND (
    MeetingAtleti.AnnoNascita = Categorie.AnnoNascita
  )
WHERE
  (
    (
      (MeetingAtleti.CodiceAtleta) <> DLookUp("CodiceFittizio", "DimCodici")
    )
    AND (
      (Categorie.TipoAtleta) Is Null
    )
    AND (
      (Categorie.Sesso) Is Null
    )
    AND (
      (Categorie.AnnoNascita) Is Null
    )
  );
