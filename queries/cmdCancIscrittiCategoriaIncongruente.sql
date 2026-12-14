DELETE MeetingIscritti.*,
MeetingAtleti.CodiceAtleta,
Categorie.TipoAtleta,
Categorie.Sesso,
Categorie.AnnoNascita,
MeetingIscritti.IdLocalità
FROM
  (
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
  )
  INNER JOIN MeetingIscritti ON MeetingAtleti.CodiceAtleta = MeetingIscritti.CodiceAtleta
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
    AND (
      (MeetingIscritti.IdLocalità) = [forms]![ImpostaLocalitàmeeting]![CercaLocalità]
    )
  );
