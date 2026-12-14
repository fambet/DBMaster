UPDATE
  (
    MeetingAtleti
    INNER JOIN Categorie ON (
      MeetingAtleti.Sesso = Categorie.Sesso
    )
    AND (
      MeetingAtleti.AnnoNascita = Categorie.AnnoNascita
    )
    AND (
      MeetingAtleti.TipoAtleta = Categorie.TipoAtleta
    )
  )
  INNER JOIN StaffetteNomi ON (
    MeetingAtleti.CodSocietà = StaffetteNomi.CodSocietà
  )
  AND (
    MeetingAtleti.Atleta = StaffetteNomi.Atleta2
  )
SET
  StaffetteNomi.CodiceAtleta2 = [MeetingAtleti]![CodiceAtleta],
  StaffetteNomi.categoria2 = [categorie]![Categoria];
