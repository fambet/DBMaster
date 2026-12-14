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
    MeetingAtleti.Atleta = StaffetteNomi.Atleta4
  )
SET
  StaffetteNomi.CodiceAtleta4 = [MeetingAtleti]![CodiceAtleta],
  StaffetteNomi.categoria4 = [categorie]![Categoria];
