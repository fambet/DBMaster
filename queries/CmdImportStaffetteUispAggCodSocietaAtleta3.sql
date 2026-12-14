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
    MeetingAtleti.Atleta = StaffetteNomi.Atleta3
  )
SET
  StaffetteNomi.CodiceAtleta3 = [MeetingAtleti]![CodiceAtleta],
  StaffetteNomi.Categoria3 = [categorie]![Categoria];
