UPDATE
  (
    StaffetteNomi
    INNER JOIN MeetingAtleti ON (
      StaffetteNomi.Atleta1 = MeetingAtleti.Atleta
    )
    AND (
      MeetingAtleti.CodSocietà = StaffetteNomi.CodSocietà
    )
  )
  INNER JOIN Categorie ON (
    MeetingAtleti.Sesso = Categorie.Sesso
  )
  AND (
    MeetingAtleti.AnnoNascita = Categorie.AnnoNascita
  )
  AND (
    MeetingAtleti.TipoAtleta = Categorie.TipoAtleta
  )
SET
  StaffetteNomi.CodiceAtleta1 = [MeetingAtleti]![CodiceAtleta],
  StaffetteNomi.Categoria1 = [categorie]![Categoria];
