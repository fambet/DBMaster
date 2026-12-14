UPDATE
  (
    (
      (
        (
          (
            (
              (
                (
                  StaffetteNomi
                  INNER JOIN MeetingAtleti ON (
                    StaffetteNomi.Atleta1 = MeetingAtleti.Atleta
                  )
                  AND (
                    MeetingAtleti.CodSocietà = StaffetteNomi.CodSocietà
                  )
                )
                INNER JOIN MeetingAtleti AS MeetingAtleti_1 ON (
                  StaffetteNomi.Atleta2 = MeetingAtleti_1.Atleta
                )
                AND (
                  StaffetteNomi.CodSocietà = MeetingAtleti_1.CodSocietà
                )
              )
              INNER JOIN MeetingAtleti AS MeetingAtleti_2 ON (
                StaffetteNomi.Atleta3 = MeetingAtleti_2.Atleta
              )
              AND (
                StaffetteNomi.CodSocietà = MeetingAtleti_2.CodSocietà
              )
            )
            INNER JOIN MeetingAtleti AS MeetingAtleti_3 ON (
              StaffetteNomi.Atleta4 = MeetingAtleti_3.Atleta
            )
            AND (
              StaffetteNomi.CodSocietà = MeetingAtleti_3.CodSocietà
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
        )
        INNER JOIN Categorie AS Categorie_1 ON (
          MeetingAtleti_1.Sesso = Categorie_1.Sesso
        )
        AND (
          MeetingAtleti_1.AnnoNascita = Categorie_1.AnnoNascita
        )
        AND (
          MeetingAtleti_1.TipoAtleta = Categorie_1.TipoAtleta
        )
      )
      INNER JOIN Categorie AS Categorie_2 ON (
        MeetingAtleti_2.Sesso = Categorie_2.Sesso
      )
      AND (
        MeetingAtleti_2.AnnoNascita = Categorie_2.AnnoNascita
      )
      AND (
        MeetingAtleti_2.TipoAtleta = Categorie_2.TipoAtleta
      )
    )
    INNER JOIN Categorie AS Categorie_3 ON (
      MeetingAtleti_3.Sesso = Categorie_3.Sesso
    )
    AND (
      MeetingAtleti_3.AnnoNascita = Categorie_3.AnnoNascita
    )
    AND (
      MeetingAtleti_3.TipoAtleta = Categorie_3.TipoAtleta
    )
  )
  INNER JOIN Società ON StaffetteNomi.Societa = Società.DescRicevuta
SET
  StaffetteNomi.CodiceAtleta1 = [MeetingAtleti]![CodiceAtleta],
  StaffetteNomi.CodiceAtleta2 = [MeetingAtleti_1]![CodiceAtleta],
  StaffetteNomi.CodiceAtleta3 = [MeetingAtleti_2]![CodiceAtleta],
  StaffetteNomi.CodiceAtleta4 = [MeetingAtleti_3]![CodiceAtleta],
  StaffetteNomi.Categoria1 = Left([categorie]![Categoria], 2),
  StaffetteNomi.Categoria2 = Left([Categorie_2]![Categoria], 2),
  StaffetteNomi.Categoria3 = Left([Categorie_2]![Categoria], 2),
  StaffetteNomi.categoria4 = Left([categorie_3]![Categoria], 2);
