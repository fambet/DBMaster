SELECT
  MeetingAtleti_3.Atleta,
  StaffetteNomi.Atleta4,
  MeetingAtleti_1.Atleta,
  StaffetteNomi.Atleta2,
  MeetingAtleti_2.Atleta,
  StaffetteNomi.Atleta3,
  StaffetteNomi.CodiceAtleta1,
  StaffetteNomi.CodiceAtleta2,
  StaffetteNomi.CodiceAtleta3,
  StaffetteNomi.CodiceAtleta4,
  StaffetteNomi.Categoria1,
  StaffetteNomi.Categoria2,
  StaffetteNomi.Categoria3,
  StaffetteNomi.categoria4
FROM
  (
    (
      (
        (
          (
            (
              (
                (
                  StaffetteNomi
                  LEFT JOIN MeetingAtleti ON (
                    StaffetteNomi.Atleta1 = MeetingAtleti.Atleta
                  )
                  AND (
                    StaffetteNomi.CodSocietà = MeetingAtleti.CodSocietà
                  )
                )
                INNER JOIN MeetingAtleti AS MeetingAtleti_1 ON (
                  StaffetteNomi.Atleta2 = MeetingAtleti_1.Atleta
                )
                AND (
                  StaffetteNomi.CodSocietà = MeetingAtleti_1.CodSocietà
                )
              )
              LEFT JOIN MeetingAtleti AS MeetingAtleti_2 ON (
                StaffetteNomi.Atleta3 = MeetingAtleti_2.Atleta
              )
              AND (
                StaffetteNomi.CodSocietà = MeetingAtleti_2.CodSocietà
              )
            )
            LEFT JOIN MeetingAtleti AS MeetingAtleti_3 ON (
              StaffetteNomi.Atleta4 = MeetingAtleti_3.Atleta
            )
            AND (
              StaffetteNomi.CodSocietà = MeetingAtleti_3.CodSocietà
            )
          )
          LEFT JOIN Società ON StaffetteNomi.Societa = Società.Società
        )
        LEFT JOIN Categorie ON (
          MeetingAtleti.Sesso = Categorie.Sesso
        )
        AND (
          MeetingAtleti.AnnoNascita = Categorie.AnnoNascita
        )
        AND (
          MeetingAtleti.TipoAtleta = Categorie.TipoAtleta
        )
      )
      LEFT JOIN Categorie AS Categorie_1 ON (
        MeetingAtleti_1.Sesso = Categorie_1.Sesso
      )
      AND (
        MeetingAtleti_1.AnnoNascita = Categorie_1.AnnoNascita
      )
      AND (
        MeetingAtleti_1.TipoAtleta = Categorie_1.TipoAtleta
      )
    )
    LEFT JOIN Categorie AS Categorie_2 ON (
      MeetingAtleti_2.Sesso = Categorie_2.Sesso
    )
    AND (
      MeetingAtleti_2.AnnoNascita = Categorie_2.AnnoNascita
    )
    AND (
      MeetingAtleti_2.TipoAtleta = Categorie_2.TipoAtleta
    )
  )
  LEFT JOIN Categorie AS Categorie_3 ON (
    MeetingAtleti_3.Sesso = Categorie_3.Sesso
  )
  AND (
    MeetingAtleti_3.AnnoNascita = Categorie_3.AnnoNascita
  )
  AND (
    MeetingAtleti_3.TipoAtleta = Categorie_3.TipoAtleta
  );
