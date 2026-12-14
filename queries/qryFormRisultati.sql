SELECT
  qryFormRis1.*
FROM
  Vasca
  INNER JOIN (
    (
      Località
      INNER JOIN LocalitàTurni ON Località.IdLocalità = LocalitàTurni.IdLocalità
    )
    INNER JOIN (
      DescCategorie
      INNER JOIN (
        Distanze
        INNER JOIN (
          (
            (
              (
                (
                  TipoPrimati
                  INNER JOIN (
                    (
                      (
                        qryFormRis1
                        INNER JOIN GareLocalità ON qryFormRis1.IdGaraLocalità = GareLocalità.IdGaraLocalità
                      )
                      INNER JOIN Società ON qryFormRis1.CodSocietà = Società.CodSocietà
                    )
                    INNER JOIN Regioni ON Società.Regione = Regioni.Codice
                  ) ON TipoPrimati.IdPrimato = qryFormRis1.Primato
                )
                INNER JOIN DescrizioneValidità ON qryFormRis1.EsitoGara = DescrizioneValidità.Opzione
              )
              INNER JOIN Categorie ON (
                qryFormRis1.AnnoNascita = Categorie.AnnoNascita
              )
              AND (
                Categorie.TipoAtleta = qryFormRis1.TipoAtleta
              )
              AND (
                Categorie.Sesso = qryFormRis1.Sesso
              )
            )
            INNER JOIN DescSesso ON GareLocalità.Sesso = DescSesso.Sesso
          )
          INNER JOIN DescSesso AS DescSesso_1 ON qryFormRis1.Sesso = DescSesso_1.Sesso
        ) ON Distanze.IdGara = GareLocalità.IdGara
      ) ON DescCategorie.Categoria = Categorie.Categoria
    ) ON (
      LocalitàTurni.IdLocalità = GareLocalità.IdLocalità
    )
    AND (
      LocalitàTurni.Turno = GareLocalità.Turno
    )
  ) ON Vasca.IdVasca = GareLocalità.IdVasca;
