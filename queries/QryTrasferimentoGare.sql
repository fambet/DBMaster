SELECT
  DLookUp("Stagione", "Stagione") AS Stagione,
  LocalitàTurni.DataI AS Data,
  Località.Località,
  MeetingAtleti.CodiceAtleta,
  MeetingAtleti.Atleta,
  Format([MeetingAtleti]![Sesso], ">") AS Sesso,
  MeetingAtleti.AnnoNascita AS Anno,
  MeetingAtleti.CodSocietà,
  Format([Società]![Società], ">") AS Società,
  GareLocalità.IdGara AS Gara,
  DescCategorie.Categoria AS Cat_Gara,
  Format(
    Int([TempoGara] / 3600),
    "0"
  ) AS OreG1,
  Format(
    Int(
      ([tempogara] - [oreg1] * 3600) / 60
    ),
    "00"
  ) AS MinG1,
  Format(
    Int(
      [Tempogara] - [oreg] * 3600 - [minG1] * 60
    ),
    "00"
  ) AS SecG1,
  Format(
    (
      [TempoGara] - Int([TempoGara])
    ) * 100,
    "00"
  ) AS CentG1,
  GareLocalità.IdVasca,
  Località.TipoCampionato,
  MeetingIscrizioni.Punteggio,
  MeetingIscrizioni.PuntiTab,
  MeetingIscrizioni.Piazzamento,
  MeetingAtleti.DataNascita AS Data_Nascita
FROM
  Vasca
  INNER JOIN (
    Società
    INNER JOIN (
      LocalitàTurni
      INNER JOIN (
        DescCategorie
        INNER JOIN (
          MeetingIscritti
          INNER JOIN (
            (
              Località
              INNER JOIN GareLocalità ON Località.IdLocalità = GareLocalità.IdLocalità
            )
            INNER JOIN (
              Categorie
              INNER JOIN (
                MeetingAtleti
                INNER JOIN MeetingIscrizioni ON MeetingAtleti.CodiceAtleta = MeetingIscrizioni.CodiceAtleta
              ) ON (
                Categorie.AnnoNascita = MeetingAtleti.AnnoNascita
              )
              AND (
                Categorie.TipoAtleta = MeetingAtleti.TipoAtleta
              )
              AND (
                Categorie.Sesso = MeetingAtleti.Sesso
              )
            ) ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
          ) ON (
            MeetingIscritti.CodiceAtleta = MeetingIscrizioni.CodiceAtleta
          )
          AND (
            MeetingIscritti.IdLocalità = MeetingIscrizioni.IdLocalità
          )
        ) ON DescCategorie.Categoria = Categorie.Categoria
      ) ON (
        LocalitàTurni.IdLocalità = GareLocalità.IdLocalità
      )
      AND (
        LocalitàTurni.Turno = GareLocalità.Turno
      )
    ) ON Società.CodSocietà = MeetingAtleti.CodSocietà
  ) ON Vasca.IdVasca = GareLocalità.IdVasca
WHERE
  (
    (
      (GareLocalità.IdGara) Not Like "austr*"
    )
    AND (
      (MeetingIscrizioni.EsitoGara) = 1
    )
    AND (
      (MeetingIscritti.FuoriGara) = No
    )
    AND (
      (MeetingIscrizioni.GaraValida) = Yes
    )
    AND (
      (Località.IdLocalità) = [Forms]![TrasferisciDatiSuStorico]![Località]
    )
  )
ORDER BY
  GareLocalità.Turno,
  GareLocalità.GaraNum,
  GareLocalità.IdGaraLocalità,
  Categorie.Categoria,
  MeetingIscrizioni.TempoGara;
