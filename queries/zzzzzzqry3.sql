SELECT
  Staffette.CodSocietà AS CodiceAtleta,
  IIf(
    [DescStaffettone] <> "", [descstaffettone],
    "Staffetta"
  ) AS Atleta,
  "" AS Vasca,
  Staffette.CategoriaStaffetta AS Categoria,
  Staffette.CategoriaStaffetta AS CategoriaTxt,
  DescCategorie.DescCategoria,
  Staffette.Sesso,
  DescSesso.Desc AS DescSesso,
  Società.Società,
  IIf(
    [Staffette]![Sesso] = "Z",
    Replace(
      [Distanze]![Descrizione], "Staffetta",
      "Mistaffetta"
    ),
    [Distanze]![Descrizione]
  ) AS DescGara,
  GareLocalità.Turno,
  GareLocalità.GaraNum,
  DescCategorie.DescCategoria AS AnnoNascita,
  Località.Descrizione AS DescLocalità,
  Località.Località,
  Format([Min], "00")& "." & Format([Sec], "00")& "." & Format([Cent], "00") AS TempoIscrizioneTxt,
  IIf(
    [Staffette]![Sesso] = "Z",
    Replace(
      [Distanze]![Descrizione], "Staffetta",
      "Mistaffetta"
    ),
    [Distanze]![Descrizione]
  )& " " & IIf(
    [Staffette]![Sesso] = "Z", "", [DescSesso]
  ) AS GaraTxtProgramma,
  IIf(
    [Località]![Internazionale], "Event " & [GareLocalità]![GaraNum] & " / Turn #" & [GareLocalità]![Turno],
    "Gara " & [GareLocalità]![GaraNum] & " / Turno " & [GareLocalità]![Turno]
  ) AS GaraTurno,
  Staffette.Registrazione,
  [Staffette]![SerieCrono] AS SerieCrono,
  Staffette.OrdineTempoIscrizione AS ProgressivoCronologico,
  Staffette.Corsia,
  Staffette.OrdinePartenza,
  " Serie " & [Staffette]![Serie] & " CRONO " & [Staffette]![SerieCrono] AS DescBatteria,
  -1 AS Staffetta,
  TempiProgressiviCronologicoBatterie.OraMinutiFineCronologico,
  IIf(
    [TempiProgressiviCronologicoBatterie]![SerieCrono] > 1,
    "Inizio: " & Format(
      [TempiProgressiviCronologicoBatterie_1]![OraMinutiFineCronologico],
      "hh\:nn"
    ),
    "Inizio: " & Format(
      [TempiProgressiviCronologicoBatterie]![InizioGare],
      "hh\:nn"
    )
  ) AS InizioBatteria
FROM
  (
    Società
    INNER JOIN (
      LocalitàTurni
      INNER JOIN (
        DescCategorie
        INNER JOIN (
          Distanze
          INNER JOIN (
            DescSesso
            INNER JOIN (
              (
                StampaCartelliniSelGara
                INNER JOIN (
                  Località
                  INNER JOIN GareLocalità ON Località.IdLocalità = GareLocalità.IdLocalità
                ) ON StampaCartelliniSelGara.IdGaraLocalità = GareLocalità.IdGaraLocalità
              )
              INNER JOIN (
                Staffette
                INNER JOIN DescrizioneValidità ON Staffette.EsitoGara = DescrizioneValidità.Opzione
              ) ON GareLocalità.IdGaraLocalità = Staffette.IdGaraLocalità
            ) ON DescSesso.Sesso = Staffette.Sesso
          ) ON Distanze.IdGara = GareLocalità.IdGara
        ) ON DescCategorie.Categoria = Staffette.CategoriaStaffetta
      ) ON (
        LocalitàTurni.IdLocalità = GareLocalità.IdLocalità
      )
      AND (
        LocalitàTurni.Turno = GareLocalità.Turno
      )
    ) ON Società.CodSocietà = Staffette.CodSocietà
  )
  INNER JOIN (
    TempiProgressiviCronologicoBatterie
    LEFT JOIN TempiProgressiviCronologicoBatterie AS TempiProgressiviCronologicoBatterie_1 ON (
      TempiProgressiviCronologicoBatterie.CronoPre = TempiProgressiviCronologicoBatterie_1.SerieCrono
    )
    AND (
      TempiProgressiviCronologicoBatterie.IdGaraLocalità = TempiProgressiviCronologicoBatterie_1.IdGaraLocalità
    )
  ) ON GareLocalità.IdGaraLocalità = TempiProgressiviCronologicoBatterie.IdGaraLocalità
WHERE
  (
    (
      (Località.IdLocalità) = [Forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
    AND (
      (Staffette.GaraAssente) = False
    )
  );
