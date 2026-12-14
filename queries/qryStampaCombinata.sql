TRANSFORM
  Max(
    qryRiepilogoGareCombinataAtleta.ValoreGara
  ) AS MaxDiValoreGara
SELECT
  MeetingAtleti.TipoAtleta,
  Combinata.CodiceAtleta,
  MeetingAtleti.Atleta,
  DescCategorie.Ordinamento,
  Categorie.Categoria,
  DescCategorie.DescCategoria,
  MeetingAtleti.Sesso,
  Società.Società,
  Società.CodSocietà,
  Combinata.IdCombinata,
  DescIdCombinata.DescIdCombinata AS DescGara,
  Format(
    (
      [TempoCombinata] - Int([TempoCombinata])
    ) * 100,
    "00"
  ) AS CentG1,
  Categorie.AnnoNascita,
  Combinata.TempoCombinata AS TempoGara,
  IIf(
    [PunteggioCombinata] > 0,
    Format([PunteggioCombinata], "Fixed"),
    ""
  ) AS PunteggioTxt,
  [MeetingAtleti]![AnnoNascita] AS AnnoN,
  Combinata.ClCombinata AS Piazzamento,
  Combinata.ClAssolutaCombinata AS PiazzamentoAssoluto,
  Combinata.IdLocalità,
  Località.Località,
  [Località]![Descrizione] AS DescLocalità,
  [DescIdCombinata]![DescIdCombinata] & " " & [DescSesso]![Desc] AS GaraTxtRisultati,
  Società.Regione,
  Format(
    Int([TempoCombinata] / 3600),
    "0"
  ) AS OreG1,
  Format(
    Int(
      ([tempoCombinata] - [oreg1] * 3600) / 60
    ),
    "00"
  ) AS MinG1,
  Format(
    Int(
      [TempoCombinata] - [oreg1] * 3600 - [ming1] * 60
    ),
    "00"
  ) AS SecG1,
  IIf(
    [TempoCombinata] >= 3600, [OreG1] & " " & [MinG1] & " " & [SecG1] & " " & [CentG1],
    [MinG1] & " " & [SecG1] & " " & [CentG1]
  ) AS TempoGaraTxt
FROM
  Società
  INNER JOIN (
    (
      (
        DescSesso
        INNER JOIN (
          DescCategorie
          INNER JOIN (
            MeetingAtleti
            INNER JOIN Categorie ON (
              Categorie.Sesso = MeetingAtleti.Sesso
            )
            AND (
              Categorie.TipoAtleta = MeetingAtleti.TipoAtleta
            )
            AND (
              MeetingAtleti.AnnoNascita = Categorie.AnnoNascita
            )
          ) ON DescCategorie.Categoria = Categorie.Categoria
        ) ON DescSesso.Sesso = MeetingAtleti.Sesso
      )
      INNER JOIN (
        Località
        INNER JOIN (
          (
            ProgrammaGare
            INNER JOIN (
              (
                Combinata
                INNER JOIN DescIdCombinata ON (
                  Combinata.IdCombinata = DescIdCombinata.IdCombinata
                )
                AND (
                  Combinata.IdLocalità = DescIdCombinata.IdLocalità
                )
              )
              INNER JOIN qryRiepilogoGareCombinataAtleta ON (
                Combinata.IdCombinata = qryRiepilogoGareCombinataAtleta.IdCombinata
              )
              AND (
                Combinata.CodiceAtleta = qryRiepilogoGareCombinataAtleta.CodiceAtleta
              )
              AND (
                Combinata.IdLocalità = qryRiepilogoGareCombinataAtleta.IdLocalità
              )
            ) ON ProgrammaGare.IdGara = qryRiepilogoGareCombinataAtleta.IdGara
          )
          INNER JOIN NumGaraCombinata ON qryRiepilogoGareCombinataAtleta.IdGara = NumGaraCombinata.IdGara
        ) ON Località.IdLocalità = Combinata.IdLocalità
      ) ON MeetingAtleti.CodiceAtleta = Combinata.CodiceAtleta
    )
    INNER JOIN MeetingIscritti ON MeetingAtleti.CodiceAtleta = MeetingIscritti.CodiceAtleta
  ) ON Società.CodSocietà = MeetingAtleti.CodSocietà
WHERE
  (
    (
      (Società.CodRegSocietà) = IIf(
        [Località]![TipoCampionato] <> 1,
        [Società]![CodRegSocietà],
        DLookUp("Regione", "ParametriLoc")
      )
    )
  )
GROUP BY
  MeetingAtleti.TipoAtleta,
  Combinata.CodiceAtleta,
  MeetingAtleti.Atleta,
  DescCategorie.Ordinamento,
  Categorie.Categoria,
  DescCategorie.DescCategoria,
  MeetingAtleti.Sesso,
  Società.Società,
  Società.CodSocietà,
  Combinata.IdCombinata,
  DescIdCombinata.DescIdCombinata,
  Format(
    (
      [TempoCombinata] - Int([TempoCombinata])
    ) * 100,
    "00"
  ),
  Categorie.AnnoNascita,
  Combinata.TempoCombinata,
  IIf(
    [PunteggioCombinata] > 0,
    Format([PunteggioCombinata], "Fixed"),
    ""
  ),
  [MeetingAtleti]![AnnoNascita],
  Combinata.ClCombinata,
  Combinata.ClAssolutaCombinata,
  Combinata.IdLocalità,
  Località.Località,
  [Località]![Descrizione],
  [DescIdCombinata]![DescIdCombinata] & " " & [DescSesso]![Desc],
  Società.Regione
PIVOT
  NumGaraCombinata.NumGaraCombinata;
