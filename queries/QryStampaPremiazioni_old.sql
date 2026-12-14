SELECT
  QryStampaRisultatiPP.*,
  Format(
    [TempiRecordMondiali]![Min], "00\."
  )& Format(
    [TempiRecordMondiali]![Sec], "00\."
  )& Format(
    [TempiRecordMondiali]![Cent], "00"
  ) AS RecordMo,
  Format([TempiRecordEu]![Min], "00\.")& Format([TempiRecordEu]![Sec], "00\.")& Format([TempiRecordEu]![Cent], "00") AS RecordEu,
  Format([TempiRecordIt]![Min], "00\.")& Format([TempiRecordIt]![Sec], "00\.")& Format([TempiRecordIt]![Cent], "00") AS RecordIt,
  Format([TempoBase]![Min], "00\.")& Format([TempoBase]![Sec], "00\.")& Format([TempoBase]![Cent], "00") AS TempoBase,
  Format(
    Int([TempiRecord]![TempoRecord] / 60),
    "00"
  )& " " & Int(
    [TempiRecord]![TempoRecord] Mod 60
  )& " " & - Int(
    (
      [TempiRecord]![Temporecord] - Int([TempiRecord]![Temporecord])
    ) * -100
  )& " - " & [TempiRecordAtleti]![Atleta] & " - (" & [TempiRecordAtleti]![Annorif] & ")" AS RecManif
FROM
  (
    (
      (
        (
          QryStampaRisultatiPP
          LEFT JOIN TempiRecordMondiali ON (
            QryStampaRisultatiPP.Sesso = TempiRecordMondiali.Sesso
          )
          AND (
            QryStampaRisultatiPP.IdGara = TempiRecordMondiali.Gara
          )
          AND (
            QryStampaRisultatiPP.IdVasca = TempiRecordMondiali.IdVasca
          )
          AND (
            QryStampaRisultatiPP.Categoria = TempiRecordMondiali.IdCategoria
          )
        )
        LEFT JOIN TempiRecordEu ON (
          QryStampaRisultatiPP.IdGara = TempiRecordEu.Gara
        )
        AND (
          QryStampaRisultatiPP.Sesso = TempiRecordEu.Sesso
        )
        AND (
          QryStampaRisultatiPP.IdVasca = TempiRecordEu.IdVasca
        )
        AND (
          QryStampaRisultatiPP.Categoria = TempiRecordEu.IdCategoria
        )
      )
      LEFT JOIN TempiRecordIt ON (
        QryStampaRisultatiPP.IdGara = TempiRecordIt.Gara
      )
      AND (
        QryStampaRisultatiPP.Sesso = TempiRecordIt.Sesso
      )
      AND (
        QryStampaRisultatiPP.IdVasca = TempiRecordIt.IdVasca
      )
      AND (
        QryStampaRisultatiPP.Categoria = TempiRecordIt.IdCategoria
      )
    )
    LEFT JOIN TempoBase ON (
      QryStampaRisultatiPP.Sesso = TempoBase.Sesso
    )
    AND (
      QryStampaRisultatiPP.IdGara = TempoBase.Gara
    )
    AND (
      QryStampaRisultatiPP.IdVasca = TempoBase.IdVasca
    )
    AND (
      QryStampaRisultatiPP.Categoria = TempoBase.IdCategoria
    )
  )
  LEFT JOIN (
    TempiRecord
    LEFT JOIN TempiRecordAtleti ON TempiRecord.Idrecord = TempiRecordAtleti.IdRecord
  ) ON QryStampaRisultatiPP.IdRecord = TempiRecord.Idrecord
WHERE
  (
    (
      (
        QryStampaRisultatiPP.Piazzamento
      ) Between 1
      And [Forms]![ImpostaLocalitàMeeting]![NumPremiazioni]
    )
  )
  OR (
    (
      (
        [QryStampaRisultatiPP].[PiazzamentoRegione]
      ) Between 1
      And [Forms]![ImpostaLocalitàMeeting]![NumPremiazioni]
    )
  );
