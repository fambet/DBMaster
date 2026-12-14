INSERT INTO ClassificaStagionale (
  DescCampionato, IdFascia, DescFascia,
  CodSocietà, Società, Punteggio, PunteggioGare,
  NumAtleti, Oro, Argento, Bronzo
)
SELECT
  TipoCampionato.DescCampionato,
  Società.IdFascia,
  Fasce.DescFascia,
  Società.CodSocietà,
  Società.Società,
  Sum(
    Format(
      [MeetingIscrizioni].[PuntiTab],
      "#.00"
    )
  ) AS Punteggio,
  Sum(
    Format(
      [MeetingIscrizioni].[PuntiTab],
      "#.00"
    )
  ) AS PunteggioGare,
  AtletiSocietàCoppaToscana.Atleti,
  Sum(
    IIf(
      [MeetingIscrizioni].[Piazzamento] = 1,
      1, 0
    )
  ) AS Oro,
  Sum(
    IIf(
      [MeetingIscrizioni].[Piazzamento] = 2,
      1, 0
    )
  ) AS Argento,
  Sum(
    IIf(
      [MeetingIscrizioni].[Piazzamento] = 3,
      1, 0
    )
  ) AS Bronzo
FROM
  (
    (
      Società
      LEFT JOIN Fasce ON Società.IdFascia = Fasce.IdFascia
    )
    INNER JOIN AtletiSocietàCoppaToscana ON Società.CodSocietà = AtletiSocietàCoppaToscana.CodSocietà
  )
  INNER JOIN (
    (
      (
        Località
        INNER JOIN GareLocalità ON Località.IdLocalità = GareLocalità.IdLocalità
      )
      INNER JOIN TipoCampionato ON Località.TipoCampionato = TipoCampionato.TipoCampionato
    )
    INNER JOIN (
      MeetingIscrizioni
      INNER JOIN MeetingAtleti ON MeetingIscrizioni.CodiceAtleta = MeetingAtleti.CodiceAtleta
    ) ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
  ) ON Società.CodSocietà = MeetingAtleti.CodSocietà
WHERE
  (
    (
      (GareLocalità.IdGara) = "50do"
      Or (GareLocalità.IdGara) = "50sl"
      Or (GareLocalità.IdGara) = "50ra"
      Or (GareLocalità.IdGara) = "50fa"
    )
    AND (
      (MeetingIscrizioni.EsitoGara) = 1
    )
    AND (
      (MeetingAtleti.TipoAtleta) = "m"
    )
    AND (
      (
        MeetingIscrizioni.PuntiValidiClSocietà
      ) = True
    )
    AND (
      (TipoCampionato.TipoCampionato) = 1
    )
  )
GROUP BY
  TipoCampionato.DescCampionato,
  Società.IdFascia,
  Fasce.DescFascia,
  Società.CodSocietà,
  Società.Società,
  AtletiSocietàCoppaToscana.Atleti
ORDER BY
  Società.IdFascia,
  Sum(
    Format(
      [MeetingIscrizioni].[PuntiTab],
      "#.00"
    )
  ) DESC,
  AtletiSocietàCoppaToscana.Atleti,
  Sum(
    IIf(
      [MeetingIscrizioni].[Piazzamento] = 1,
      1, 0
    )
  ) DESC,
  Sum(
    IIf(
      [MeetingIscrizioni].[Piazzamento] = 2,
      1, 0
    )
  ) DESC,
  Sum(
    IIf(
      [MeetingIscrizioni].[Piazzamento] = 3,
      1, 0
    )
  ) DESC;
