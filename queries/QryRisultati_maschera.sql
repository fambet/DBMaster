SELECT
  GareLocalità.IdGaraLocalità,
  GareLocalità.Turno,
  MeetingIscrizioni.Primato,
  Regioni.Nazione,
  GareLocalità.Id,
  MeetingIscrizioni.Punteggio2,
  MeetingIscrizioni.PuntiTab,
  MeetingIscrizioni.PiazzAss,
  Categorie.Categoria,
  GareLocalità.FlagPunteggio,
  [Min] * 60 + [Sec] + [Cent] / 100 AS TempoIscrizione,
  Località.TipoPunteggio,
  MeetingIscrizioni.CodiceAtleta,
  MeetingAtleti.Atleta,
  Vasca.IdVasca,
  DescCategorie.DescCategoria,
  MeetingAtleti.Sesso,
  IIf(
    [DescSesso]![Desc] = "Mista", [DescSesso_1]![Desc],
    [DescSesso]![Desc]
  ) AS DescSesso,
  Società.Società,
  GareLocalità.IdGara,
  Distanze.Descrizione AS DescGara,
  MeetingIscrizioni.EsitoGara,
  DescrizioneValidità.Sigla,
  MeetingIscrizioni.OreG,
  MeetingIscrizioni.MinG,
  MeetingIscrizioni.SecG,
  MeetingIscrizioni.CentG,
  MeetingAtleti.AnnoNascita,
  MeetingIscrizioni.TempoGara,
  MeetingIscrizioni.Punteggio,
  MeetingIscrizioni.Piazzamento,
  MeetingIscrizioni.PiazzManuale,
  Località.IdLocalità,
  Località.Descrizione AS DescLocalità,
  Località.Località,
  MeetingIscrizioni.Min,
  MeetingIscrizioni.Sec,
  MeetingIscrizioni.Cent,
  DescrizioneValidità.Opzione,
  Format([Min], "00")& "." & Format([Sec], "00")& "." & Format([Cent], "00") AS TempoIscrizioneTxt,
  MeetingIscrizioni.GaraAustraliana,
  MeetingIscritti.FuoriGara,
  MeetingIscrizioni.Registrazione,
  MeetingIscrizioni.SerieCrono AS Batteria,
  MeetingIscrizioni.Corsia,
  MeetingIscrizioni.GaraValida,
  MeetingIscrizioni.PrimatoCat,
  IIf(
    [Primato] > 0
    And [Primato] < 10,
    [SiglaPrimato] & " (M" & [PrimatoCat] & ")",
    IIf(
      [Primato] > 9, [SiglaPrimato] & [GareLocalità]![IdVasca],
      ""
    )
  ) AS DescPrimatoTxt,
  MeetingIscrizioni.PrimatoPrec,
  MeetingAtleti.Veterano,
  MeetingIscrizioni.PiazzamentoVeterani,
  Località.TipoCampionato,
  MeetingIscrizioni.FlagPunti,
  Regioni.Europea,
  Regioni.Straniera,
  MeetingIscrizioni.IdRecord,
  MeetingIscrizioni.GaraAssente,
  MeetingIscrizioni.PiazzamentoRegione,
  MeetingAtleti.TipoAtleta,
  MeetingIscrizioni.EsitoGara,
  GareLocalità.TipoCrono,
  MeetingIscrizioni.CodiceSqualifica,
  MeetingIscrizioni.NotaSqualifica,
  MeetingIscrizioni.SqualificaDalNumPassaggio,
  MeetingIscrizioni.OraGara,
  MeetingIscrizioni.PuntiJolly
FROM
  Vasca
  INNER JOIN (
    (
      Società
      INNER JOIN Regioni ON Società.Regione = Regioni.Codice
    )
    INNER JOIN (
      (
        (
          DescCategorie
          INNER JOIN (
            Categorie
            INNER JOIN (
              MeetingAtleti
              INNER JOIN DescSesso AS DescSesso_1 ON MeetingAtleti.Sesso = DescSesso_1.Sesso
            ) ON (
              Categorie.AnnoNascita = MeetingAtleti.AnnoNascita
            )
            AND (
              Categorie.Sesso = MeetingAtleti.Sesso
            )
            AND (
              Categorie.TipoAtleta = MeetingAtleti.TipoAtleta
            )
          ) ON DescCategorie.Categoria = Categorie.Categoria
        )
        INNER JOIN MeetingIscritti ON MeetingAtleti.CodiceAtleta = MeetingIscritti.CodiceAtleta
      )
      INNER JOIN (
        (
          Località
          INNER JOIN LocalitàTurni ON Località.IdLocalità = LocalitàTurni.IdLocalità
        )
        INNER JOIN (
          Distanze
          INNER JOIN (
            (
              DescSesso
              INNER JOIN GareLocalità ON DescSesso.Sesso = GareLocalità.Sesso
            )
            INNER JOIN (
              DescrizioneValidità
              INNER JOIN (
                MeetingIscrizioni
                LEFT JOIN TipoPrimati ON MeetingIscrizioni.Primato = TipoPrimati.IdPrimato
              ) ON DescrizioneValidità.Opzione = MeetingIscrizioni.EsitoGara
            ) ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
          ) ON Distanze.IdGara = GareLocalità.IdGara
        ) ON (
          LocalitàTurni.Turno = GareLocalità.Turno
        )
        AND (
          LocalitàTurni.IdLocalità = GareLocalità.IdLocalità
        )
      ) ON (
        MeetingIscritti.IdLocalità = MeetingIscrizioni.IdLocalità
      )
      AND (
        MeetingIscritti.CodiceAtleta = MeetingIscrizioni.CodiceAtleta
      )
    ) ON Società.CodSocietà = MeetingAtleti.CodSocietà
  ) ON Vasca.IdVasca = GareLocalità.IdVasca
WHERE
  (
    (
      (MeetingIscritti.IdLocalità) = [Forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
  )
ORDER BY
  MeetingIscrizioni.SerieCrono,
  MeetingIscrizioni.Corsia;
