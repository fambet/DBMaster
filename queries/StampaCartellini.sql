SELECT DISTINCTROW
  GareLocalità.Turno,
  GareLocalità.GaraNum,
  IIf([min] = 0
  And [sec] = 0, 0, 1) AS TempoZero,
  Format([Min], "00")& "." & Format([Sec], "00")& "." & Format([Cent], "00") AS TempoTxt,
  MeetingIscrizioni.TempoIscrizione,
  MeetingAtleti.AnnoNascita,
  MeetingAtleti.Atleta,
  Località.Comitato,
  Località.Località,
  Località.Descrizione,
  LocalitàTurni.DataI,
  Vasca.IdVasca,
  MeetingIscrizioni.Registrazione,
  MeetingIscritti.RecordCartellino,
  MeetingAtleti.CodiceAtleta,
  MeetingAtleti.Sesso,
  MeetingAtleti.CodSocietà,
  Distanze.Descrizione AS DescGara,
  Società.Società AS Denominazione,
  Categorie.Categoria,
  DescCategorie.DescCategoria,
  IIf([Corsia] > 0, [Corsia], "") AS CorsiaTxt,
  IIf(
    [MeetingIscrizioni]![SerieCrono] > 0,
    [MeetingIscrizioni]![SerieCrono],
    ""
  ) AS Batteria,
  MeetingIscrizioni.OrdinePartenza,
  GareLocalità.IdGaraLocalità,
  MeetingIscrizioni.OrdineTempoIscrizione
FROM
  Vasca
  INNER JOIN (
    Società
    INNER JOIN (
      (
        DescCategorie
        INNER JOIN (
          Categorie
          INNER JOIN MeetingAtleti ON (
            Categorie.AnnoNascita = MeetingAtleti.AnnoNascita
          )
          AND (
            Categorie.TipoAtleta = MeetingAtleti.TipoAtleta
          )
          AND (
            Categorie.Sesso = MeetingAtleti.Sesso
          )
        ) ON DescCategorie.Categoria = Categorie.Categoria
      )
      INNER JOIN (
        LocalitàTurni
        INNER JOIN (
          Distanze
          INNER JOIN (
            MeetingIscritti
            INNER JOIN (
              (
                StampaCartelliniSelGara AS StampaCartelliniSelGara_1
                INNER JOIN (
                  GareLocalità
                  INNER JOIN StampaCartelliniSelGara ON GareLocalità.IdGaraLocalità = StampaCartelliniSelGara.IdGaraLocalità
                ) ON StampaCartelliniSelGara_1.IdGaraLocalità = GareLocalità.IdGaraLocalità
              )
              INNER JOIN (
                Località
                INNER JOIN MeetingIscrizioni ON Località.IdLocalità = MeetingIscrizioni.IdLocalità
              ) ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
            ) ON (
              MeetingIscritti.CodiceAtleta = MeetingIscrizioni.CodiceAtleta
            )
            AND (
              MeetingIscritti.IdLocalità = MeetingIscrizioni.IdLocalità
            )
          ) ON Distanze.IdGara = GareLocalità.IdGara
        ) ON (
          LocalitàTurni.IdLocalità = GareLocalità.IdLocalità
        )
        AND (
          LocalitàTurni.Turno = GareLocalità.Turno
        )
      ) ON MeetingAtleti.CodiceAtleta = MeetingIscritti.CodiceAtleta
    ) ON Società.CodSocietà = MeetingAtleti.CodSocietà
  ) ON Vasca.IdVasca = GareLocalità.IdVasca
WHERE
  (
    (
      (
        MeetingIscrizioni.Registrazione
      ) = [Forms]![ImpostaLocalitàmeeting]![Registrazione]
    )
  )
  OR (
    (
      (
        MeetingIscritti.RecordCartellino
      ) Between [Forms]![ImpostaLocalitàMeeting]![StCartellinoPartenza]
      And [Forms]![ImpostaLocalitàMeeting]![StCartellinoFine]
    )
  )
ORDER BY
  MeetingAtleti.Atleta;
