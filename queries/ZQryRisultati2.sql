SELECT
  MeetingIscrizioni.IdGaraLocalità,
  MeetingAtleti.TipoAtleta,
  MeetingAtleti.Sesso,
  Categorie.Categoria,
  [Categorie]![ClassificaPerAnno] AS RaggruppamentoClassifica,
  MeetingIscrizioni.TempoGara,
  MeetingIscrizioni.Piazzamento,
  MeetingIscrizioni.PiazzManuale,
  Categorie.TipoAtleta,
  Categorie.AnnoNascita,
  Località.IdLocalità
FROM
  Società
  INNER JOIN (
    MeetingIscritti
    INNER JOIN (
      (
        Località
        INNER JOIN GareLocalità ON Località.IdLocalità = GareLocalità.IdLocalità
      )
      INNER JOIN (
        (
          Categorie
          INNER JOIN MeetingAtleti ON (
            Categorie.TipoAtleta = MeetingAtleti.TipoAtleta
          )
          AND (
            Categorie.Sesso = MeetingAtleti.Sesso
          )
          AND (
            Categorie.AnnoNascita = MeetingAtleti.AnnoNascita
          )
        )
        INNER JOIN MeetingIscrizioni ON MeetingAtleti.CodiceAtleta = MeetingIscrizioni.CodiceAtleta
      ) ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
    ) ON (
      MeetingIscritti.CodiceAtleta = MeetingIscrizioni.CodiceAtleta
    )
    AND (
      MeetingIscritti.IdLocalità = MeetingIscrizioni.IdLocalità
    )
  ) ON Società.CodSocietà = MeetingAtleti.CodSocietà
WHERE
  (
    (
      (
        MeetingIscrizioni.IdGaraLocalità
      ) = [GaraImp]
    )
    AND (
      (Località.IdLocalità) = [forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
    AND (
      (MeetingIscrizioni.EsitoGara) = 1
    )
    AND (
      (MeetingIscrizioni.GaraValida) = Yes
    )
    AND (
      (MeetingIscritti.FuoriGara) = No
    )
    AND (
      (Società.CodRegSocietà) = IIf(
        [Località]![TipoCampionato] <> 1,
        [Società]![CodRegSocietà],
        DLookUp("Regione", "ParametriLoc")
      )
    )
  )
ORDER BY
  MeetingAtleti.TipoAtleta,
  MeetingAtleti.Sesso,
  Categorie.Categoria,
  [Categorie]![ClassificaPerAnno],
  MeetingIscrizioni.TempoGara;
