UPDATE
  (
    (
      (
        MeetingAtleti
        INNER JOIN MeetingIscrizioni ON MeetingAtleti.CodiceAtleta = MeetingIscrizioni.CodiceAtleta
      )
      INNER JOIN Categorie ON (
        MeetingAtleti.AnnoNascita = Categorie.AnnoNascita
      )
      AND (
        Categorie.TipoAtleta = MeetingAtleti.TipoAtleta
      )
      AND (
        Categorie.Sesso = MeetingAtleti.Sesso
      )
    )
    INNER JOIN Coefficienti ON (
      Categorie.Categoria = Coefficienti.Categoria
    )
    AND (
      Coefficienti.IdgaraLocalità = MeetingIscrizioni.IdGaraLocalità
    )
  )
  INNER JOIN StampaRisultati ON MeetingIscrizioni.IdGaraLocalità = StampaRisultati.IdGaraLocalità
SET
  MeetingIscrizioni.Punteggio = Format(
    [MeetingIscrizioni]![Punteggio] * [Coefficienti]![Coefficiente],
    "Fixed"
  )
WHERE
  (
    (
      (MeetingIscrizioni.IdLocalità) = [Forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
    AND (
      (MeetingIscrizioni.TempoGara) > 0
    )
    AND (
      (MeetingAtleti.TipoAtleta) = "m"
    )
    AND (
      (Coefficienti.Sesso) = "z"
    )
    AND (
      (Categorie.Sesso) = "F"
    )
  );
