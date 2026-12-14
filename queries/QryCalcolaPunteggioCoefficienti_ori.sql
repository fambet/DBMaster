UPDATE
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
    Coefficienti.Sesso = Categorie.Sesso
  )
  AND (
    Coefficienti.IdgaraLocalità = MeetingIscrizioni.IdGaraLocalità
  )
SET
  MeetingIscrizioni.Punteggio = Format(
    [MeetingIscrizioni]![Punteggio] * [Coefficienti]![Coefficiente],
    "Fixed"
  ),
  MeetingIscrizioni.Punteggio2 = Format(
    [MeetingIscrizioni]![Punteggio2] * [Coefficienti]![Coefficiente2],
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
  );
