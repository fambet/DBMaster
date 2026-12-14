UPDATE
  (
    MeetingAtleti
    INNER JOIN Categorie ON MeetingAtleti.AnnoNascita = Categorie.AnnoNascita
  )
  INNER JOIN (
    Località
    INNER JOIN (
      Combinata
      INNER JOIN Punteggi ON (
        Combinata.IdLocalità = Punteggi.IdLocalità
      )
      AND (
        Combinata.ClCombinata = Punteggi.Graduatoria
      )
    ) ON Località.IdLocalità = Combinata.IdLocalità
  ) ON MeetingAtleti.CodiceAtleta = Combinata.CodiceAtleta
SET
  Combinata.PunteggioCombinata = IIf(
    [Località]![PuntiCombinataComePunti],
    IIf(
      [MeetingAtleti]![TipoAtleta] = "M",
      [Punteggi]![Punteggio], [Punteggi]![Punteggio2]
    ),
    [Punteggi]![PuntiCombinata]
  )
WHERE
  (
    (
      (Combinata.IdLocalità) = [Forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
    AND (
      (Categorie.Categoria) Is Not Null
    )
  );
