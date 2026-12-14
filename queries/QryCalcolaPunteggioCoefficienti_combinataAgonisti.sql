UPDATE
  Località
  INNER JOIN (
    (
      (
        MeetingAtleti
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
        MeetingAtleti.Sesso = Coefficienti.Sesso
      )
    )
    INNER JOIN Combinata ON (
      Coefficienti.IdgaraLocalità = Combinata.IdCombinata
    )
    AND (
      MeetingAtleti.CodiceAtleta = Combinata.CodiceAtleta
    )
  ) ON Località.IdLocalità = Combinata.IdLocalità
SET
  Combinata.PunteggioCombinata = Format(
    [Combinata]![PunteggioCombinata] * [Coefficienti]![Coefficiente2],
    "Fixed"
  )
WHERE
  (
    (
      (Località.IdLocalità) = [Forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
    AND (
      (MeetingAtleti.TipoAtleta) = "a"
    )
  );
