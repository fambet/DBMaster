UPDATE
  (
    (
      Categorie
      INNER JOIN MeetingAtleti ON (
        Categorie.Sesso = MeetingAtleti.Sesso
      )
      AND (
        Categorie.TipoAtleta = MeetingAtleti.TipoAtleta
      )
      AND (
        Categorie.AnnoNascita = MeetingAtleti.AnnoNascita
      )
    )
    INNER JOIN Combinata ON MeetingAtleti.CodiceAtleta = Combinata.CodiceAtleta
  )
  INNER JOIN MeetingIscritti ON MeetingAtleti.CodiceAtleta = MeetingIscritti.CodiceAtleta
SET
  Combinata.PunteggioCombinata = [PunteggioImp]
WHERE
  (
    (
      (Categorie.Categoria) = [CategoriaImp]
    )
    AND (
      (MeetingAtleti.Sesso) = [SessoImp]
    )
    AND (
      (Combinata.IdCombinata) = [IdImp]
    )
    AND (
      (Combinata.ClCombinata) = [PiazzamentoImp]
    )
    AND (
      (Combinata.IdLocalità) = [IdLocalitaImp]
    )
  );
