INSERT INTO Coefficienti (
  IdgaraLocalità, Categoria, Sesso,
  Numero, Coefficiente
)
SELECT
  Combinata.IdCombinata,
  Categorie.Categoria,
  MeetingAtleti.Sesso,
  Count(MeetingAtleti.CodiceAtleta) AS Numero,
  Int([Numero] / 5) * 0.1 + 1 AS Coefficiente
FROM
  (
    Categorie
    INNER JOIN MeetingAtleti ON (
      Categorie.AnnoNascita = MeetingAtleti.AnnoNascita
    )
    AND (
      Categorie.Sesso = MeetingAtleti.Sesso
    )
    AND (
      Categorie.TipoAtleta = MeetingAtleti.TipoAtleta
    )
  )
  INNER JOIN (
    Località
    INNER JOIN Combinata ON Località.IdLocalità = Combinata.IdLocalità
  ) ON MeetingAtleti.CodiceAtleta = Combinata.CodiceAtleta
WHERE
  (
    (
      (Località.IdLocalità) = [forms]![impostalocalitàMeeting]![CercaLocalità]
    )
  )
GROUP BY
  Combinata.IdCombinata,
  Categorie.Categoria,
  MeetingAtleti.Sesso;
