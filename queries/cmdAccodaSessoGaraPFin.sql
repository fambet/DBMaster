INSERT INTO SessoGaraPfin (
  IdGaraLocalità, TipoAtleta, Sesso,
  SessogaraPFin
)
SELECT
  MeetingIscrizioni.IdGaraLocalità,
  Categorie.TipoAtleta,
  Categorie.Sesso,
  Max(
    MeetingIscrizioni.SessoGaraPFin
  ) AS SessogaraPFin
FROM
  (
    MeetingIscrizioni
    INNER JOIN MeetingAtleti ON MeetingIscrizioni.CodiceAtleta = MeetingAtleti.CodiceAtleta
  )
  INNER JOIN Categorie ON (
    MeetingAtleti.Sesso = Categorie.Sesso
  )
  AND (
    MeetingAtleti.AnnoNascita = Categorie.AnnoNascita
  )
  AND (
    MeetingAtleti.TipoAtleta = Categorie.TipoAtleta
  )
WHERE
  (
    (
      (MeetingIscrizioni.IdLocalità) = [forms]![LocalitàDati]![IdLocalità]
    )
  )
GROUP BY
  MeetingIscrizioni.IdGaraLocalità,
  Categorie.TipoAtleta,
  Categorie.Sesso;
