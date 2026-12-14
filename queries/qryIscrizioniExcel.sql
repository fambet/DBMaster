PARAMETERS [forms]![ImpostaLocalitàMeeting]![CercaLocalità] Long,
[forms]![MeetingIscrizioni]![CodSocietà] Text (255);
TRANSFORM
  Max(
    MeetingIscrizioni.TempoIscrizione
  ) AS MaxDiTempoIscrizione
SELECT
  DescCategorie.Ordinamento,
  DescCategorie.DescCategoria AS Categoria,
  MeetingAtleti.Sesso,
  MeetingAtleti.CodiceAtleta,
  MeetingAtleti.Atleta,
  MeetingAtleti.AnnoNascita AS Anno,
  Count(
    MeetingIscrizioni.TempoIscrizione
  ) AS NumGare
FROM
  DescCategorie
  INNER JOIN (
    GareLocalità
    INNER JOIN (
      (
        MeetingAtleti
        INNER JOIN MeetingIscrizioni ON MeetingAtleti.CodiceAtleta = MeetingIscrizioni.CodiceAtleta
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
    ) ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
  ) ON DescCategorie.Categoria = Categorie.Categoria
WHERE
  (
    (
      (GareLocalità.IdLocalità) = [forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
    AND (
      (MeetingAtleti.CodSocietà) = [forms]![MeetingIscrizioni]![CodSocietà]
    )
  )
GROUP BY
  DescCategorie.Ordinamento,
  DescCategorie.DescCategoria,
  MeetingAtleti.Sesso,
  MeetingAtleti.CodiceAtleta,
  MeetingAtleti.Atleta,
  MeetingAtleti.AnnoNascita
ORDER BY
  MeetingAtleti.Sesso,
  MeetingAtleti.Atleta
PIVOT
  GareLocalità.IdGara;
