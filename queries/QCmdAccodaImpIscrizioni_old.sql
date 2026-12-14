INSERT INTO ImportaIscrizioni2 (
  CodiceAtleta, Gara, Min, Sec, Cent,
  OreG, MinG, SecG, CentG, TempoGara,
  EsitoGara, Piazzamento, Punteggio,
  GaraAustraliana, PuntiTab, GaraValida,
  Finali, TipoCamp, TempoIscrizione,
  Sesso, Categoria, FlagPunti
)
SELECT
  MeetingAtleti.CodiceAtleta,
  ImportaIscrizioni.Gara,
  ImportaIscrizioni.Min,
  ImportaIscrizioni.Sec,
  ImportaIscrizioni.Cent,
  ImportaIscrizioni.OreG,
  ImportaIscrizioni.MinG,
  ImportaIscrizioni.SecG,
  ImportaIscrizioni.CentG,
  ImportaIscrizioni.TempoGara,
  ImportaIscrizioni.EsitoGara,
  ImportaIscrizioni.Piazzamento,
  ImportaIscrizioni.Punteggio,
  ImportaIscrizioni.GaraAustraliana,
  ImportaIscrizioni.PuntiTab,
  ImportaIscrizioni.GaraValida,
  ImportaIscrizioni.Finali,
  ImportaIscrizioni.TipoCamp,
  Format([Min], "00")& "." & Format([Sec], "00")& "." & Format([Cent], "00") AS TempoIscrizione,
  MeetingAtleti.Sesso,
  Categorie.Categoria,
  ImportaIscrizioni.FlagPunti AS Espr1
FROM
  Categorie
  INNER JOIN (
    ImportaIscrizioni
    INNER JOIN MeetingAtleti ON (
      ImportaIscrizioni.CodSocietà = MeetingAtleti.CodSocietà
    )
    AND (
      ImportaIscrizioni.Atleta = MeetingAtleti.Atleta
    )
    AND (
      ImportaIscrizioni.Sesso = MeetingAtleti.Sesso
    )
    AND (
      ImportaIscrizioni.Anno = MeetingAtleti.AnnoNascita
    )
  ) ON (
    Categorie.AnnoNascita = MeetingAtleti.AnnoNascita
  )
  AND (
    Categorie.TipoAtleta = MeetingAtleti.TipoAtleta
  )
  AND (
    Categorie.Sesso = MeetingAtleti.Sesso
  );
