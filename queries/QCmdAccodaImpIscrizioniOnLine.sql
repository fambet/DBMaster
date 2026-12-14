INSERT INTO ImportaIscrizioni2 (
  CodiceAtleta, Gara, Min, Sec, Cent,
  OreG, MinG, SecG, CentG, TempoGara,
  EsitoGara, Piazzamento, Punteggio,
  GaraAustraliana, PuntiTab, GaraValida,
  Finali, TipoCamp, TempoIscrizione,
  Sesso, Categoria, SessoGaraPFin,
  NumeroCartellino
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
  ImportaIscrizioni.SessoGaraPFin,
  ImportaIscrizioni.NumeroCartellino
FROM
  ImportaIscrizioni
  INNER JOIN (
    Categorie
    INNER JOIN MeetingAtleti ON (
      Categorie.AnnoNascita = MeetingAtleti.AnnoNascita
    )
    AND (
      Categorie.TipoAtleta = MeetingAtleti.TipoAtleta
    )
    AND (
      Categorie.Sesso = MeetingAtleti.Sesso
    )
  ) ON ImportaIscrizioni.CodiceAtleta = MeetingAtleti.CodiceAtleta;
