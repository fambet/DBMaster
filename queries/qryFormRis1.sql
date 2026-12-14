SELECT
  MeetingIscrizioni.CodiceAtleta,
  MeetingAtleti.Atleta,
  MeetingAtleti.Sesso,
  MeetingIscritti.Assente,
  MeetingIscrizioni.EsitoGara,
  MeetingIscrizioni.OreG,
  MeetingIscrizioni.MinG,
  MeetingIscrizioni.SecG,
  MeetingIscrizioni.CentG,
  Format(
    Int([TempoGara] / 3600),
    "0"
  ) AS OreG1,
  Format(
    Int(
      ([tempogara] - [oreg1] * 3600) / 60
    ),
    "00"
  ) AS MinG1,
  Format(
    Int(
      [Tempogara] - [oreg1] * 3600 - [ming1] * 60
    ),
    "00"
  ) AS SecG1,
  Format(
    (
      [TempoGara] - Int([TempoGara])
    ) * 100,
    "00"
  ) AS CentG1,
  MeetingAtleti.AnnoNascita,
  MeetingAtleti.CodSocietà,
  MeetingIscrizioni.TempoGara,
  MeetingIscrizioni.Punteggio,
  IIf(
    [Punteggio] > 0,
    Format([Punteggio], "Fisso"),
    ""
  ) AS PunteggioTxt,
  MeetingIscrizioni.Piazzamento,
  MeetingIscrizioni.PiazzManuale,
  MeetingIscrizioni.PiazzAss,
  MeetingIscrizioni.Min,
  MeetingIscrizioni.Sec,
  MeetingIscrizioni.Cent,
  Format([Min], "00")& "." & Format([Sec], "00")& "." & Format([Cent], "00") AS TempoIscrizioneTxt,
  MeetingIscrizioni.GaraAustraliana,
  MeetingIscritti.FuoriGara,
  MeetingIscrizioni.Registrazione,
  MeetingIscrizioni.SerieCrono AS Batteria,
  MeetingIscrizioni.ProgressivoCronologico,
  MeetingIscrizioni.Corsia,
  MeetingIscrizioni.GaraValida,
  MeetingIscrizioni.OrdineTempoIscrizione,
  MeetingIscrizioni.PuntiTab,
  IIf(
    [PuntiTab] > 0,
    CStr(
      Format([PuntiTab], "Fisso")
    ),
    ""
  ) AS PuntiTabTxt,
  MeetingIscrizioni.Primato,
  MeetingIscrizioni.PrimatoCat,
  MeetingIscrizioni.PrimatoPrec,
  MeetingAtleti.Veterano,
  MeetingIscrizioni.FlagPunti,
  MeetingIscrizioni.IdRecord,
  MeetingIscrizioni.TempoIscrizione,
  MeetingIscrizioni.IdGaraLocalità,
  MeetingAtleti.TipoAtleta
FROM
  MeetingAtleti
  INNER JOIN (
    MeetingIscritti
    INNER JOIN MeetingIscrizioni ON (
      MeetingIscritti.CodiceAtleta = MeetingIscrizioni.CodiceAtleta
    )
    AND (
      MeetingIscritti.IdLocalità = MeetingIscrizioni.IdLocalità
    )
  ) ON MeetingAtleti.CodiceAtleta = MeetingIscritti.CodiceAtleta
ORDER BY
  MeetingIscrizioni.SerieCrono,
  MeetingIscrizioni.ProgressivoCronologico,
  MeetingIscrizioni.Corsia,
  MeetingIscrizioni.OrdineTempoIscrizione;
