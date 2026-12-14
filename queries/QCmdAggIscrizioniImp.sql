UPDATE
  Località
  INNER JOIN (
    MeetingIscrizioni
    INNER JOIN QIscrizioniDaImp ON (
      [MeetingIscrizioni].[CodiceAtleta] = [QIscrizioniDaImp].[CodiceAtleta]
    )
    AND (
      [MeetingIscrizioni].[IdGaraLocalità] = [QIscrizioniDaImp].[IdGaraLocalità]
    )
  ) ON [Località].[IdLocalità] = [QIscrizioniDaImp].[IdLocalità]
SET
  MeetingIscrizioni.OreG = [QIscrizioniDaImp]![OreG],
  MeetingIscrizioni.MinG = [QIscrizioniDaImp]![MinG],
  MeetingIscrizioni.SecG = [QIscrizioniDaImp]![SecG],
  MeetingIscrizioni.CentG = [QIscrizioniDaImp]![CentG],
  MeetingIscrizioni.TempoGara = [QIscrizioniDaImp]![TempoGara],
  MeetingIscrizioni.Piazzamento = [QIscrizioniDaImp]![Piazzamento],
  MeetingIscrizioni.Punteggio = [QIscrizioniDaImp]![Punteggio],
  MeetingIscrizioni.EsitoGara = [QIscrizioniDaImp]![EsitoGara],
  MeetingIscrizioni.GaraAustraliana = [QIscrizioniDaImp]![GaraAustraliana],
  MeetingIscrizioni.PuntiTab = [QIscrizioniDaImp]![PuntiTab],
  MeetingIscrizioni.GaraValida = [QIscrizioniDaImp]![GaraValida]
WHERE
  (
    (
      ([QIscrizioniDaImp].[EsitoGara]) <> 4
    )
    And (
      ([Località].[IdLocalità]) = [Forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
  );
