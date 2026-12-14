INSERT INTO ScartiIM (
  LocalitàTxt, Località, DataManifestazione,
  Società, Atleta, Sesso, AnnoNascita,
  IdGara, TempoIscrizione, TempoGaraTxt
)
SELECT
  [Località] & " - " & [DataManifestazione] AS LocalitàTxt,
  Località.Località,
  Località.DataManifestazione,
  SocietàImp.Società,
  MeetingAtletiImp.Atleta,
  MeetingAtletiImp.Sesso,
  MeetingAtletiImp.AnnoNascita,
  GareLocalitàImp.IdGara,
  MeetingIscrizioniImp.TempoIscrizione,
  IIf(
    [MeetingIscrizioniImp]![TempoGara] > 0,
    IIf(
      [MeetingIscrizioniImp]![TempoGara] >= 3600,
      Format(
        [MeetingIscrizioniImp]![OreG], "0"
      )& " " & Format(
        [MeetingIscrizioniImp]![MinG], "00"
      )& " " & Format(
        [MeetingIscrizioniImp]![SecG], "00"
      )& " " & Format(
        [MeetingIscrizioniImp]![CentG],
        "00"
      ),
      Format(
        [MeetingIscrizioniImp]![MinG], "00"
      )& " " & Format(
        [MeetingIscrizioniImp]![SecG], "00"
      )& " " & Format(
        [MeetingIscrizioniImp]![CentG],
        "00"
      )
    ),
    [DescrizioneValidità]![Descrizione]
  ) AS TempoGaraTxt
FROM
  (
    Località
    INNER JOIN GareLocalitàImp ON Località.IdLocalità = GareLocalitàImp.IdLocalità
  )
  INNER JOIN (
    DescrizioneValidità
    INNER JOIN (
      (
        SocietàImp
        INNER JOIN MeetingAtletiImp ON SocietàImp.CodSocietà = MeetingAtletiImp.CodSocietà
      )
      INNER JOIN (
        MeetingIscrizioniImp
        LEFT JOIN MeetingIscrizioni ON (
          MeetingIscrizioniImp.CodiceAtleta = MeetingIscrizioni.CodiceAtleta
        )
        AND (
          MeetingIscrizioniImp.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
        )
      ) ON MeetingAtletiImp.CodiceAtleta = MeetingIscrizioniImp.CodiceAtleta
    ) ON DescrizioneValidità.Opzione = MeetingIscrizioniImp.EsitoGara
  ) ON GareLocalitàImp.IdGaraLocalità = MeetingIscrizioniImp.IdGaraLocalità
WHERE
  (
    (
      (
        MeetingIscrizioni.IdGaraLocalità
      ) Is Null
    )
    AND (
      (MeetingIscrizioni.CodiceAtleta) Is Null
    )
  );
