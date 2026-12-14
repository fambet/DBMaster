SELECT
  IIf(
    [MeetingAtleti]![CodiceAtleta] Like "*x*",
    "???000000", [MeetingAtleti]![CodiceAtleta]
  ) AS CodiceAtleta,
  [MeetingAtleti]![Cognome] & "  " & [MeetingAtleti]![Nome] AS Atleta,
  MeetingAtleti.AnnoNascita AS Anno,
  MeetingAtleti.Sesso,
  "M" & [Categorie]![Categoria] AS Categoria,
  MeetingAtleti.CodSocietà AS CodiceSocieta,
  Società.Società AS Societa,
  Distanze.Gara,
  Format([MinG], "00")& "'" & Format([SecG], "00")& "." & Format([CentG], "00") AS TempoGara,
  IIf(
    [PuntiTab] > 0,
    Replace(
      CStr(
        Format([PuntiTab], "0000.00")
      ),
      ",",
      "."
    ),
    ""
  ) AS Punteggio,
  MeetingIscrizioni.Piazzamento,
  IIf(
    [min] * 60 + [sec] > 0,
    Format([Min], "00")& "'" & Format([Sec], "00")& "." & Format([Cent], "00"),
    "."
  ) AS TempoIscrizione,
  IIf(
    [meetingIscrizioni]![Online], "S",
    "."
  ) AS FlagIscrizione,
  Località.Località AS Localita,
  LocalitàTurni.DataI AS DataGara,
  Vasca.IdVasca AS Vasca
FROM
  Vasca
  INNER JOIN (
    Società
    INNER JOIN (
      (
        (
          DescCategorie
          INNER JOIN (
            Categorie
            INNER JOIN MeetingAtleti ON (
              Categorie.TipoAtleta = MeetingAtleti.TipoAtleta
            )
            AND (
              Categorie.Sesso = MeetingAtleti.Sesso
            )
            AND (
              Categorie.AnnoNascita = MeetingAtleti.AnnoNascita
            )
          ) ON DescCategorie.Categoria = Categorie.Categoria
        )
        INNER JOIN MeetingIscritti ON MeetingAtleti.CodiceAtleta = MeetingIscritti.CodiceAtleta
      )
      INNER JOIN (
        (
          Località
          INNER JOIN LocalitàTurni ON Località.IdLocalità = LocalitàTurni.IdLocalità
        )
        INNER JOIN (
          Distanze
          INNER JOIN (
            GareLocalità
            INNER JOIN (
              DescrizioneValidità
              INNER JOIN (
                MeetingIscrizioni
                LEFT JOIN TipoPrimati ON MeetingIscrizioni.Primato = TipoPrimati.IdPrimato
              ) ON DescrizioneValidità.Opzione = MeetingIscrizioni.EsitoGara
            ) ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
          ) ON Distanze.IdGara = GareLocalità.IdGara
        ) ON (
          LocalitàTurni.IdLocalità = GareLocalità.IdLocalità
        )
        AND (
          LocalitàTurni.Turno = GareLocalità.Turno
        )
      ) ON (
        MeetingIscritti.CodiceAtleta = MeetingIscrizioni.CodiceAtleta
      )
      AND (
        MeetingIscritti.IdLocalità = MeetingIscrizioni.IdLocalità
      )
    ) ON Società.CodSocietà = MeetingAtleti.CodSocietà
  ) ON Vasca.IdVasca = GareLocalità.IdVasca
WHERE
  (
    (
      (MeetingAtleti.CodSocietà) Not Like "x*"
    )
    AND (
      (Distanze.Gara) Not Like "aus*"
    )
    AND (
      (Categorie.Categoria) <> "17"
    )
    AND (
      (MeetingIscrizioni.EsitoGara) = 1
    )
    AND (
      (MeetingIscritti.FuoriGara) = False
    )
    AND (
      (MeetingIscritti.IdLocalità) = [Forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
    AND (
      (GareLocalità.Livello) <> "f"
    )
  );
