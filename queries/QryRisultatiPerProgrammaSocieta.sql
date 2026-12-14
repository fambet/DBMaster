SELECT
  Regioni.DescNazione,
  MeetingAtleti.Atleta,
  IIf(
    [Località]![Internazionale], [Vasca]![VascaEng],
    [Vasca]![Vasca]
  ) AS Vasca,
  DescCategorie.DescCategoria,
  MeetingAtleti.Sesso,
  Società.Società,
  MeetingAtleti.CodSocietà,
  Distanze.Descrizione AS DescGara,
  GareLocalità.Turno,
  GareLocalità.GaraNum,
  MeetingAtleti.AnnoNascita,
  Località.IdLocalità,
  Località.Descrizione AS DescLocalità,
  Format([Min], "00")& "." & Format([Sec], "00")& "." & Format([Cent], "00") AS TempoIscrizioneTxt,
  IIf(
    [GareLocalità]![Sesso] = "z", [Distanze]![Descrizione],
    [Distanze]![Descrizione] & " " & [DescSesso]![Desc]
  ) AS GaraTxtProgramma,
  IIf(
    [GareLocalità]![Sesso] = "z", [Distanze]![DescEng] & " - (" & [Distanze]![Descrizione] & ")",
    [Distanze]![DescEng] & " " & [DescSesso]![DescSessoEng] & " - (" & [Distanze]![Descrizione] & " " & [DescSesso]![Desc] & ")"
  ) AS GaraTxtProgrammaEng,
  IIf(
    [Località]![Internazionale], "Event " & [GareLocalità]![GaraNum] & " / Turn #" & [GareLocalità]![Turno],
    "Gara " & [GareLocalità]![GaraNum] & " / Turno " & [GareLocalità]![Turno]
  ) AS GaraTurno,
  MeetingIscrizioni.OrdineTempoIscrizione,
  Regioni.Nazione,
  Società.Regione,
  Regioni.Straniera,
  MeetingIscrizioni.Registrazione
FROM
  Vasca
  INNER JOIN (
    (
      DescCategorie
      INNER JOIN (
        (
          Società
          INNER JOIN Regioni ON Società.Regione = Regioni.Codice
        )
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
        ) ON Società.CodSocietà = MeetingAtleti.CodSocietà
      ) ON DescCategorie.Categoria = Categorie.Categoria
    )
    INNER JOIN (
      (
        Località
        INNER JOIN LocalitàTurni ON Località.IdLocalità = LocalitàTurni.IdLocalità
      )
      INNER JOIN (
        Distanze
        INNER JOIN (
          MeetingIscritti
          INNER JOIN (
            (
              DescSesso
              INNER JOIN GareLocalità ON DescSesso.Sesso = GareLocalità.Sesso
            )
            INNER JOIN MeetingIscrizioni ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
          ) ON (
            MeetingIscritti.CodiceAtleta = MeetingIscrizioni.CodiceAtleta
          )
          AND (
            MeetingIscritti.IdLocalità = MeetingIscrizioni.IdLocalità
          )
        ) ON Distanze.IdGara = GareLocalità.IdGara
      ) ON (
        LocalitàTurni.IdLocalità = GareLocalità.IdLocalità
      )
      AND (
        LocalitàTurni.Turno = GareLocalità.Turno
      )
    ) ON MeetingAtleti.CodiceAtleta = MeetingIscritti.CodiceAtleta
  ) ON Vasca.IdVasca = GareLocalità.IdVasca
WHERE
  (
    (
      (Località.IdLocalità) = [Forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
  );
