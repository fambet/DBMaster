SELECT DISTINCTROW
  LocalitàTurni.DataI,
  Società.Società,
  GareLocalità.Turno,
  GareLocalità.GaraNum,
  Staffette.Corsia,
  Staffette.SerieCrono,
  GareLocalità.Id,
  Distanze.IdGara AS Gara,
  Staffette.IdGaraLocalità,
  GareLocalità.IdGara,
  DescCategorie.Ordinamento AS OrdineCategorie,
  GareLocalità.IdVasca,
  Vasca.Vasca,
  Staffette.CategoriaStaffetta,
  Staffette.Sesso,
  Località.IdLocalità,
  Località.Località,
  Staffette.Registrazione,
  Staffette.TempoStaffetta,
  Staffette.CodSocietà,
  Staffette.MinG,
  Staffette.SecG,
  Staffette.CentG,
  Staffette.CodiceAtleta1,
  Staffette.CodiceAtleta2,
  Staffette.CodiceAtleta3,
  Staffette.CodiceAtleta4,
  Staffette.Passaggio1,
  Staffette.Passaggio2,
  Staffette.Passaggio3,
  Int([Passaggio1] / 60) AS MinG1,
  IIf(
    [Passaggio2] > 0
    And [Passaggio1] > 0,
    Int(
      ([Passaggio2] - [Passaggio1]) / 60
    ),
    0
  ) AS MinG2,
  IIf(
    [Passaggio3] > 0
    And [passaggio2] > 0,
    Int(
      ([Passaggio3] - [Passaggio2]) / 60
    ),
    0
  ) AS MinG3,
  IIf(
    [Passaggio3] > 0,
    Int(
      ([TempoStaffetta] - [Passaggio3]) / 60
    ),
    0
  ) AS MinG4,
  Int([Passaggio1]) -(
    Int([Passaggio1] / 60)
  ) * 60 AS SecG1,
  IIf(
    [Passaggio2] > 0
    And [Passaggio1] > 0,
    Int([Passaggio2] - [Passaggio1]) -(
      Int(
        ([Passaggio2] - [Passaggio1]) / 60
      )
    ) * 60,
    0
  ) AS SecG2,
  IIf(
    [Passaggio3] > 0
    And [passaggio2] > 0,
    Int([Passaggio3] - [Passaggio2]) -(
      Int(
        ([Passaggio3] - [Passaggio2]) / 60
      )
    ) * 60,
    0
  ) AS SecG3,
  IIf(
    [Passaggio3] > 0,
    Int([TempoStaffetta] - [Passaggio3]) -(
      Int(
        ([TempoStaffetta] - [Passaggio3]) / 60
      )
    ) * 60,
    0
  ) AS SecG4,
  (
    [Passaggio1] - Int([Passaggio1])
  ) * 100 AS CentG1,
  IIf(
    [Passaggio2] > 0
    And [passaggio1] > 0,
    (
      ([Passaggio2] - [Passaggio1]) - Int([passaggio2] - [Passaggio1])
    ) * 100,
    0
  ) AS CentG2,
  IIf(
    [passaggio3] > 0
    And [passaggio2] > 0,
    (
      ([Passaggio3] - [Passaggio2]) - Int([passaggio3] - [Passaggio2])
    ) * 100,
    0
  ) AS CentG3,
  IIf(
    [Passaggio3] > 0,
    (
      ([TempoStaffetta] - [Passaggio3]) - Int([TempoStaffetta] - [Passaggio3])
    ) * 100,
    0
  ) AS CentG4,
  Staffette.EsitoGara,
  Staffette.Piazzamento,
  Località.ProgressivoStaffette,
  DescSesso.Desc AS DescSesso,
  DescCategorie.DescCategoria,
  Distanze.Descrizione AS DescStaffetta,
  Località.IdVasca AS VascaImp,
  Staffette.Punteggio,
  IIf(
    [TempoStaffetta] > 0,
    IIf(
      [Località]![TipoPunteggio] = 1,
      IIf(
        [Punteggio] > 0,
        Format([Punteggio], "Fixed"),
        IIf(
          [PuntiTab] > 0,
          "(" & Format([PuntiTab], "Fixed")& ")",
          ""
        )
      ),
      Format([Punteggio], "Fixed")
    ),
    IIf(
      [Staffette]![EsitoGara] = 3, "", [DescrizioneValidità]![Sigla]
    )
  ) AS PunteggioTxt,
  Staffette.Punteggio2,
  IIf(
    [TempoStaffetta] > 0,
    CStr(
      Format([Punteggio2], "Standard")
    ),
    ""
  ) AS Punteggio2Txt,
  Località.Descrizione AS DescLocalità,
  IIf(
    [Piazzamento] <> 99,
    [Piazzamento] & ")",
    IIf(
      [valida],
      IIf(
        [Staffette]![EsitoGara] = 3, "SQ",
        "NC"
      ),
      "FG"
    )
  ) AS PiazzamentoTxt,
  [MeetingAtleti]![Atleta] AS Atleta1Txt,
  MeetingAtleti_1!Atleta AS Atleta2Txt,
  MeetingAtleti_2!Atleta AS Atleta3Txt,
  MeetingAtleti_3!Atleta AS Atleta4Txt,
  MeetingAtleti.AnnoNascita AS AnnoNascita1,
  MeetingAtleti_1.AnnoNascita AS AnnoNascita2,
  MeetingAtleti_2.AnnoNascita AS AnnoNascita3,
  MeetingAtleti_3.AnnoNascita AS AnnoNascita4,
  Staffette.Min,
  Staffette.Sec,
  Staffette.Cent,
  Format([Min], "00")& "." & Format([Sec], "00")& "." & Format([Cent], "00") AS TempoIscrizioneTxt,
  Categorie.Categoria AS Categoria1,
  Categorie_1.Categoria AS Categoria2,
  Categorie_2.Categoria AS Categoria3,
  Categorie_3.Categoria AS Categoria4,
  [Categorie]![EtaStaffetta] AS Età1,
  [Categorie_1]![EtaStaffetta] AS Età2,
  [Categorie_2]![EtaStaffetta] AS Età3,
  [Categorie_3]![EtaStaffetta] AS Età4,
  IIf(
    [Staffette]![Sesso] = "Z",
    Replace(
      [Distanze]![Descrizione], "Staffetta",
      "Mistaffetta"
    ),
    [Distanze]![Descrizione]
  )& " " & [DescSesso]![Desc] & " -- " & [DescCategorie]![DescCategoria] & " (" & [DescCategorie]![DescCategoria2] & ")" AS GaraTxtRisultati,
  Staffette.Valida,
  DescCategorie.DescCategoria2,
  IIf([min] = 0
  And [sec] = 0, 0, 1) AS TempoZero,
  [Età1] + [Età2] + [Età3] + [Età4] AS LimiteInf,
  IIf(
    [Regioni]![Nazione] = "ITA", [Regioni]![Codice],
    [Regioni]![Nazione]
  ) AS Regione,
  Regioni.Nazione,
  Località.TipoCampionato,
  Località.TipoPunteggio,
  Staffette.PuntiTab,
  CStr(
    Format([PuntiTab], "Standard")
  ) AS PuntiTabTxt,
  Staffette.DescStaffettone,
  Staffette.PrimatoPrec,
  Staffette.PrimatoCat,
  Staffette.Primato,
  Regioni.Straniera,
  TipoPrimati.SiglaPrimato AS DescPrimatoTxt,
  MeetingAtleti.TipoAtleta AS TipoAtleta1,
  MeetingAtleti_1.TipoAtleta AS TipoAtleta2,
  MeetingAtleti_2.TipoAtleta AS TipoAtleta3,
  MeetingAtleti_3.TipoAtleta AS TipoAtleta4,
  IIf(
    [Staffette]![EsitoGara] = 3,
    DescrizioneSqualifica([Staffette]![CodiceSqualifica], ""),
    IIf(
      [TempoStaffetta] > 0,
      Format([MinG], "00\.")& Format([SecG], "00\.")& Format([CentG], "00"),
      ""
    )
  ) AS TempoGaraTxt,
  DescCategorie.TipoAtleta,
  Staffette.OnLine,
  Staffette.OnLine,
  Staffette.AssegnaCorsia,
  Staffette.GaraAssente,
  "Gara " & [GareLocalità]![GaraNum] & " / Turno " & [GareLocalità]![Turno] AS GaraTurno,
  Staffette.IdRecord,
  DescrizioneValidità.Sigla,
  [Distanze]![DescEng] & " " & [DescSessoEng] & " - (" & [Distanze]![Descrizione] & " " & [DescSesso] & ")" AS GaraTxtRisultatiEng,
  TipoPrimati.SiglaPrimato,
  Staffette.CodiceSqualifica,
  Staffette.SqualificaAtleta1,
  Staffette.SqualificaAtleta2,
  Staffette.SqualificaAtleta3,
  Staffette.SqualificaAtleta4,
  GareLocalità.TrasferimentoFin,
  Distanze.CodiceFin,
  Staffette.DescRido,
  MeetingAtleti.Sesso AS Sesso1,
  MeetingAtleti_1.Sesso AS Sesso2,
  MeetingAtleti_2.Sesso AS Sesso3,
  MeetingAtleti_3.Sesso AS Sesso4,
  Staffette.PuntiJolly,
  [Staffette].[AssenzaOnLine]
FROM
  Vasca
  INNER JOIN (
    (
      Regioni
      INNER JOIN Società ON Regioni.Codice = Società.CodRegSocietà
    )
    INNER JOIN (
      (
        MeetingAtleti AS MeetingAtleti_3
        INNER JOIN Categorie AS Categorie_3 ON (
          MeetingAtleti_3.AnnoNascita = Categorie_3.AnnoNascita
        )
        AND (
          Categorie_3.TipoAtleta = MeetingAtleti_3.TipoAtleta
        )
        AND (
          Categorie_3.Sesso = MeetingAtleti_3.Sesso
        )
      )
      INNER JOIN (
        (
          Località
          INNER JOIN LocalitàTurni ON Località.IdLocalità = LocalitàTurni.IdLocalità
        )
        INNER JOIN (
          DescCategorie
          INNER JOIN (
            Distanze
            INNER JOIN (
              DescSesso
              INNER JOIN (
                GareLocalità
                INNER JOIN (
                  DescrizioneValidità
                  INNER JOIN (
                    (
                      (
                        (
                          (
                            MeetingAtleti AS MeetingAtleti_2
                            INNER JOIN (
                              MeetingAtleti AS MeetingAtleti_1
                              INNER JOIN (
                                MeetingAtleti
                                INNER JOIN Staffette ON MeetingAtleti.CodiceAtleta = Staffette.CodiceAtleta1
                              ) ON MeetingAtleti_1.CodiceAtleta = Staffette.CodiceAtleta2
                            ) ON MeetingAtleti_2.CodiceAtleta = Staffette.CodiceAtleta3
                          )
                          INNER JOIN Categorie ON (
                            MeetingAtleti.AnnoNascita = Categorie.AnnoNascita
                          )
                          AND (
                            Categorie.TipoAtleta = MeetingAtleti.TipoAtleta
                          )
                          AND (
                            Categorie.Sesso = MeetingAtleti.Sesso
                          )
                        )
                        INNER JOIN Categorie AS Categorie_1 ON (
                          MeetingAtleti_1.AnnoNascita = Categorie_1.AnnoNascita
                        )
                        AND (
                          Categorie_1.TipoAtleta = MeetingAtleti_1.TipoAtleta
                        )
                        AND (
                          Categorie_1.Sesso = MeetingAtleti_1.Sesso
                        )
                      )
                      INNER JOIN Categorie AS Categorie_2 ON (
                        MeetingAtleti_2.AnnoNascita = Categorie_2.AnnoNascita
                      )
                      AND (
                        Categorie_2.TipoAtleta = MeetingAtleti_2.TipoAtleta
                      )
                      AND (
                        Categorie_2.Sesso = MeetingAtleti_2.Sesso
                      )
                    )
                    INNER JOIN TipoPrimati ON Staffette.Primato = TipoPrimati.IdPrimato
                  ) ON DescrizioneValidità.Opzione = Staffette.EsitoGara
                ) ON GareLocalità.IdGaraLocalità = Staffette.IdGaraLocalità
              ) ON DescSesso.Sesso = Staffette.Sesso
            ) ON Distanze.IdGara = GareLocalità.IdGara
          ) ON DescCategorie.Categoria = Staffette.CategoriaStaffetta
        ) ON (
          LocalitàTurni.IdLocalità = GareLocalità.IdLocalità
        )
        AND (
          LocalitàTurni.Turno = GareLocalità.Turno
        )
      ) ON MeetingAtleti_3.CodiceAtleta = Staffette.CodiceAtleta4
    ) ON Società.CodSocietà = Staffette.CodSocietà
  ) ON Vasca.IdVasca = GareLocalità.IdVasca
WHERE
  (
    (
      (Località.IdLocalità) = [Forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
    AND (
      (Società.CodRegSocietà) = IIf(
        [Forms]![LocalitàDati]![TipoCampionato] <= 2,
        IIf(
          DLookUp("Regione", "ParametriLoc") = "ITA",
          [Società]![Regione],
          DLookUp("Regione", "ParametriLoc")
        ),
        [Società]![Regione]
      )
    )
  )
ORDER BY
  GareLocalità.Turno,
  GareLocalità.GaraNum,
  Staffette.Corsia,
  Staffette.SerieCrono,
  IIf([min] = 0
  And [sec] = 0, 0, 1),
  Format([Min], "00")& "." & Format([Sec], "00")& "." & Format([Cent], "00") DESC,
  Staffette.Registrazione;
