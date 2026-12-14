INSERT INTO EsportazioneCSV (
  Codice_gara, Categoria_gara_programma,
  Sesso_gara, Dall_Anno_nascita, All_Anno_nascita,
  Livello_gara, Codice_atleta, Cognome,
  Nome, Codice_società, Denominazione_società,
  Progressivo_società_staffetta,
  Progressivo_staffettista, Batteria,
  Corsia, Tempo_risultato, Cronometraggio,
  Status, Motivazione_squalifica,
  Tipo_risultato, Passaggio, Nome_manifestazione,
  Data_Gara, Vasca, Luogo_gara, Piazzamento,
  Fuori_classifica, Punteggio_ottenuto,
  Registrazione, Staffetta
)
SELECT
  qryEsportaStaffettePerFedernuoto.CodiceFin,
  qryEsportaStaffettePerFedernuoto.Categoria,
  qryEsportaStaffettePerFedernuoto.Sesso,
  qryEsportaStaffettePerFedernuoto.AnnoDa,
  qryEsportaStaffettePerFedernuoto.AnnoA,
  qryEsportaStaffettePerFedernuoto.Livello,
  Null AS Espr1,
  qryEsportaStaffettePerFedernuoto.Cognome,
  qryEsportaStaffettePerFedernuoto.Nome,
  qryEsportaStaffettePerFedernuoto.CodProgSocietà,
  qryEsportaStaffettePerFedernuoto.Società,
  qryEsportaStaffettePerFedernuoto.ProgressivoSocietà,
  IIf(
    [Progressivo] = 0, Null, [Progressivo]
  ) AS ProgressivoStaffettista,
  qryEsportaStaffettePerFedernuoto.Batteria,
  qryEsportaStaffettePerFedernuoto.Corsia,
  IIf(
    [Progressivo] = 0,
    [qryEsportaStaffettePerFedernuoto!TempoRisultato],
    IIf(
      [Progressivo] = 1,
      [Tempo1],
      IIf(
        [progressivo] = 2,
        [Tempo2],
        IIf(
          [progressivo] = 3, [Tempo3], [Tempo4]
        )
      )
    )
  ) AS TempoRisultato,
  qryEsportaStaffettePerFedernuoto.Cronometraggio,
  qryEsportaStaffettePerFedernuoto.Status,
  qryEsportaStaffettePerFedernuoto.Motivazione_squalifica,
  IIf([progressivo] = 0, "R", "P") AS TipoRisultato,
  IIf(
    [progressivo] = 0, Null, StaffetteCodiciPassaggi!Passaggio
  ) AS Passaggio,
  Replace(
    Replace(
      [DescLocalità],
      Chr(10),
      ""
    ),
    Chr(13),
    " "
  ) AS DescLocalitàNomeManifestazione,
  qryEsportaStaffettePerFedernuoto.DataGara,
  qryEsportaStaffettePerFedernuoto.IdVasca,
  qryEsportaStaffettePerFedernuoto.Località,
  qryEsportaStaffettePerFedernuoto.Piazzamento,
  qryEsportaStaffettePerFedernuoto.Fuori_classifica,
  qryEsportaStaffettePerFedernuoto.Punteggio_ottenuto,
  qryEsportaStaffettePerFedernuoto.Registrazione,
  True AS staffetta
FROM
  qryEsportaStaffettePerFedernuoto
  INNER JOIN StaffetteCodiciPassaggi ON qryEsportaStaffettePerFedernuoto.CodiceFin = StaffetteCodiciPassaggi.CodiceStaffettaFin
WHERE
  (
    (
      (
        qryEsportaStaffettePerFedernuoto.CodiceFin
      ) Is Not Null
    )
    AND (
      (
        qryEsportaStaffettePerFedernuoto.TrasferimentoFin
      ) = True
    )
  );
