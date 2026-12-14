UPDATE
  (
    (
      (
        (
          MeetingStaffette
          INNER JOIN EsportazioneCsv ON MeetingStaffette.Registrazione = EsportazioneCsv.Registrazione
        )
        INNER JOIN MeetingAtleti ON MeetingStaffette.CodiceAtleta1 = MeetingAtleti.CodiceAtleta
      )
      INNER JOIN MeetingAtleti AS MeetingAtleti_1 ON MeetingStaffette.CodiceAtleta2 = MeetingAtleti_1.CodiceAtleta
    )
    INNER JOIN MeetingAtleti AS MeetingAtleti_2 ON MeetingStaffette.CodiceAtleta3 = MeetingAtleti_2.CodiceAtleta
  )
  INNER JOIN MeetingAtleti AS MeetingAtleti_3 ON MeetingStaffette.CodiceAtleta4 = MeetingAtleti_3.CodiceAtleta
SET
  EsportazioneCsv.Codice_atleta = IIf(
    [EsportazioneCsv]![Progressivo_Staffettista] = 1,
    [MeetingAtleti]![CodiceAtleta],
    IIf(
      [EsportazioneCsv]![Progressivo_Staffettista] = 2,
      [MeetingAtleti_1]![CodiceAtleta],
      IIf(
        [EsportazioneCsv]![Progressivo_Staffettista] = 3,
        [MeetingAtleti_2]![CodiceAtleta],
        [MeetingAtleti_3]![CodiceAtleta]
      )
    )
  ),
  EsportazioneCsv.Cognome = IIf(
    [EsportazioneCsv]![Progressivo_Staffettista] = 1,
    [MeetingAtleti]![Cognome],
    IIf(
      [EsportazioneCsv]![Progressivo_Staffettista] = 2,
      [MeetingAtleti_1]![Cognome],
      IIf(
        [EsportazioneCsv]![Progressivo_Staffettista] = 3,
        [MeetingAtleti_2]![Cognome], [MeetingAtleti_3]![Cognome]
      )
    )
  ),
  EsportazioneCsv.Nome = IIf(
    [EsportazioneCsv]![Progressivo_Staffettista] = 1,
    [MeetingAtleti]![Nome],
    IIf(
      [EsportazioneCsv]![Progressivo_Staffettista] = 2,
      [MeetingAtleti_1]![Nome],
      IIf(
        [EsportazioneCsv]![Progressivo_Staffettista] = 3,
        [MeetingAtleti_2]![Nome], [MeetingAtleti_3]![Nome]
      )
    )
  ),
  EsportazioneCsv.Status = IIf(
    [EsportazioneCsv]![Progressivo_Staffettista] = 1,
    IIf(
      [MeetingStaffette]![SqualificaAtleta1] = -1,
      "S", "_"
    ),
    IIf(
      [EsportazioneCsv]![Progressivo_Staffettista] = 2,
      IIf(
        [MeetingStaffette]![SqualificaAtleta2] = -1,
        "S", "_"
      ),
      IIf(
        [EsportazioneCsv]![Progressivo_Staffettista] = 3,
        IIf(
          [MeetingStaffette]![SqualificaAtleta3] = -1,
          "S", "_"
        ),
        IIf(
          [MeetingStaffette]![SqualificaAtleta4] = -1,
          "S", "_"
        )
      )
    )
  ),
  EsportazioneCsv.Motivazione_squalifica = ""
WHERE
  (
    (
      (EsportazioneCsv.Staffetta) = True
    )
    AND (
      (
        EsportazioneCsv.Progressivo_staffettista
      ) > 0
    )
  );
