SELECT
  Staffette.IdGaraLocalità,
  Staffette.CodSocietà,
  Staffette.CategoriaStaffetta,
  Staffette.Sesso,
  Staffette.EsitoGara,
  Staffette.OrdineTempoIscrizione,
  Staffette.Min,
  Staffette.Sec,
  Staffette.Cent,
  IIf(
    [forms]![ProgrammaGareMeeting]![StaffetteSenzaDettagli],
    "", [MeetingAtleti]![Atleta] & "-" & [MeetingAtleti_1]![Atleta] & "-" & [MeetingAtleti_2]![Atleta] & "-" & [MeetingAtleti_3]![Atleta]
  ) AS AtletiStaffetta,
  Format([Min], "00")& "." & Format([Sec], "00")& "." & Format([Cent], "00") AS TempoIscrizioneTxt,
  Staffette.SerieCrono,
  Staffette.Corsia,
  Staffette.GaraAssente,
  Staffette.OrdinePartenza,
  Staffette.Registrazione,
  Staffette.Serie,
  Staffette.Batteria
FROM
  MeetingAtleti
  INNER JOIN (
    (
      (
        Staffette
        INNER JOIN MeetingAtleti AS MeetingAtleti_1 ON Staffette.CodiceAtleta2 = MeetingAtleti_1.CodiceAtleta
      )
      INNER JOIN MeetingAtleti AS MeetingAtleti_2 ON Staffette.CodiceAtleta3 = MeetingAtleti_2.CodiceAtleta
    )
    INNER JOIN MeetingAtleti AS MeetingAtleti_3 ON Staffette.CodiceAtleta4 = MeetingAtleti_3.CodiceAtleta
  ) ON MeetingAtleti.CodiceAtleta = Staffette.CodiceAtleta1
WHERE
  Staffette.AssenzaOnLine = False;
