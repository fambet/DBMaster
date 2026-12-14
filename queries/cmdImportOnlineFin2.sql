UPDATE
  Distanze
  INNER JOIN ImportOnlineNew ON Distanze.CodiceFin = ImportOnlineNew.GaraFin
SET
  ImportOnlineNew.Min = IIf(
    [ImportOnlineNew]![TempoTxt] <> "",
    IIf(
      Left([ImportOnlineNew]![TempoTxt], 2) = "99",
      0,
      Left([ImportOnlineNew]![TempoTxt], 2)
    ),
    0
  ),
  ImportOnlineNew.Sec = IIf(
    [ImportOnlineNew]![TempoTxt] <> "",
    IIf(
      Mid(
        [ImportOnlineNew]![TempoTxt], 3,
        2
      ) = 99,
      0,
      Mid(
        [ImportOnlineNew]![TempoTxt], 3,
        2
      )
    ),
    0
  ),
  ImportOnlineNew.Cent = IIf(
    [ImportOnlineNew]![TempoTxt] <> "",
    IIf(
      Right([ImportOnlineNew]![TempoTxt], 2) = 99
      And Left([ImportOnlineNew]![TempoTxt], 2) = 99,
      0,
      Right([ImportOnlineNew]![TempoTxt], 2)
    ),
    0
  ),
  ImportOnlineNew.Gara = Distanze!IdGara,
  ImportOnlineNew.DataNascita = CDate(
    Right(
      [ImportOnlineNew]![DataNascitatxt],
      2
    )& "/" & Mid(
      [ImportOnlineNew]![DataNascitatxt],
      5, 2
    )& "/" & Left(
      [ImportOnlineNew]![DataNascitatxt],
      4
    )
  ),
  ImportOnlineNew.DataNascita1 = CDate(
    Right(
      [ImportOnlineNew]![DataNascitaAtleta1],
      2
    )& "/" & Mid(
      [ImportOnlineNew]![DataNascitaAtleta1],
      5, 2
    )& "/" & Left(
      [ImportOnlineNew]![DataNascitaAtleta1],
      4
    )
  ),
  ImportOnlineNew.DataNascita2 = CDate(
    Right(
      [ImportOnlineNew]![DataNascitaAtleta2],
      2
    )& "/" & Mid(
      [ImportOnlineNew]![DataNascitaAtleta2],
      5, 2
    )& "/" & Left(
      [ImportOnlineNew]![DataNascitaAtleta2],
      4
    )
  ),
  ImportOnlineNew.DataNascita3 = CDate(
    Right(
      [ImportOnlineNew]![DataNascitaAtleta3],
      2
    )& "/" & Mid(
      [ImportOnlineNew]![DataNascitaAtleta3],
      5, 2
    )& "/" & Left(
      [ImportOnlineNew]![DataNascitaAtleta3],
      4
    )
  ),
  ImportOnlineNew.DataNascita4 = CDate(
    Right(
      [ImportOnlineNew]![DataNascitaAtleta4],
      2
    )& "/" & Mid(
      [ImportOnlineNew]![DataNascitaAtleta4],
      5, 2
    )& "/" & Left(
      [ImportOnlineNew]![DataNascitaAtleta4],
      4
    )
  );
