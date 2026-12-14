UPDATE
  Distanze
  INNER JOIN ImportOnlineNew ON Distanze.CodiceFin = ImportOnlineNew.GaraFin
SET
  ImportOnlineNew.Min = IIf(
    Left(ImportOnlineNew!TempoTxt, 2) = "99",
    0,
    Left(ImportOnlineNew!TempoTxt, 2)
  ),
  ImportOnlineNew.Sec = IIf(
    Mid(ImportOnlineNew!TempoTxt, 3, 2) = 99,
    0,
    Mid(ImportOnlineNew!TempoTxt, 3, 2)
  ),
  ImportOnlineNew.Cent = IIf(
    Right(ImportOnlineNew!TempoTxt, 2) = 99
    And Left(ImportOnlineNew!TempoTxt, 2) = 99,
    0,
    Right(ImportOnlineNew!TempoTxt, 2)
  ),
  ImportOnlineNew.Gara = Distanze!IdGara;
