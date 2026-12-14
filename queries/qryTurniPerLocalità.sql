SELECT DISTINCT
  LocalitàTurni.Turno,
  LocalitàTurni.DataI,
  LocalitàTurni.Periodo,
  LocalitàTurni.AperturaVasca,
  LocalitàTurni.InizioGare,
  LocalitàTurni.Titolo,
  NomefileLocalita() AS nomeLocalita,
  nomeFileLocalita() AS nomeFileLocalita,
  "<a class='list-group-item list-group-item-action list-group-item-primary' href='" & [nomeFileLocalita] & "_t" & Format([turno], "00")& ".htm'><i class='icon-swimmer'></i>&nbsp;&nbsp;&nbsp;Turno " & [Turno] & " " & [DataI] & " -  " & IIf(
    [periodo] = "M",
    "Mattina",
    IIf(
      [periodo] = "P", "Pomeriggio", "Sera"
    )
  )& " - " & [Titolo] & "</a>" AS DescTurnoHtml,
  IIf(
    InStr(
      [Località]![Descrizione],
      Chr(10)
    ) > 0,
    "<h3>" & [Località]![Località] & " - " & Left(
      [Località]![Descrizione],
      InStr(
        [Località]![Descrizione],
        Chr(10)
      ) - 1
    )& "</h3>",
    "<h3>" & [Località]![Località] & " - " & [Località]![Descrizione] & "</h3>"
  ) AS DescLocalitaHtml
FROM
  Località
  INNER JOIN LocalitàTurni ON Località.IdLocalità = LocalitàTurni.IdLocalità
WHERE
  (
    (
      (LocalitàTurni.IdLocalità) = [IdLocalitàImp]
    )
  )
ORDER BY
  LocalitàTurni.Turno;
