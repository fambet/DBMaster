SELECT
  IndiceGare.*,
  "<a  href=#" & [IdLink] & ">" & [Gara] & "&nbsp;" & IIf([Sesso] <> "Z", [Sesso], "")& "&nbsp;" & [Categoria] & "</a>" AS DescGaraHtml,
  "<h3>Turno " & [Turno] & " " & [DataTurno] & " -  " & IIf(
    [periodo] = "M",
    "Mattina",
    IIf(
      [periodo] = "P", "Pomeriggio", "Sera"
    )
  )& " - " & [DescTurno] & "</h3>" AS DescTurnoHtml
FROM
  IndiceGare
WHERE
  (
    (
      (IndiceGare.Turno) = [turnoimp]
    )
  )
ORDER BY
  IndiceGare.OrdineImpianto,
  IndiceGare.Turno,
  IndiceGare.GaraNum,
  IndiceGare.Sesso,
  IndiceGare.OrdineCategorie;
