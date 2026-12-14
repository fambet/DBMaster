INSERT INTO Errori_Impiscrizioni (AtletiStaffetta)
SELECT
  [società] & " | " & [gara] & " | " & [sesso] & " | " & [categoria] & Chr(13)& Chr(10)& [atleti] AS ErroreStaffetta
FROM
  qryStaffetteAtletiNonDefiniti
WHERE
  (
    (
      (
        qryStaffetteAtletiNonDefiniti.CodSocietà
      ) = IIf(
        [forms]![ImportaIscrizioni]![CodSocietà] = "",
        [CodSocietà], [forms]![ImportaIscrizioni]![CodSocietà]
      )
    )
  );
