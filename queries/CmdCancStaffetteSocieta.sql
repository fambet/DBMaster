DELETE Staffette.*,
GareLocalità.IdLocalità
FROM
  GareLocalità
  INNER JOIN (
    SelezioneCodSocietaTemp
    INNER JOIN Staffette ON SelezioneCodSocietaTemp.CodSocieta = Staffette.CodSocietà
  ) ON GareLocalità.IdgaraLocalità = Staffette.IdGaraLocalità
WHERE
  (
    (
      (GareLocalità.IdLocalità) = forms!ImpostaLocalitàMeeting!CercaLocalità
    )
  );
