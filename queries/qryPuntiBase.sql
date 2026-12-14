SELECT
  ClSocietaAggiuntiva.TipoClassifica,
  Società.CodSocietà,
  Società.Società,
  ClSocietaAggiuntiva.Punti AS PuntiBase,
  ClSocietaAggiuntiva.Oro,
  ClSocietaAggiuntiva.Argento AS Arg,
  ClSocietaAggiuntiva.Bronzo AS Bro
FROM
  ClSocietaAggiuntiva
  INNER JOIN Società ON ClSocietaAggiuntiva.CodSocietà = Società.CodSocietà
WHERE
  (
    (
      (ClSocietaAggiuntiva.IdLocalità) = [Forms]![LocalitàDati]![IdLocalità]
    )
  )
ORDER BY
  ClSocietaAggiuntiva.TipoClassifica;
