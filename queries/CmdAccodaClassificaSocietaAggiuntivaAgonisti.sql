INSERT INTO ClSocietaAggiuntivaAgonisti (CodSocietà)
SELECT
  ClSocietaAggiuntiva.CodSocietà
FROM
  ClSocietaAggiuntiva
WHERE
  (
    (
      (
        ClSocietaAggiuntiva.TipoClassifica
      ) = "A"
    )
  );
