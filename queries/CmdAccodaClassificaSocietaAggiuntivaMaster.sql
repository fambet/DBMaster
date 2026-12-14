INSERT INTO ClSocietaAggiuntivaMaster (CodSocietà)
SELECT
  ClSocietaAggiuntiva.CodSocietà
FROM
  ClSocietaAggiuntiva
WHERE
  (
    (
      (
        ClSocietaAggiuntiva.TipoClassifica
      ) = "M"
    )
  );
