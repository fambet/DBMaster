INSERT INTO PuntiBaseSocietà (
  IdLocalità, CodiceSocietà, Oro, Arg,
  Bro, PuntiBase, TipoAtleti
)
SELECT
  ClSocietaAggiuntiva.IdLocalità,
  ClSocietaAggiuntiva.CodSocietà,
  ClSocietaAggiuntiva.Oro,
  ClSocietaAggiuntiva.Argento,
  ClSocietaAggiuntiva.Bronzo,
  ClSocietaAggiuntiva.Punti,
  ClSocietaAggiuntiva.TipoAtleti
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
