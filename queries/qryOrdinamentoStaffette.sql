SELECT
  Staffette.IdGaraLocalità,
  [Staffette]![OrdineTempoIscrizione] AS PosizioneTempoIscrizione
FROM
  Società
  INNER JOIN (
    DescCategorie
    INNER JOIN (
      GareLocalità
      INNER JOIN (
        Staffette
        INNER JOIN StampaProgramma ON Staffette.IdGaraLocalità = StampaProgramma.IdGaraLocalità
      ) ON GareLocalità.IdgaraLocalità = Staffette.IdGaraLocalità
    ) ON DescCategorie.Categoria = Staffette.CategoriaStaffetta
  ) ON Società.CodSocietà = Staffette.CodSocietà
WHERE
  (
    (
      (GareLocalità.IdLocalità) = [forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
    AND (
      (Staffette.GaraAssente) = False
      AND Staffette.AssenzaOnLine = False
    )
  )
ORDER BY
  GareLocalità.Turno,
  GareLocalità.GaraNum,
  GareLocalità.Sesso,
  IIf(
    [DescCategorie]![TipoAtleta] = "A",
    - [DescCategorie]![Ordinamento],
    [DescCategorie]![Ordinamento]
  ),
  IIf([min] = 0
  And [sec] = 0, 1, 0),
  [Min] * 60 + [Sec] + [Cent] / 100,
  Società.Società;
