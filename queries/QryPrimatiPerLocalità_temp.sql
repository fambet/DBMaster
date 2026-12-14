SELECT
  PrimatiPerLocalitaTemp.CodiceAtleta,
  PrimatiPerLocalitaTemp.Atleta,
  PrimatiPerLocalitaTemp.IdVasca,
  PrimatiPerLocalitaTemp.Categoria,
  PrimatiPerLocalitaTemp.Sesso,
  PrimatiPerLocalitaTemp.Società,
  PrimatiPerLocalitaTemp.OreG1,
  PrimatiPerLocalitaTemp.MinG1,
  PrimatiPerLocalitaTemp.SecG1,
  PrimatiPerLocalitaTemp.CentG1,
  PrimatiPerLocalitaTemp.TempoGaraTxt,
  PrimatiPerLocalitaTemp.AnnoNascita,
  PrimatiPerLocalitaTemp.IdLocalità,
  PrimatiPerLocalitaTemp.DescLocalità,
  PrimatiPerLocalitaTemp.IdPrimato,
  PrimatiPerLocalitaTemp.DescPrimatoTxt,
  PrimatiPerLocalitaTemp.TempoPrec,
  PrimatiPerLocalitaTemp.OrePrec,
  PrimatiPerLocalitaTemp.MinPrec,
  PrimatiPerLocalitaTemp.SecPrec,
  PrimatiPerLocalitaTemp.CentPrec,
  PrimatiPerLocalitaTemp.SessoGara,
  PrimatiPerLocalitaTemp.PassaggioStaffetta,
  PrimatiPerLocalitaTemp.Ordine,
  IIf(
    [PassaggioStaffetta], [PrimatiPerLocalitaTemp]![Idgara] & " Passaggio",
    [PrimatiPerLocalitaTemp]![Idgara]
  ) AS IDGara
FROM
  PrimatiPerLocalitaTemp
WHERE
  (
    (
      (
        PrimatiPerLocalitaTemp.IdLocalità
      ) = [Forms]![LocalitàDati]![IdLocalità]
    )
  )
ORDER BY
  PrimatiPerLocalitaTemp.Ordine;
