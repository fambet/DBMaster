INSERT INTO IndiceGare (
  Turno, DataTurno, Periodo, DescTurno,
  GaraNum, Gara, Sesso, Categoria, IdGaraLocalità,
  OrdineCategorie
)
SELECT
  GareLocalità.Turno,
  LocalitàTurni.DataI,
  LocalitàTurni.Periodo,
  IIf(
    [finali] = -1, [LocalitàTurni]![Titolo] & " - Finali",
    ""
  ) AS DescTurno,
  GareLocalità.GaraNum,
  GareLocalità.IdGara,
  GareLocalità.Sesso,
  IIf(
    [GareLocalità]![Giovanissimi] = -1,
    "Giov", [IdgaraLocalitacategoria]![Categoria]
  ) AS DesCat,
  IdgaraLocalitacategoria.IdGaraLocalità,
  IIf(
    [GareLocalità]![Giovanissimi] = -1,
    0, [Desccategorie]![Ordinamento]
  ) AS Ordinamento
FROM
  TurniWeb
  INNER JOIN (
    LocalitàTurni
    INNER JOIN (
      (
        GareLocalità
        INNER JOIN IdgaraLocalitacategoria ON GareLocalità.IdgaraLocalità = IdgaraLocalitacategoria.IdGaraLocalità
      )
      INNER JOIN DescCategorie ON IdgaraLocalitacategoria.Categoria = DescCategorie.Categoria
    ) ON (
      LocalitàTurni.IdLocalità = GareLocalità.IdLocalità
    )
    AND (
      LocalitàTurni.Turno = GareLocalità.Turno
    )
  ) ON TurniWeb.Turno = LocalitàTurni.Turno
WHERE
  (
    (
      (GareLocalità.IdLocalità) = [forms]![LocalitàDati]![IdLocalità]
    )
  )
GROUP BY
  GareLocalità.Turno,
  LocalitàTurni.DataI,
  LocalitàTurni.Periodo,
  IIf(
    [finali] = -1, [LocalitàTurni]![Titolo] & " - Finali",
    ""
  ),
  GareLocalità.GaraNum,
  GareLocalità.IdGara,
  GareLocalità.Sesso,
  IIf(
    [GareLocalità]![Giovanissimi] = -1,
    "Giov", [IdgaraLocalitacategoria]![Categoria]
  ),
  IdgaraLocalitacategoria.IdGaraLocalità,
  IIf(
    [GareLocalità]![Giovanissimi] = -1,
    0, [Desccategorie]![Ordinamento]
  );
