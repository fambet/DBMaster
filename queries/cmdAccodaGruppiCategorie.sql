INSERT INTO GruppiCategoriaLocalità (IdLocalità)
SELECT
  GruppiCategoriaDef.*,
  [forms]![LocalitàDati]![IdLocalità] AS IdLocalita
FROM
  GruppiCategoriaDef;
