SELECT
  GruppiCategoriaLocalità.*
FROM
  GruppiCategoriaLocalità
WHERE
  (
    (
      (
        GruppiCategoriaLocalità.IdLocalità
      ) = [forms]![LocalitàDati]![IdLocalità]
    )
  );
