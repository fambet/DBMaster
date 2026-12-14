UPDATE
  QryAtletiLocalità
  INNER JOIN GruppiCategoriaLocalità ON QryAtletiLocalità.IdLocalità = GruppiCategoriaLocalità.IdLocalità
SET
  QryAtletiLocalità.GruppoCategoria = [GruppiCategoriaLocalità]![GruppoCategoria]
WHERE
  (
    (
      (
        GruppiCategoriaLocalità.IdLocalità
      ) = [forms]![LocalitàDati]![IdLocalità]
    )
    AND (
      (
        DatePart(
          "yyyy",
          Now()
        ) + 1 - [qryAtletiLocalità]![Annonascita]
      ) Between [GruppiCategoriaLocalità]![Limitemin]
      And [GruppiCategoriaLocalità]![limitemax]
    )
  );
