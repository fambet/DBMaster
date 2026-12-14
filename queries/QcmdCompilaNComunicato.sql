INSERT INTO NComunicato (
  IdGaraLocalità, NComunicato, NomeFile
)
SELECT
  GareLocalità.IdGaraLocalità,
  Località.NComunicato,
  [Distanze]![Descrizione] & "_" & [Sesso] & ".Doc" AS NomeFile
FROM
  Distanze
  INNER JOIN (
    Località
    INNER JOIN (
      GareLocalità
      LEFT JOIN NComunicato ON GareLocalità.IdGaraLocalità = NComunicato.IdgaraLocalità
    ) ON Località.IdLocalità = GareLocalità.IdLocalità
  ) ON Distanze.IdGara = GareLocalità.IdGara
WHERE
  (
    (
      (GareLocalità.IdGaraLocalità) = [GaraImp]
    )
    AND (
      (NComunicato.IdgaraLocalità) Is Null
    )
  );
