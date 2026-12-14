SELECT
  First(
    StaffettaAtletiIscritti.IdgaraLocalità
  ) AS IdGaraLocalita,
  First(
    StaffettaAtletiIscritti.CodiceAtleta
  ) AS CodiceAtleta
FROM
  StaffettaAtletiIscritti
GROUP BY
  StaffettaAtletiIscritti.IdgaraLocalità,
  StaffettaAtletiIscritti.CodiceAtleta
HAVING
  (
    (
      (
        Count(
          StaffettaAtletiIscritti.IdgaraLocalità
        )
      ) > 1
    )
    AND (
      (
        Count(
          StaffettaAtletiIscritti.CodiceAtleta
        )
      ) > 1
    )
  );
