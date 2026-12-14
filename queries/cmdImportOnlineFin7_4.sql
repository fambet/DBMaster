INSERT INTO AtletiSoloStaffetta (CodiceAtleta, IdLocalità)
SELECT
  ImportOnlineNew.CodiceAtleta4,
  [forms]![LocalitàDati]![IdLocalità] AS IdLocalità
FROM
  ImportOnlineNew
WHERE
  (
    (
      (
        DatePart(
          "yyyy", [ImportOnlinenew]![DataNascita1]
        )
      ) > 0
    )
  );
