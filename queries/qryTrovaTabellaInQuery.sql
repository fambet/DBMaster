SELECT DISTINCT
  MSysObjects.Name
FROM
  MSysQueries
  INNER JOIN MSysObjects ON MSysQueries.ObjectId = MSysObjects.Id
WHERE
  (
    (
      (MSysQueries.Name1) Like "*" & [TableName] & "*"
    )
  )
  OR (
    (
      (MSysQueries.Name2) Like "*" & [TableName] & "*"
    )
  );
