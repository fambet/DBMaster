UPDATE
  TempiRecord
SET
  TempiRecord.Atleti = ConcatRelated(
    "Atleta", "AnnoRif", "", "TempiRecordAtleti",
    "Idrecord = " & [IdRecord] & " and IdLocalità = " & [IdLocalità]
  );
