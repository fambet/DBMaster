INSERT INTO TempiRecordImp (
  IdLocalità, Cat, Sesso, Gara, Atleta,
  Societa, Tempo, AnnoRif, Localita,
  DataRif, Vasca
)
SELECT
  Forms!ImpostaLocalitàMeeting!CercaLocalità AS IdLocalità,
  ImportRecordXls.Cat,
  ImportRecordXls.Sesso,
  ImportRecordXls.Gara,
  ImportRecordXls.Atleta,
  ImportRecordXls.Societa,
  ImportRecordXls.Tempo,
  ImportRecordXls.AnnoRif,
  ImportRecordXls.Localita,
  ImportRecordXls.DataRif,
  ImportRecordXls.Vasca
FROM
  ImportRecordXls
WHERE
  (
    (
      (ImportRecordXls.Cat) Is Not Null
    )
  );
