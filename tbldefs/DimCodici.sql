CREATE TABLE [DimCodici] (
  [DimCodiceAtleta] SHORT,
  [DimCodiceSocietà] SHORT,
  [DimNumCodiceAtleta] SHORT,
  [DimNumCodiceSocietà] SHORT,
  [Regione] VARCHAR (5),
  [CodiciDefinitivi] BIT,
  [IdOrganismo] VARCHAR (50),
  [PrefissoCodici] VARCHAR (1),
  [CodiceFittizio] VARCHAR (6),
  [LogoInizio] VARCHAR (50),
  [FileDatiOrig] VARCHAR (20),
  [FileStoricoOrig] VARCHAR (20),
  [NomeFileDati] VARCHAR (50),
  [PercorsoFileDati] VARCHAR (50),
  [NomeFileStorico] VARCHAR (50),
  [PercorsoFileStorico] VARCHAR (50)
)
