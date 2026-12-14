CREATE TABLE [RicevuteT2] (
  [Idlocalità] LONG,
  [DescLocalità] VARCHAR (255),
  [CodSocietà] VARCHAR (255),
  [Società] VARCHAR (255),
  [DescRicevuta] VARCHAR (50),
  [Staffetta] SHORT,
  [TipoGara] VARCHAR (255),
  [GruppoGare] SHORT,
  [QuotaPerGara] SINGLE,
  [Numero] LONG,
  [ImportoTot] DOUBLE,
  [DescIscrizione] VARCHAR (255),
  [Progressivo] LONG,
   CONSTRAINT [PrimaryKey] PRIMARY KEY ([Idlocalità], [CodSocietà], [Staffetta], [DescIscrizione])
)
