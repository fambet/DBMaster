CREATE TABLE [Ricevute] (
  [Id] AUTOINCREMENT CONSTRAINT [PrimaryKey] PRIMARY KEY UNIQUE NOT NULL,
  [Idlocalità] LONG CONSTRAINT [LocalitàRicevute] REFERENCES [Località] ([IdLocalità]) ON UPDATE CASCADE  ON DELETE CASCADE ,
  [DescLocalità] VARCHAR (150),
  [CodSocietà] VARCHAR (15),
  [Società] VARCHAR (255),
  [DescIscrizione] VARCHAR (30),
  [Numero] LONG,
  [QuotaPerGara] SINGLE,
  [ImportoTot] SINGLE,
  [Pagato] BIT,
  [ImportoVersato] SINGLE,
  [Staffetta] BIT,
  [Progressivo] SHORT,
  [DescRicevuta] VARCHAR (50)
)
