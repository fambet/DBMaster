CREATE TABLE [QuotaPerGara] (
  [IdLocalità] LONG CONSTRAINT [LocalitàQuotaPerGara] REFERENCES [Località] ([IdLocalità]) ON UPDATE CASCADE  ON DELETE CASCADE ,
  [NumGare] SHORT,
  [Staffetta] BIT,
  [Importo] SINGLE,
   CONSTRAINT [PrimaryKey] PRIMARY KEY ([IdLocalità], [NumGare], [Staffetta])
)
