CREATE TABLE [Errori_Impiscrizioni] (
  [CodiceAtleta] VARCHAR (9),
  [Atleta] VARCHAR (255),
  [Sesso] VARCHAR (255),
  [Anno] SHORT,
  [Categoria] SHORT,
  [Gara] VARCHAR (255),
  [Min] SHORT,
  [Sec] SHORT,
  [Cent] SHORT,
  [Id] AUTOINCREMENT,
  [CodSocietà] VARCHAR (10),
  [IdLocalità] LONG,
  [Società] VARCHAR (60),
  [Errore] VARCHAR (255),
  [DataNascita] DATETIME,
  [AtletiStaffetta] VARCHAR (255)
)
