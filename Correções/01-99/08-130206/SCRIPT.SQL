CREATE TABLE [ConfiguradorLayout_Header] (
	[CodigoLayout] [int] IDENTITY (1, 1) NOT NULL ,
	[Modulo] [int] NULL ,
	[Componente] [int] NULL ,
	[IdComponente] [int] NULL ,
	[Loja] [int] NULL ,
	CONSTRAINT [PK_ConfiguradorLayout_Header] PRIMARY KEY  CLUSTERED 
	(
		[CodigoLayout]
	)  ON [PRIMARY] 
) ON [PRIMARY]
GO


CREATE TABLE [ConfiguradorLayout_Detail_Grid] (
	[id] [int] IDENTITY (1, 1) NOT NULL ,
	[IdLayout] [int] NULL ,
	[NomeColuna] [varchar] (50) COLLATE Latin1_General_CI_AS NULL ,
	[NomeCampo] [varchar] (50) COLLATE Latin1_General_CI_AS NULL ,
	[TamanhoColuna] [money] NULL ,
	[Ordem] [int] NULL ,
	[Visivel] [bit] NULL ,
	CONSTRAINT [FK_ConfiguradorLayout_Detail_Grid_ConfiguradorLayout_Header] FOREIGN KEY 
	(
		[IdLayout]
	) REFERENCES [ConfiguradorLayout_Header] (
		[CodigoLayout]
	)
) ON [PRIMARY]
GO


