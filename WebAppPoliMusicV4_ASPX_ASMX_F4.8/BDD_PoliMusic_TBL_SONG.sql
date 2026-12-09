-- Script de apoyo: crea la BDD_PoliMusic con TBL_SONG y el usuario usr_polimusic
-- (solo si aún no lo tienes de los laboratorios anteriores)
IF DB_ID('BDD_PoliMusic') IS NULL
    CREATE DATABASE BDD_PoliMusic;
GO
USE BDD_PoliMusic;
GO
IF OBJECT_ID('dbo.TBL_SONG') IS NULL
BEGIN
    CREATE TABLE dbo.TBL_SONG (
        ID_SONG   INT IDENTITY(1,1) PRIMARY KEY,
        SONG_NAME NVARCHAR(100) NOT NULL,
        SONG_PATH NVARCHAR(250) NOT NULL,
        PLAYS     INT NULL DEFAULT 0
    );
    INSERT INTO dbo.TBL_SONG (SONG_NAME, SONG_PATH, PLAYS) VALUES
        ('Adventure', '../songFiles/bensound-adventure.mp3', 0),
        ('Dreams',    '../songFiles/bensound-dreams.mp3',    1),
        ('Energy',    '../songFiles/bensound-energy.mp3',    2),
        ('Scifi',     '../songFiles/bensound-scifi.mp3',     3),
        ('Tomorrow',  '../songFiles/bensound-tomorrow.mp3',  4);
END
GO
-- Login/usuario SQL usado en el Web.config (requiere autenticación mixta)
IF NOT EXISTS (SELECT 1 FROM sys.server_principals WHERE name = 'usr_polimusic')
    CREATE LOGIN usr_polimusic WITH PASSWORD = 'Politecnica1', CHECK_POLICY = OFF;
GO
IF NOT EXISTS (SELECT 1 FROM sys.database_principals WHERE name = 'usr_polimusic')
BEGIN
    CREATE USER usr_polimusic FOR LOGIN usr_polimusic;
    ALTER ROLE db_owner ADD MEMBER usr_polimusic;
END
GO
