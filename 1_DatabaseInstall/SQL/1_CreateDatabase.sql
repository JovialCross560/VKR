/*
====================================================================
    Nemesida -- Система идентификации лиц опасных категорий
    Скрипт 1: Создание базы данных
    
    СУБД: SQL Server 2012 R2 Standard
    Дата: 2026-04-12
====================================================================
*/

USE [master];
GO

-- ============================================================
-- Проверка: если БД уже существует -- удаляем
-- ============================================================
IF EXISTS (SELECT [name] FROM sys.databases WHERE [name] = N'Nemesida')
BEGIN
    -- Завершаем все активные подключения
    ALTER DATABASE [Nemesida] SET SINGLE_USER WITH ROLLBACK IMMEDIATE;
    DROP DATABASE [Nemesida];
    PRINT N'[INFO] Существующая база данных [Nemesida] удалена.';
END
GO

-- ============================================================
-- Создание базы данных Nemesida
-- ============================================================
CREATE DATABASE [Nemesida]
ON PRIMARY
(
    NAME       = N'Nemesida_Data',
    FILENAME   = N'C:\SQLData\Nemesida_Data.mdf',
    SIZE       = 100MB,
    MAXSIZE    = UNLIMITED,
    FILEGROWTH = 50MB
)
LOG ON
(
    NAME       = N'Nemesida_Log',
    FILENAME   = N'C:\SQLData\Nemesida_Log.ldf',
    SIZE       = 50MB,
    MAXSIZE    = 2GB,
    FILEGROWTH = 25MB
);
GO

PRINT N'[INFO] База данных [Nemesida] успешно создана.';
GO

-- ============================================================
-- Настройки базы данных
-- ============================================================
ALTER DATABASE [Nemesida] SET RECOVERY FULL;
ALTER DATABASE [Nemesida] SET AUTO_CLOSE OFF;
ALTER DATABASE [Nemesida] SET AUTO_SHRINK OFF;
ALTER DATABASE [Nemesida] SET READ_COMMITTED_SNAPSHOT ON;
GO

PRINT N'[INFO] Настройки базы данных применены.';
GO

-- ============================================================
-- Переключаемся на созданную БД
-- ============================================================
USE [Nemesida];
GO

PRINT N'[INFO] Скрипт 1_CreateDatabase.sql выполнен успешно.';
GO