/*
  Warnings:

  - Added the required column `sequence` to the `RunLog` table without a default value. This is not possible if the table is not empty.

*/
-- AlterTable
ALTER TABLE `runlog` ADD COLUMN `app` VARCHAR(64) NOT NULL DEFAULT 'email-document-processor',
    ADD COLUMN `attachmentId` VARCHAR(255) NULL,
    ADD COLUMN `details` JSON NULL,
    ADD COLUMN `emailDate` DATETIME(3) NULL,
    ADD COLUMN `emailSubject` TEXT NULL,
    ADD COLUMN `environment` VARCHAR(32) NOT NULL DEFAULT 'development',
    ADD COLUMN `eventType` VARCHAR(32) NULL,
    ADD COLUMN `fileCategory` VARCHAR(32) NULL,
    ADD COLUMN `fileExt` VARCHAR(32) NULL,
    ADD COLUMN `fileName` VARCHAR(512) NULL,
    ADD COLUMN `filePath` VARCHAR(1024) NULL,
    ADD COLUMN `fileSize` BIGINT NULL,
    ADD COLUMN `formatted` TEXT NULL,
    ADD COLUMN `host` VARCHAR(255) NULL,
    ADD COLUMN `logKey` VARCHAR(64) NULL,
    ADD COLUMN `logValue` TEXT NULL,
    ADD COLUMN `messageId` VARCHAR(255) NULL,
    ADD COLUMN `mimeType` VARCHAR(255) NULL,
    ADD COLUMN `phase` VARCHAR(64) NULL,
    ADD COLUMN `pid` INTEGER NULL,
    ADD COLUMN `scope` VARCHAR(32) NULL,
    ADD COLUMN `sequence` BIGINT NOT NULL,
    ADD COLUMN `step` VARCHAR(32) NULL,
    ADD COLUMN `summary` TEXT NULL;

-- CreateIndex
CREATE INDEX `idx_runlog_runid_sequence` ON `RunLog`(`runId`, `sequence`);

-- CreateIndex
CREATE INDEX `idx_runlog_scope_loggedat` ON `RunLog`(`scope`, `loggedAt`);

-- CreateIndex
CREATE INDEX `idx_runlog_eventtype_loggedat` ON `RunLog`(`eventType`, `loggedAt`);

-- CreateIndex
CREATE INDEX `idx_runlog_filename_loggedat` ON `RunLog`(`fileName`, `loggedAt`);

-- CreateIndex
CREATE INDEX `idx_runlog_filecategory_loggedat` ON `RunLog`(`fileCategory`, `loggedAt`);

-- CreateIndex
CREATE INDEX `idx_runlog_messageid_loggedat` ON `RunLog`(`messageId`, `loggedAt`);
