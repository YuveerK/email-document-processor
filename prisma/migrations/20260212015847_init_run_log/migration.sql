-- CreateTable
CREATE TABLE `RunLog` (
    `id` BIGINT NOT NULL AUTO_INCREMENT,
    `runId` VARCHAR(64) NOT NULL,
    `level` VARCHAR(10) NOT NULL,
    `message` TEXT NOT NULL,
    `loggedAt` DATETIME(3) NOT NULL DEFAULT CURRENT_TIMESTAMP(3),
    `createdAt` DATETIME(3) NOT NULL DEFAULT CURRENT_TIMESTAMP(3),

    INDEX `idx_runlog_runid_loggedat`(`runId`, `loggedAt`),
    INDEX `idx_runlog_level_loggedat`(`level`, `loggedAt`),
    PRIMARY KEY (`id`)
) DEFAULT CHARACTER SET utf8mb4 COLLATE utf8mb4_unicode_ci;
