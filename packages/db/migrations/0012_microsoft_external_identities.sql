CREATE TABLE `external_identities` (
	`id` text PRIMARY KEY NOT NULL,
	`provider` text NOT NULL,
	`tenant_id` text NOT NULL,
	`object_id` text NOT NULL,
	`user_id` text NOT NULL,
	`created_at` text NOT NULL,
	FOREIGN KEY (`user_id`) REFERENCES `users`(`id`) ON UPDATE no action ON DELETE cascade
);
--> statement-breakpoint
CREATE UNIQUE INDEX `external_identities_subject` ON `external_identities` (`provider`,`tenant_id`,`object_id`);--> statement-breakpoint
CREATE UNIQUE INDEX `external_identities_provider_user` ON `external_identities` (`provider`,`user_id`);--> statement-breakpoint
CREATE INDEX `external_identities_user` ON `external_identities` (`user_id`);