ALTER TABLE "review_rows" ADD COLUMN "removed_reason" text;--> statement-breakpoint
ALTER TABLE "review_rows" ADD COLUMN "removed_at" timestamp with time zone;--> statement-breakpoint
ALTER TABLE "review_rows" ADD COLUMN "removed_by" text;--> statement-breakpoint
ALTER TABLE "review_rows" ADD COLUMN "status_before_removal" text;