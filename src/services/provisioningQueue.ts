import { createHash } from "node:crypto";
import { InvocationContext } from "@azure/functions";
import { BlobServiceClient } from "@azure/storage-blob";
import { QueueServiceClient } from "@azure/storage-queue";
import type { ProvisioningJob } from "../functions/provisionOneNoteTemplate";

export const PROVISIONING_QUEUE = "onenote-provisioning";
const STATE_CONTAINER = "onenote-provisioning-state";

export interface QueuedJob {
  version: 1;
  jobId: string;
  job: ProvisioningJob;
}

export function getJobId(job: ProvisioningJob): string {
  return createHash("sha256").update(JSON.stringify(job)).digest("hex");
}

function storageClients(): { queues: QueueServiceClient; blobs: BlobServiceClient } {
  const connection = process.env.AzureWebJobsStorage;
  if (!connection) {
    throw new Error("AzureWebJobsStorage must be a storage connection string for asynchronous provisioning.");
  }
  return {
    queues: QueueServiceClient.fromConnectionString(connection),
    blobs: BlobServiceClient.fromConnectionString(connection),
  };
}

export async function enqueueProvisioning(job: ProvisioningJob): Promise<string> {
  const { queues, blobs } = storageClients();
  const queue = queues.getQueueClient(PROVISIONING_QUEUE);
  const container = blobs.getContainerClient(STATE_CONTAINER);
  await container.createIfNotExists();
  await queue.createIfNotExists();
  const jobId = getJobId(job);
  const message: QueuedJob = { version: 1, jobId, job };
  await queue.sendMessage(Buffer.from(JSON.stringify(message), "utf8").toString("base64"));
  return jobId;
}

export async function runQueuedProvisioning(
  message: QueuedJob,
  context: InvocationContext,
  execute: (job: ProvisioningJob, context: InvocationContext) => Promise<{ status?: number }>
): Promise<void> {
  if (
    !message || message.version !== 1 || !message.job ||
    typeof message.job.targetGroupId !== "string" ||
    message.jobId !== getJobId(message.job)
  ) {
    throw new Error("Invalid OneNote provisioning queue message.");
  }

  const { blobs } = storageClients();
  const container = blobs.getContainerClient(STATE_CONTAINER);
  const groupKey = createHash("sha256").update(message.job.targetGroupId.toLowerCase()).digest("hex");
  const lockBlob = container.getBlockBlobClient(`locks/${groupKey}`);
  const completionBlob = container.getBlockBlobClient(`completed/${message.jobId}`);
  await lockBlob.upload("", 0, { conditions: { ifNoneMatch: "*" } }).catch((err: { statusCode?: number }) => {
    if (err.statusCode !== 409 && err.statusCode !== 412) throw err;
  });

  const lease = lockBlob.getBlobLeaseClient();
  await lease.acquireLease(60);
  let leaseError: unknown;
  const renew = setInterval(() => {
    void lease.renewLease().catch((err: unknown) => {
      leaseError = err;
      context.error(`Failed to renew OneNote provisioning lease for job ${message.jobId}`, err);
    });
  }, 20_000);

  try {
    if (await completionBlob.exists()) {
      context.log(`Skipping already completed OneNote provisioning job ${message.jobId}.`);
      return;
    }

    context.log(`Starting OneNote provisioning job ${message.jobId} for group ${message.job.targetGroupId}.`);
    const result = await execute(message.job, context);
    if ((result.status ?? 200) >= 400) {
      throw new Error(`OneNote provisioning job ${message.jobId} failed with HTTP status ${result.status}.`);
    }
    if (leaseError) {
      throw new Error(`OneNote provisioning job ${message.jobId} lost its lock; completion was not recorded.`);
    }
    await completionBlob.upload("", 0, { conditions: { ifNoneMatch: "*" } });
    context.log(`Completed OneNote provisioning job ${message.jobId} for group ${message.job.targetGroupId}.`);
  } finally {
    clearInterval(renew);
    await lease.releaseLease();
  }
}
