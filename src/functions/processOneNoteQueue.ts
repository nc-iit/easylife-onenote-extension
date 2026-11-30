import { app, InvocationContext } from "@azure/functions";
import { executeProvisioning } from "./provisionOneNoteTemplate";
import { PROVISIONING_QUEUE, QueuedJob, runQueuedProvisioning } from "../services/provisioningQueue";

export async function processOneNoteQueue(message: QueuedJob, context: InvocationContext): Promise<void> {
  await runQueuedProvisioning(message, context, executeProvisioning);
}

app.storageQueue("processOneNoteQueue", {
  queueName: PROVISIONING_QUEUE,
  connection: "AzureWebJobsStorage",
  handler: processOneNoteQueue,
});
