const test = require("node:test");
const assert = require("node:assert/strict");
const { BlobServiceClient } = require("@azure/storage-blob");
const { QueueServiceClient } = require("@azure/storage-queue");
const { getJobId, enqueueProvisioning, runQueuedProvisioning } = require("../dist/src/services/provisioningQueue");
const { HttpRequest } = require("@azure/functions");
const { provisionOneNoteTemplate } = require("../dist/src/functions/provisionOneNoteTemplate");

const originalBlob = BlobServiceClient.fromConnectionString;
const originalQueue = QueueServiceClient.fromConnectionString;
const originalConnection = process.env.AzureWebJobsStorage;
const originalAsync = process.env.ONENOTE_ASYNC_ENABLED;
const blobs = new Set();
const leases = new Set();
const messages = [];
const context = { log() {}, error() {}, warn() {} };
const job = {
  targetGroupId: "group-1",
  requestId: "request-1",
  templateSiteUrls: ["https://example.sharepoint.com/sites/template"],
  templateGroupIds: [],
  notebookNames: ["Notes"],
  templateSectionNames: ["Status meeting"],
  targetSectionNames: ["@default"],
  targetNotebookNames: [],
  tabValues: [],
  tabType: "onenote",
  removeTabNames: [],
  removeTargetSectionNames: [],
};

test.before(() => {
  process.env.AzureWebJobsStorage = "test";
  BlobServiceClient.fromConnectionString = () => ({
    getContainerClient: () => ({
      createIfNotExists: async () => {},
      getBlockBlobClient: (name) => ({
        upload: async () => {
          if (blobs.has(name)) throw Object.assign(new Error("exists"), { statusCode: 412 });
          blobs.add(name);
        },
        exists: async () => blobs.has(name),
        getBlobLeaseClient: () => ({
          acquireLease: async () => {
            if (leases.has(name)) throw new Error("lease already held");
            leases.add(name);
          },
          renewLease: async () => {},
          releaseLease: async () => { leases.delete(name); },
        }),
      }),
    }),
  });
  QueueServiceClient.fromConnectionString = () => ({
    getQueueClient: () => ({
      createIfNotExists: async () => {},
      sendMessage: async (message) => { messages.push(message); },
    }),
  });
});

test.after(() => {
  BlobServiceClient.fromConnectionString = originalBlob;
  QueueServiceClient.fromConnectionString = originalQueue;
  if (originalConnection === undefined) delete process.env.AzureWebJobsStorage;
  else process.env.AzureWebJobsStorage = originalConnection;
  if (originalAsync === undefined) delete process.env.ONENOTE_ASYNC_ENABLED;
  else process.env.ONENOTE_ASYNC_ENABLED = originalAsync;
});

test.beforeEach(() => {
  blobs.clear();
  leases.clear();
  messages.length = 0;
});

test("enqueues a base64 encoded, deterministic job without the webhook payload", async () => {
  const id = await enqueueProvisioning(job);
  assert.equal(id, getJobId(job));
  const queued = JSON.parse(Buffer.from(messages[0], "base64").toString("utf8"));
  assert.deepEqual(queued, { version: 1, jobId: id, job });
});

test("webhook responds 202 only after the message is queued", async () => {
  process.env.ONENOTE_ASYNC_ENABLED = "true";
  const request = new HttpRequest({
    method: "POST",
    url: "http://localhost/api/onenote-template?templateSiteUrl=https%3A%2F%2Fexample.sharepoint.com%2Fsites%2Ftemplate&templateNotebookName=Notes",
    headers: { "content-type": "application/json" },
    body: { string: JSON.stringify({ group: { id: "group-1", easylife365_group: { requestId: "request-1" } } }) },
  });
  const response = await provisionOneNoteTemplate(request, context);
  assert.equal(response.status, 202);
  assert.equal(messages.length, 1);
  const message = JSON.parse(Buffer.from(messages[0], "base64").toString("utf8"));
  assert.equal(message.job.targetGroupId, "group-1");
  assert.equal(message.job.requestId, "request-1");
});

test("webhook reports an error when the queue cannot accept the message", async () => {
  process.env.ONENOTE_ASYNC_ENABLED = "true";
  const queueFactory = QueueServiceClient.fromConnectionString;
  QueueServiceClient.fromConnectionString = () => ({
    getQueueClient: () => ({
      createIfNotExists: async () => {},
      sendMessage: async () => { throw new Error("storage unavailable"); },
    }),
  });
  try {
    const request = new HttpRequest({
      method: "POST",
      url: "http://localhost/api/onenote-template?templateSiteUrl=https%3A%2F%2Fexample.sharepoint.com%2Fsites%2Ftemplate",
      headers: { "content-type": "application/json" },
      body: { string: JSON.stringify({ group: { id: "group-1" } }) },
    });
    const response = await provisionOneNoteTemplate(request, context);
    assert.equal(response.status, 503);
  } finally {
    QueueServiceClient.fromConnectionString = queueFactory;
  }
});

test("asynchronous mode explicitly rejects notebook cloning", async () => {
  process.env.ONENOTE_ASYNC_ENABLED = "true";
  const request = new HttpRequest({
    method: "POST",
    url: "http://localhost/api/onenote-template?templateSiteUrl=https%3A%2F%2Fexample.sharepoint.com%2Fsites%2Ftemplate&targetNotebookName=Copy",
    headers: { "content-type": "application/json" },
    body: { string: JSON.stringify({ group: { id: "group-1" } }) },
  });
  const response = await provisionOneNoteTemplate(request, context);
  assert.equal(response.status, 400);
  assert.equal(messages.length, 0);
});

test("a changed request or configuration has a different job ID", () => {
  assert.notEqual(getJobId(job), getJobId({ ...job, requestId: "request-2" }));
  assert.notEqual(getJobId(job), getJobId({ ...job, targetSectionNames: ["Other"] }));
});

test("a completed job is not applied twice", async () => {
  const message = { version: 1, jobId: getJobId(job), job };
  let executions = 0;
  const execute = async () => { executions++; return { status: 200 }; };
  await runQueuedProvisioning(message, context, execute);
  await runQueuedProvisioning(message, context, execute);
  assert.equal(executions, 1);
});

test("failed execution is retried rather than marked completed", async () => {
  const message = { version: 1, jobId: getJobId(job), job };
  await assert.rejects(runQueuedProvisioning(message, context, async () => ({ status: 500 })), /failed/);
  assert.equal(blobs.has(`completed/${message.jobId}`), false);
  let retried = false;
  await runQueuedProvisioning(message, context, async () => { retried = true; return { status: 200 }; });
  assert.equal(retried, true);
});

test("parallel jobs for the same group cannot execute concurrently", async () => {
  const message = { version: 1, jobId: getJobId(job), job };
  let unblock;
  let started;
  const entered = new Promise((resolve) => { started = resolve; });
  const pending = runQueuedProvisioning(message, context, async () => {
    started();
    await new Promise((resolve) => { unblock = resolve; });
    return { status: 200 };
  });
  await entered;
  await assert.rejects(runQueuedProvisioning(message, context, async () => ({ status: 200 })), /lease already held/);
  unblock();
  await pending;
});

test("invalid or tampered queue messages fail without running", async () => {
  await assert.rejects(
    runQueuedProvisioning({ version: 1, jobId: "wrong", job }, context, async () => ({ status: 200 })),
    /Invalid/
  );
});
