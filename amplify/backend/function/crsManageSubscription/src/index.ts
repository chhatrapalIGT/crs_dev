// @ts-ignore
import axios from "axios";
// @ts-ignore
import { responseWrapper, pgConnection, closeConnection } from "/opt/dist";
import {
  Context,
  APIGatewayProxyHandler,
  APIGatewayEvent,
  APIGatewayProxyResult,
  // @ts-ignore
} from "aws-lambda";
// @ts-ignore
import { Logger } from "@aws-lambda-powertools/logger";
const logger = new Logger({ serviceName: "subscription" });
export const handler: APIGatewayProxyHandler = async (event: Event) => {
  console.log(`EVENT: ${JSON.stringify(event)}`);
  return await manageSubscriptions(event);
};

const manageSubscriptions = async (
  event: APIGatewayEvent
): Promise<APIGatewayProxyResult> => {
  let responseData: APIGatewayProxyResult;
  const { pool, secretValues } = await pgConnection();
  try {
    const accessToken = await getAccessToken(secretValues);
    const existingSubscriptions = await getExistingSubscriptions(
      accessToken,
      secretValues
    );

    const workspaceEmails = await getWorkspaceEmails(pool);

    let newsub: any = [];
    const maxExpirationMinutes = 10070;
    const newExpirationDateTime = new Date(
      Date.now() + maxExpirationMinutes * 60 * 1000
    ).toISOString();

    const subscriptionPromises = workspaceEmails.map(async (email) => {
      const existingSubscription = existingSubscriptions.find(
        (sub: { resource: string | string[] }) => sub.resource.includes(email)
      );

      if (existingSubscription) {
        return renewSubscription(
          accessToken,
          existingSubscription.id,
          newExpirationDateTime,
          secretValues
        );
      } else {
        newsub.push(email);
        return createSubscription(
          accessToken,
          email,
          newExpirationDateTime,
          secretValues
        );
      }
    });

    const results = await Promise.allSettled(subscriptionPromises);

    const renewed = results.filter(
      (r) => r.status === "fulfilled" && r.value.action === "renewed"
    ).length;
    const created = results.filter(
      (r) => r.status === "fulfilled" && r.value.action === "created"
    ).length;
    const failed = results.filter(
      (r) => r.status === "fulfilled" && r.value.action === "failed"
    ).length;

    logger.info(
      "response",
      {
        data: {
          message: "Subscription management process completed",
          renewedSubscriptions: renewed,
          createdSubscriptions: created,
          failedOperations: failed,
        },
      },
      { function_name: "crsOutlook_manageSubscriptions" }
    );
    responseData = responseWrapper(
      null,
      {
        message: "Subscription management process completed",
        renewedSubscriptions: renewed,
        createdSubscriptions: created,
        failedOperations: failed,
      },
      null,
      null
    );
  } catch (error: any) {
    logger.error(
      "error",
      {
        error: error,
      },
      { function_name: "crsOutlook_manageSubscriptions" }
    );
    responseData = responseWrapper(
      { success: false, message: error.message },
      null,
      null,
      null,
      error.statusCode || 400
    );
  }
  closeConnection(pool);
  return responseData;
};

const getAccessToken = async (secretValues: any): Promise<string> => {
  const tokenResponse = await axios.post(
    secretValues.microsoftTokenGenerateUrl,
    new URLSearchParams({
      client_id: secretValues.clientId,
      scope: secretValues.scope,
      client_secret: secretValues.clientSecret,
      grant_type: secretValues.grantType,
    }),
    {
      headers: {
        "Content-Type": "application/x-www-form-urlencoded",
      },
    }
  );

  return tokenResponse.data.access_token;
};

const getExistingSubscriptions = async (
  accessToken: string,
  secretValues: any
): Promise<any> => {
  let allData: any = [];
  let url = `${secretValues.microsoftUrl}/subscriptions`;
  while (true) {
    let isNextPage = null;
    const response = await axios.get(url, {
      headers: {
        Authorization: `Bearer ${accessToken}`,
        "Content-Type": "application/json",
      },
    });
    const data = response.data.value;
    allData = [...allData, ...data];
    isNextPage = response.data["@odata.nextLink"];

    if (!isNextPage) {
      break;
    }
    url = isNextPage;
  }
  return allData;
};

const getWorkspaceEmails = async (pool: any): Promise<string[]> => {
  const client = await pool.connect();
  try {
    const query = `
       SELECT DISTINCT COALESCE(w."primaryEmail", w."officeEmail") AS "officeEmail"
FROM "CRS".devices d
JOIN public.workspaces w ON d."workspaceId" = w.id
WHERE d."workspaceId" IS NOT NULL 
  AND (w."primaryEmail" IS NOT NULL OR w."officeEmail" IS NOT NULL);
      `;
    const result = await client.query(query);
    return result.rows.map((row: { officeEmail: string }) => row.officeEmail);
  } finally {
    client.release();
  }
};

const renewSubscription = async (
  accessToken: string,
  subscriptionId: string,
  newExpirationDateTime: string,
  secretValues: any
): Promise<any> => {
  try {
    const response = await axios.patch(
      `${secretValues.microsoftUrl}/subscriptions/${subscriptionId}`,
      { expirationDateTime: newExpirationDateTime },
      {
        headers: {
          Authorization: `Bearer ${accessToken}`,
          "Content-Type": "application/json",
        },
      }
    );
    await subscription(
      response.data.resource, // email
      response.data.id, // subscriptionId
      response.data, // subscriptionData
      "renewed" // subscriptionStatus
    );
    return { action: "renewed", id: subscriptionId };
  } catch (error: any) {
    console.error(
      `Error renewing subscription ${subscriptionId}:`,
      error.response ? error.response.data : (error as Error).message
    );
    return { action: "failed", id: subscriptionId, error: error.message };
  }
};

const createSubscription = async (
  accessToken: string,
  email: string,
  expirationDateTime: string,
  secretValues: any
): Promise<any> => {
  try {
    const response = await axios.post(
      `${secretValues.microsoftUrl}/subscriptions`,
      {
        changeType: "created,updated,deleted",
        notificationUrl: secretValues.microsoftNotificationUrl,
        resource: `/users/${email}/calendar/events`,
        expirationDateTime: expirationDateTime,
        clientState: "secretClientValue",
      },
      {
        headers: {
          Authorization: `Bearer ${accessToken}`,
          "Content-Type": "application/json",
        },
      }
    );
    await subscription(
      response.data.resource, // email
      response.data.id, // subscriptionId
      response.data, // subscriptionData
      "created" // subscriptionStatus
    );
    return { action: "created", id: response.data.id };
  } catch (error: any) {
    console.error(
      `Error creating subscription for ${email}:`,
      error.response ? error.response.data : (error as Error).message
    );
    return { action: "failed", email, error: error.message };
  }
};

const subscription = async (
  email: string,
  subscriptionId: string,
  subscriptionData: string,
  subscriptionStatus: string
): Promise<any> => {
  const { pool } = await pgConnection();
  try {
    subscriptionData = JSON.stringify(subscriptionData);
    await pool.query(
      `INSERT INTO "CRS"."roomSubscription"("email", "subscriptionId", "subscriptionData","subscriptionStatus")
       VALUES ($1, $2, $3, $4)
       ON CONFLICT ("subscriptionId") 
       DO UPDATE 
       SET "email" = EXCLUDED."email", "subscriptionId" = EXCLUDED."subscriptionId", "subscriptionData" = EXCLUDED."subscriptionData","subscriptionStatus" = EXCLUDED."subscriptionStatus"`,
      [email, subscriptionId, subscriptionData, subscriptionStatus]
    );
    logger.info(
      "response",
      { data: "Subscription data saved successfully" },
      { function_name: "crsManageSubscription_subscription" }
    );
    closeConnection(pool);
    return { success: true, message: "Subscription data saved successfully" };
  } catch (error: any) {
    logger.error(
      "error",
      {
        error: error,
      },
      { function_name: "crsManageSubscription_subscription" }
    );
    closeConnection(pool);
    return {
      success: false,
      message: error.message || "Failed to save subscription data",
    };
  }
};
