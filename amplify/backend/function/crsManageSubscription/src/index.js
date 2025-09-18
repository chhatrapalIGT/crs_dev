"use strict";
var __importDefault = (this && this.__importDefault) || function (mod) {
    return (mod && mod.__esModule) ? mod : { "default": mod };
};
Object.defineProperty(exports, "__esModule", { value: true });
exports.handler = void 0;
// @ts-ignore
const axios_1 = __importDefault(require("axios"));
// @ts-ignore
const dist_1 = require("/opt/dist");
// @ts-ignore
const logger_1 = require("@aws-lambda-powertools/logger");
const logger = new logger_1.Logger({ serviceName: "subscription" });
const handler = async (event) => {
    console.log(`EVENT: ${JSON.stringify(event)}`);
    return await manageSubscriptions(event);
};
exports.handler = handler;
const manageSubscriptions = async (event) => {
    let responseData;
    const { pool, secretValues } = await (0, dist_1.pgConnection)();
    try {
        const accessToken = await getAccessToken(secretValues);
        const existingSubscriptions = await getExistingSubscriptions(accessToken, secretValues);
        const workspaceEmails = await getWorkspaceEmails(pool);
        let newsub = [];
        const maxExpirationMinutes = 10070;
        const newExpirationDateTime = new Date(Date.now() + maxExpirationMinutes * 60 * 1000).toISOString();
        const subscriptionPromises = workspaceEmails.map(async (email) => {
            const existingSubscription = existingSubscriptions.find((sub) => sub.resource.includes(email));
            if (existingSubscription) {
                return renewSubscription(accessToken, existingSubscription.id, newExpirationDateTime, secretValues);
            }
            else {
                newsub.push(email);
                return createSubscription(accessToken, email, newExpirationDateTime, secretValues);
            }
        });
        const results = await Promise.allSettled(subscriptionPromises);
        const renewed = results.filter((r) => r.status === "fulfilled" && r.value.action === "renewed").length;
        const created = results.filter((r) => r.status === "fulfilled" && r.value.action === "created").length;
        const failed = results.filter((r) => r.status === "fulfilled" && r.value.action === "failed").length;
        logger.info("response", {
            data: {
                message: "Subscription management process completed",
                renewedSubscriptions: renewed,
                createdSubscriptions: created,
                failedOperations: failed,
            },
        }, { function_name: "crsOutlook_manageSubscriptions" });
        responseData = (0, dist_1.responseWrapper)(null, {
            message: "Subscription management process completed",
            renewedSubscriptions: renewed,
            createdSubscriptions: created,
            failedOperations: failed,
        }, null, null);
    }
    catch (error) {
        logger.error("error", {
            error: error,
        }, { function_name: "crsOutlook_manageSubscriptions" });
        responseData = (0, dist_1.responseWrapper)({ success: false, message: error.message }, null, null, null, error.statusCode || 400);
    }
    (0, dist_1.closeConnection)(pool);
    return responseData;
};
const getAccessToken = async (secretValues) => {
    const tokenResponse = await axios_1.default.post(secretValues.microsoftTokenGenerateUrl, new URLSearchParams({
        client_id: secretValues.clientId,
        scope: secretValues.scope,
        client_secret: secretValues.clientSecret,
        grant_type: secretValues.grantType,
    }), {
        headers: {
            "Content-Type": "application/x-www-form-urlencoded",
        },
    });
    return tokenResponse.data.access_token;
};
const getExistingSubscriptions = async (accessToken, secretValues) => {
    let allData = [];
    let url = `${secretValues.microsoftUrl}/subscriptions`;
    while (true) {
        let isNextPage = null;
        const response = await axios_1.default.get(url, {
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
const getWorkspaceEmails = async (pool) => {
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
        return result.rows.map((row) => row.officeEmail);
    }
    finally {
        client.release();
    }
};
const renewSubscription = async (accessToken, subscriptionId, newExpirationDateTime, secretValues) => {
    try {
        const response = await axios_1.default.patch(`${secretValues.microsoftUrl}/subscriptions/${subscriptionId}`, { expirationDateTime: newExpirationDateTime }, {
            headers: {
                Authorization: `Bearer ${accessToken}`,
                "Content-Type": "application/json",
            },
        });
        await subscription(response.data.resource, // email
        response.data.id, // subscriptionId
        response.data, // subscriptionData
        "renewed" // subscriptionStatus
        );
        return { action: "renewed", id: subscriptionId };
    }
    catch (error) {
        console.error(`Error renewing subscription ${subscriptionId}:`, error.response ? error.response.data : error.message);
        return { action: "failed", id: subscriptionId, error: error.message };
    }
};
const createSubscription = async (accessToken, email, expirationDateTime, secretValues) => {
    try {
        const response = await axios_1.default.post(`${secretValues.microsoftUrl}/subscriptions`, {
            changeType: "created,updated,deleted",
            notificationUrl: secretValues.microsoftNotificationUrl,
            resource: `/users/${email}/calendar/events`,
            expirationDateTime: expirationDateTime,
            clientState: "secretClientValue",
        }, {
            headers: {
                Authorization: `Bearer ${accessToken}`,
                "Content-Type": "application/json",
            },
        });
        await subscription(response.data.resource, // email
        response.data.id, // subscriptionId
        response.data, // subscriptionData
        "created" // subscriptionStatus
        );
        return { action: "created", id: response.data.id };
    }
    catch (error) {
        console.error(`Error creating subscription for ${email}:`, error.response ? error.response.data : error.message);
        return { action: "failed", email, error: error.message };
    }
};
const subscription = async (email, subscriptionId, subscriptionData, subscriptionStatus) => {
    const { pool } = await (0, dist_1.pgConnection)();
    try {
        subscriptionData = JSON.stringify(subscriptionData);
        await pool.query(`INSERT INTO "CRS"."roomSubscription"("email", "subscriptionId", "subscriptionData","subscriptionStatus")
       VALUES ($1, $2, $3, $4)
       ON CONFLICT ("subscriptionId") 
       DO UPDATE 
       SET "email" = EXCLUDED."email", "subscriptionId" = EXCLUDED."subscriptionId", "subscriptionData" = EXCLUDED."subscriptionData","subscriptionStatus" = EXCLUDED."subscriptionStatus"`, [email, subscriptionId, subscriptionData, subscriptionStatus]);
        logger.info("response", { data: "Subscription data saved successfully" }, { function_name: "crsManageSubscription_subscription" });
        (0, dist_1.closeConnection)(pool);
        return { success: true, message: "Subscription data saved successfully" };
    }
    catch (error) {
        logger.error("error", {
            error: error,
        }, { function_name: "crsManageSubscription_subscription" });
        (0, dist_1.closeConnection)(pool);
        return {
            success: false,
            message: error.message || "Failed to save subscription data",
        };
    }
};
