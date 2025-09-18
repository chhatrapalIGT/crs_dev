"use strict";
var __importDefault = (this && this.__importDefault) || function (mod) {
    return (mod && mod.__esModule) ? mod : { "default": mod };
};
Object.defineProperty(exports, "__esModule", { value: true });
exports.handler = void 0;
// @ts-ignore
const dist_1 = require("/opt/dist");
// @ts-ignore
const axios_1 = __importDefault(require("axios"));
// @ts-ignore
const logger_1 = require("@aws-lambda-powertools/logger");
const logger = new logger_1.Logger({ serviceName: "outlook-webhooks" });
const handler = async (event, context) => {
    var _a;
    context.callbackWaitsForEmptyEventLoop = false;
    try {
        if ((_a = event.queryStringParameters) === null || _a === void 0 ? void 0 : _a.validationToken) {
            return {
                statusCode: 200,
                headers: { "Content-Type": "text/plain" },
                body: event.queryStringParameters.validationToken,
            };
        }
        return await processWebhook(event);
    }
    catch (error) {
        return (0, dist_1.responseWrapper)({ success: false, message: error.message || error, error }, null, null, null, error.statusCode || 400);
    }
};
exports.handler = handler;
async function processWebhook(event) {
    const { pool, secretValues } = await (0, dist_1.pgConnection)();
    try {
        const userTokenData = JSON.parse(event.body);
        const meetingId = userTokenData.value[0].resourceData.id;
        const changeType = userTokenData.value[0].changeType;
        const resource = userTokenData.value[0].resource;
        if (changeType === "deleted") {
            await deleteMeeting(pool, meetingId);
            return (0, dist_1.responseWrapper)(null, JSON.stringify({
                success: true,
                message: `Meeting ${meetingId} deleted successfully.`,
            }), null, null, 200);
        }
        const token = await getToken(secretValues);
        const meetingData = await getMeetingData(secretValues, resource, token, meetingId, pool);
        if (meetingData.recurrence) {
            await handleRecurringMeeting(pool, meetingData, meetingId, token);
        }
        else {
            await handleSingleMeeting(pool, meetingData, meetingId, token);
        }
        return (0, dist_1.responseWrapper)(null, JSON.stringify({
            success: true,
            message: "Meeting data processed successfully.",
        }), null, null);
    }
    catch (error) {
        return (0, dist_1.responseWrapper)({ success: false, message: error.message }, null, null, null, error.statusCode || 400);
    }
    finally {
        (0, dist_1.closeConnection)(pool);
    }
}
async function getToken(secretValues) {
    const params = new URLSearchParams({
        client_id: secretValues.clientId,
        scope: secretValues.scope,
        client_secret: secretValues.clientSecret,
        grant_type: secretValues.grantType,
    });
    try {
        const response = await axios_1.default.post(secretValues.microsoftTokenGenerateUrl, params, {
            headers: { "Content-Type": "application/x-www-form-urlencoded" },
        });
        return `${response.data.token_type} ${response.data.access_token}`;
    }
    catch (error) {
        throw error;
    }
}
async function getMeetingData(secretValues, resource, token, meetingId, pool) {
    try {
        const response = await axios_1.default.get(`${secretValues.microsoftUrl}/${resource}`, {
            headers: {
                "Content-Type": "application/json",
                Authorization: token,
            },
        });
        if (response.status === 400 || response.status === 404) {
            await deleteMeeting(pool, meetingId);
        }
        return response.data;
    }
    catch (error) {
        throw error;
    }
}
async function getWorkspaceId(pool, email) {
    var _a;
    const result = await pool.query(`SELECT "id" 
     FROM "public"."workspaces" 
     WHERE UPPER("officeEmail") = UPPER($1) 
     OR UPPER("primaryEmail") = UPPER($1)`, [email]);
    if (!((_a = result.rows) === null || _a === void 0 ? void 0 : _a.length)) {
        throw new Error("No workspace found for the given email");
    }
    return result.rows[0].id;
}
async function getLocationEvents(token, locationEmail, startDate, endDate, limit = 1000) {
    // Adjust startDate by subtracting one day
    const adjustedStartDate = new Date(startDate);
    adjustedStartDate.setDate(adjustedStartDate.getDate() - 1);
    const formattedStartDate = adjustedStartDate.toISOString();
    // Adjust endDate by adding one day
    const adjustedEndDate = new Date(endDate);
    adjustedEndDate.setDate(adjustedEndDate.getDate() + 1);
    const formattedEndDate = adjustedEndDate.toISOString();
    const fetchAllEvents = async (url, collectedEvents = []) => {
        try {
            const response = await axios_1.default.get(url, {
                headers: {
                    Authorization: token,
                    "Content-Type": "application/json",
                },
            });
            const newEvents = collectedEvents.concat(response.data.value);
            if (response.data["@odata.nextLink"] && newEvents.length < limit) {
                return fetchAllEvents(response.data["@odata.nextLink"], newEvents);
            }
            return newEvents.slice(0, limit);
        }
        catch (error) {
            throw error;
        }
    };
    // Updated URL with adjusted dates
    const url = `https://graph.microsoft.com/v1.0/users/${locationEmail}/calendarView?startDateTime=${formattedStartDate}&endDateTime=${formattedEndDate}&$top=${limit}`;
    return fetchAllEvents(url);
}
async function handleRecurringMeeting(pool, meetingData, meetingId, token) {
    const locations = (meetingData === null || meetingData === void 0 ? void 0 : meetingData.locations) || [];
    if (!locations.length) {
        throw new Error("No location email found for the meeting");
    }
    const locationEvents = await Promise.all(locations.map(async (location) => {
        const locationEmail = location === null || location === void 0 ? void 0 : location.locationUri;
        if (!locationEmail)
            return [];
        try {
            const [workspaceId, events] = await Promise.all([
                getWorkspaceId(pool, locationEmail),
                getLocationEvents(token, locationEmail, meetingData.recurrence.range.startDate, meetingData.recurrence.range.endDate),
            ]);
            return events
                .filter((event) => event.seriesMasterId === meetingId &&
                !event.subject.startsWith("Canceled:"))
                .map((event) => ({
                meetingData: event,
                workspaceId,
                meetingId,
                startDateTime: new Date(event.start.dateTime),
                endDateTime: new Date(event.end.dateTime),
                email: locationEmail, // Add email to the event object
            }));
        }
        catch (error) {
            return [];
        }
    }));
    const flatEvents = locationEvents.flat();
    const existingMeetings = await getMeetingDataById(pool, meetingId);
    const { newMeetingsToAdd, updateMeetings, meetingsToRemove } = findMeetingsToProcess(flatEvents, existingMeetings);
    const processedEmails = new Set();
    const graphQLCalls = flatEvents.map((event) => {
        const identifier = event.email || event.workspaceId;
        if (!processedEmails.has(identifier)) {
            processedEmails.add(identifier);
            return callGraphQLApi(new Date().toISOString().split("T")[0], new Date().toISOString(), event.email, event.workspaceId);
        }
        return Promise.resolve();
    });
    await Promise.all(graphQLCalls);
    await Promise.all([
        ...newMeetingsToAdd.map((meeting) => insertMeeting(pool, meeting.meetingData, meeting.workspaceId, meeting.meetingId, meeting.startDateTime, meeting.endDateTime)),
        ...updateMeetings.map((meeting) => updateMeetingById(pool, meeting.meetingData, meeting.id, meeting.startDateTime, meeting.endDateTime)),
        deleteMeetingById(pool, meetingsToRemove),
    ]);
}
async function handleSingleMeeting(pool, meetingData, meetingId, token) {
    const locations = (meetingData === null || meetingData === void 0 ? void 0 : meetingData.locations) || [];
    if (!locations.length) {
        throw new Error("No location email found for the meeting");
    }
    const processedEmails = new Set();
    const graphQLCalls = [];
    const locationProcessing = locations.map(async (location) => {
        const locationEmail = location === null || location === void 0 ? void 0 : location.locationUri;
        if (!locationEmail)
            return null;
        try {
            const workspaceId = await getWorkspaceId(pool, locationEmail);
            if (!processedEmails.has(locationEmail)) {
                processedEmails.add(locationEmail);
                graphQLCalls.push(callGraphQLApi(new Date().toISOString().split("T")[0], new Date().toISOString(), locationEmail, workspaceId // Pass workspaceId to the GraphQL API
                ));
            }
            const locationEvents = await getLocationEvents(token, locationEmail, meetingData.start.dateTime, meetingData.end.dateTime);
            const meetingStillExists = locationEvents.some((event) => event.id === meetingId);
            return meetingStillExists
                ? {
                    workspaceId,
                    meetingData,
                    meetingId,
                    startDateTime: new Date(meetingData.start.dateTime),
                    endDateTime: new Date(meetingData.end.dateTime),
                }
                : null;
        }
        catch (error) {
            return null;
        }
    });
    const processingResults = await Promise.all(locationProcessing);
    const validMeetings = processingResults.filter((result) => result !== null);
    const existingMeetingsInDb = await getMeetingDataById(pool, meetingId);
    const dbOperations = [];
    if (validMeetings.length > 0) {
        if (existingMeetingsInDb.length > 0) {
            dbOperations.push(...existingMeetingsInDb.map((existingMeeting) => updateMeetingById(pool, meetingData, existingMeeting.id, new Date(meetingData.start.dateTime), new Date(meetingData.end.dateTime))));
        }
        else {
            dbOperations.push(...validMeetings.map((meeting) => insertMeeting(pool, meeting.meetingData, meeting.workspaceId, meeting.meetingId, meeting.startDateTime, meeting.endDateTime)));
        }
    }
    else if (existingMeetingsInDb.length > 0) {
        dbOperations.push(deleteMeetingById(pool, existingMeetingsInDb.map((meeting) => meeting.id)));
    }
    await Promise.all(graphQLCalls);
    await Promise.all(dbOperations);
}
async function deleteMeeting(pool, meetingId) {
    await pool.query(`DELETE FROM "CRS"."meeting" WHERE "meetingId" = $1`, [
        meetingId,
    ]);
}
async function deleteMeetingById(pool, ids) {
    try {
        await pool.query(`DELETE FROM "CRS"."meeting" WHERE "id" = ANY($1::int[])`, [ids]);
    }
    catch (error) {
        throw error;
    }
}
async function insertMeeting(pool, meetingData, workspaceId, meetingId, startDateTime, endDateTime) {
    var _a, _b, _c, _d;
    const meetingTimeSlot = JSON.stringify([
        {
            Start: { dateTime: startDateTime.toISOString(), timeZone: "UTC" },
            End: { dateTime: endDateTime.toISOString(), timeZone: "UTC" },
        },
    ]);
    await pool.query(`
    INSERT INTO "CRS"."meeting"(
      "subject", "meetingId", "status", "meetingTimeSlot", 
      "reminderMinutesBeforeStart", "workspaceId", "meetingStartDate", 
      "meetingEndDate", "organizedBy", "isAllDay", "isDraft", "organizedEmail"
    ) 
    VALUES ($1, $2, $3, $4, $5, $6, $7, $8, $9, $10, $11, $12)
  `, [
        meetingData.subject || "",
        meetingId,
        "updated",
        meetingTimeSlot,
        meetingData.reminderMinutesBeforeStart || null,
        workspaceId,
        startDateTime.toISOString(),
        endDateTime.toISOString(),
        ((_b = (_a = meetingData.organizer) === null || _a === void 0 ? void 0 : _a.emailAddress) === null || _b === void 0 ? void 0 : _b.name) || "",
        meetingData.isAllDay || false,
        meetingData.isDraft || false,
        ((_d = (_c = meetingData.organizer) === null || _c === void 0 ? void 0 : _c.emailAddress) === null || _d === void 0 ? void 0 : _d.address) || "",
    ]);
    logger.info("response", {
        data: `Meeting data added for: ${meetingId} on ${startDateTime.toISOString()}`,
    });
}
async function updateMeetingById(pool, meetingData, id, startDateTime, endDateTime) {
    var _a, _b, _c, _d;
    const updateQuery = `
    UPDATE "CRS"."meeting"
    SET
      "subject" = $1,
      "status" = $2,
      "meetingTimeSlot" = $3,
      "reminderMinutesBeforeStart" = $4,
      "meetingStartDate" = $5,
      "meetingEndDate" = $6,
      "organizedBy" = $7,
      "isAllDay" = $8,
      "isDraft" = $9,
      "organizedEmail" = $10,
      "updatedAt" = NOW()
    WHERE "id" = $11
  `;
    const meetingTimeSlot = JSON.stringify([
        {
            Start: { dateTime: startDateTime.toISOString(), timeZone: "UTC" },
            End: { dateTime: endDateTime.toISOString(), timeZone: "UTC" },
        },
    ]);
    await pool.query(updateQuery, [
        meetingData.subject || "",
        "updated",
        meetingTimeSlot,
        meetingData.reminderMinutesBeforeStart || null,
        startDateTime.toISOString(),
        endDateTime.toISOString(),
        ((_b = (_a = meetingData.organizer) === null || _a === void 0 ? void 0 : _a.emailAddress) === null || _b === void 0 ? void 0 : _b.name) || "",
        meetingData.isAllDay || false,
        meetingData.isDraft || false,
        ((_d = (_c = meetingData.organizer) === null || _c === void 0 ? void 0 : _c.emailAddress) === null || _d === void 0 ? void 0 : _d.address) || "",
        id,
    ]);
    logger.info("response", {
        data: `Meeting data updated for: ${id} on ${startDateTime.toISOString()}`,
    }, { function_name: "crsOutlook_updateMeetingData" });
}
async function getMeetingDataById(pool, meetingId) {
    const query = `
    SELECT * FROM "CRS"."meeting" WHERE "meetingId" = $1;
  `;
    try {
        const result = await pool.query(query, [meetingId]);
        return result.rows;
    }
    catch (error) {
        throw error;
    }
}
function findMeetingsToProcess(meetingsArray, meetingDataFromDb) {
    const existingMeetingsMap = new Map(meetingDataFromDb.map((dbMeeting) => [
        `${dbMeeting.workspaceId}-${new Date(dbMeeting.meetingStartDate).toISOString().split("T")[0]}`,
        dbMeeting,
    ]));
    const updateMeetings = [];
    const meetingsToRemove = [];
    meetingDataFromDb.forEach((dbMeeting) => {
        const dbMeetingStartDate = new Date(dbMeeting.meetingStartDate)
            .toISOString()
            .split("T")[0];
        const key = `${dbMeeting.workspaceId}-${dbMeetingStartDate}`;
        const meetingInArray = meetingsArray.find((meeting) => meeting.workspaceId === dbMeeting.workspaceId &&
            new Date(meeting.startDateTime).toISOString().split("T")[0] ===
                dbMeetingStartDate);
        if (!meetingInArray) {
            meetingsToRemove.push(dbMeeting.id);
        }
        else {
            const meetingStartDate = new Date(meetingInArray.startDateTime)
                .toISOString()
                .split("T")[0];
            const meetingKey = `${meetingInArray.workspaceId}-${meetingStartDate}`;
            if (existingMeetingsMap.has(meetingKey)) {
                updateMeetings.push(Object.assign(Object.assign({}, meetingInArray), { id: dbMeeting.id }));
            }
        }
    });
    const newMeetingsToAdd = meetingsArray.filter((meeting) => {
        const meetingStartDate = new Date(meeting.startDateTime)
            .toISOString()
            .split("T")[0];
        const key = `${meeting.workspaceId}-${meetingStartDate}`;
        return !existingMeetingsMap.has(key);
    });
    return {
        newMeetingsToAdd,
        updateMeetings,
        meetingsToRemove,
    };
}
const callGraphQLApi = async (currentDate, currentTime, email, workspaceId) => {
    const url = "https://mgqfwu27xrfypiu2kxmy7voknm.appsync-api.us-east-1.amazonaws.com/graphql";
    const headers = {
        accept: "application/json, text/plain, */*",
        "accept-language": "en-GB,en-US;q=0.9,en;q=0.8",
        "content-type": "application/json",
        origin: "https://us-east-1.console.aws.amazon.com",
        priority: "u=1, i",
        referer: "https://us-east-1.console.aws.amazon.com/",
        "sec-ch-ua": '"Chromium";v="128", "Not;A=Brand";v="24", "Google Chrome";v="128"',
        "sec-ch-ua-mobile": "?0",
        "sec-ch-ua-platform": '"Linux"',
        "sec-fetch-dest": "empty",
        "sec-fetch-mode": "cors",
        "sec-fetch-site": "cross-site",
        "user-agent": "Mozilla/5.0 (X11; Linux x86_64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/128.0.0.0 Safari/537.36",
        "x-amz-user-agent": "AWS-Console-AppSync/",
        "x-api-key": "da2-agyxry4jlzg5pbp4jaovs42k6u",
    };
    const payload = {
        query: `mutation MyMutation {
      getMettingData(input: {currentDate: "${currentDate}", currentTime: "${currentTime}", email: "${email}", workspaceId: "${workspaceId}"}) {
        body
        headers
        statusCode
      }
    }`,
        variables: null,
        operationName: "MyMutation",
    };
    try {
        const response = await axios_1.default.post(url, payload, { headers });
        return response.data;
    }
    catch (error) {
        console.error("Error:", error.response ? error.response.data : error.message);
        throw error;
    }
};
