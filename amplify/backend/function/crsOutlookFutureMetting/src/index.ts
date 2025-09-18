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
const logger = new Logger({ serviceName: "outlookFutureMeetings" });
export const handler: APIGatewayProxyHandler = async (event: Event) => {
  console.log(`EVENT: ${JSON.stringify(event)}`);
  return await getFutureMeetings(event);
};

const getFutureMeetings = async (
  event: APIGatewayEvent
): Promise<APIGatewayProxyResult> => {
  let responseData: APIGatewayProxyResult;
  const { pool, secretValues } = await pgConnection();
  try {
    const accessToken: any = await getAccessToken(secretValues);
    const query = `
       SELECT DISTINCT COALESCE(w."primaryEmail", w."officeEmail") AS "officeEmail"
FROM "CRS".devices d
JOIN public.workspaces w ON d."workspaceId" = w.id
WHERE d."workspaceId" IS NOT NULL 
  AND (w."primaryEmail" IS NOT NULL OR w."officeEmail" IS NOT NULL);
      `;
    let officeEmails = await pool.query(query);
    officeEmails = officeEmails.rows;
    const startDateTime = new Date(); // Current date/time
    const endDateTime = new Date();

    // Set static times
    startDateTime.setHours(0, 0, 0, 0); // 00:00:00 for start date
    endDateTime.setHours(23, 59, 59, 999); // 23:59:59 for end date
    const promises = officeEmails.map(async (email: any) => {
      const url = `${secretValues.microsoftUrl}/users/${
        email.officeEmail
      }/calendarview?startDateTime=${startDateTime.toISOString()}&endDateTime=${endDateTime.toISOString()}`;
      try {
        const meetingsArray = await axios.get(url, {
          headers: {
            Authorization: `Bearer ${accessToken.access_token}`,
            "Content-Type": "application/json",
          },
        });
        for (const meetingData of meetingsArray.data.value) {
          const locationUniqueId = meetingData.location.uniqueId;
          const locationsUniqueIds = meetingData.locations.map(
            (location: any) => location.uniqueId
          );

          const organizerEmail = meetingData.organizer.emailAddress.address;
          const getQuery = `SELECT "id" 
        FROM "public"."workspaces" 
        WHERE UPPER("officeEmail") IN ('${organizerEmail.toUpperCase()}')
        OR UPPER("primaryEmail") IN ('${organizerEmail.toUpperCase()}')
        OR UPPER("officeEmail") IN ('${locationUniqueId.toUpperCase()}')
        OR UPPER("primaryEmail") IN ('${locationUniqueId.toUpperCase()}')
        OR UPPER("officeEmail") IN (${locationsUniqueIds
          .map((id: string) => `'${id.toUpperCase()}'`)
          .join(", ")})
        OR UPPER("primaryEmail") IN (${locationsUniqueIds
          .map((id: string) => `'${id.toUpperCase()}'`)
          .join(", ")});
      `;

          const result = await pool.query(getQuery);
          const getWorkSpaceId = result.rows[0]?.id;
          const variables = {
            subject: meetingData.subject,
            meetingId: meetingData.id,
            status: "updated",
            meetingTimeSlot: [
              {
                Start: meetingData.start,
                End: meetingData.end,
              },
            ],
            reminderMinutesBeforeStart: meetingData.reminderMinutesBeforeStart,
            workspaceId: getWorkSpaceId,
            meetingStartDate: meetingData.start.dateTime,
            meetingEndDate: meetingData.end.dateTime,
            organizedBy: meetingData.organizer.emailAddress.name,
            isAllDay: meetingData.isAllDay,
            isDraft: meetingData.isDraft,
            organizedEmail: meetingData.organizer.emailAddress.address,
          };

          logger.info(
            "start",
            { data: variables },
            { function_name: "outlookWebhooks_addMeetingData" }
          );

          const meetingQuery = `
          INSERT INTO "CRS"."meeting"(
              "subject", 
              "meetingId", 
              "status", 
              "meetingTimeSlot", 
              "reminderMinutesBeforeStart", 
              "workspaceId", 
              "meetingStartDate", 
              "meetingEndDate",
              "organizedBy",
              "isAllDay",
              "isDraft",
              "organizedEmail"
          ) 
          VALUES ($1, $2, $3, $4, $5, $6, $7, $8, $9, $10, $11, $12)
          ON CONFLICT ("meetingId") 
          DO UPDATE 
          SET 
              "subject" = EXCLUDED."subject", 
              "status" = EXCLUDED."status", 
              "meetingTimeSlot" = EXCLUDED."meetingTimeSlot", 
              "reminderMinutesBeforeStart" = EXCLUDED."reminderMinutesBeforeStart", 
              "workspaceId" = EXCLUDED."workspaceId", 
              "meetingStartDate" = EXCLUDED."meetingStartDate", 
              "meetingEndDate" = EXCLUDED."meetingEndDate", 
              "organizedBy" = EXCLUDED."organizedBy";
      `;
          const meetingTimeSlot = JSON.stringify(variables.meetingTimeSlot);
          let addMeetingData: any = await pool.query(meetingQuery, [
            variables.subject,
            variables.meetingId,
            variables.status,
            meetingTimeSlot,
            variables.reminderMinutesBeforeStart,
            variables.workspaceId,
            variables.meetingStartDate,
            variables.meetingEndDate,
            variables.organizedBy,
            variables.isAllDay,
            variables.isDraft,
            variables.organizedEmail,
          ]);
          if (addMeetingData.rowCount > 0) {
            logger.info(
              "response",
              { data: "Meeting data added" },
              { function_name: "crsOutlook_addMettingData" }
            );
          }
        }
      } catch (error) {
        logger.error(
          "error",
          {
            error: error,
          },
          { function_name: "crsVerifyPrimaryEmail" }
        );
      }
    });

    await Promise.all(promises);
    logger.info(
      "response",
      {
        data: "success",
      },
      { function_name: "crsOutlook_manageSubscriptions" }
    );
    closeConnection(pool);
  } catch (error: any) {
    logger.error(
      "error",
      {
        error: error,
      },
      { function_name: "crsOutlookFutureMetting" }
    );
    closeConnection(pool);
  }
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

  return tokenResponse.data;
};
