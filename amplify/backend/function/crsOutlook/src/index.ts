import {
  Context,
  APIGatewayProxyHandler,
  APIGatewayEvent,
  APIGatewayProxyResult,
  // @ts-ignore
} from "aws-lambda";
// @ts-ignore
import {
  responseWrapper,
  pgConnection,
  getNamePlate,
  closeConnection,
  // @ts-ignore
} from "/opt/dist";
// @ts-ignore
import { Logger } from "@aws-lambda-powertools/logger";
const logger = new Logger({ serviceName: "Meeting" });

export const handler: APIGatewayProxyHandler = async (
  event: APIGatewayEvent,
  context: Context
) => {
  context.callbackWaitsForEmptyEventLoop = false;
  let responseData: APIGatewayProxyResult;
  try {
    const fieldName: string = event.fieldName;
    event.body = event.arguments.input;
    console.log("event.body:", event.body);
    event.authorization = event.request.headers["x-api-key"];
    switch (fieldName) {
      case "getMettingData":
        return getMettingData(event);
      case "addMettingData":
        return addMettingData(event);

      default:
        return {
          statusCode: 400,
          body: JSON.stringify({
            succes: false,
            message: "Unreachable query / mutation",
          }),
        };
    }
  } catch (error: any) {
    responseData = responseWrapper(
      { success: false, message: error.message || error, error },
      null,
      null,
      null,
      error.statusCode || 400
    );
  }
  return responseData;
};

const getMettingData = async (
  event: APIGatewayEvent
): Promise<APIGatewayProxyResult> => {
  let responseData: APIGatewayProxyResult;
  let { pool, secretValues }: any = await pgConnection();
  try {
    let body: {
      workspaceId: string;
      currentDate: string;
      currentTime: string;
      email: string;
    } = event.body;
    let { workspaceId, currentDate, currentTime, email } = body;
    logger.info(
      "start",
      { data: body },
      { function_name: "crsOutlook_getMettingData" }
    );
    let data: any;
    if (!workspaceId) throw new Error("Please enter valid number");
    const endOfDate = `${currentDate} 23:59:00`;
    const meetingQuery = `
select *,case 
        when '${currentTime}' between "meetingStartDate" and "meetingEndDate" then true 
        else false 
    end as "isCurrentMeeting",
    case 
        when "meetingStartDate" > '${currentTime}' and "meetingStartDate" between '${currentTime}' and '${endOfDate}' at time zone 'UTC' then true 
        else false 
    end as "isUpcomingMeeting"
from 
    "CRS".meeting m 
where 
    "workspaceId" = '${workspaceId}' 
    and "isDraft" = false 
    and (
        ("meetingStartDate" between ('${currentTime}') and ('${endOfDate}' at time zone 'UTC'))
        OR 
        ("meetingEndDate" between ('${currentTime}') and ('${endOfDate}' at time zone 'UTC'))
        OR 
        ('${currentTime}' between "meetingStartDate" and "meetingEndDate")
        OR 
        ('${endOfDate}' at time zone 'UTC' between "meetingStartDate" and "meetingEndDate")
    )
order by 
    "meetingStartDate" asc limit 2 ;`;

    let meetingData: any = await pool.query(meetingQuery);
    meetingData = meetingData.rows;

    data = await getNamePlate(pool, currentDate, email.trim());
    console.log("data:", data);
    const workSapanceType = data && data.workspaceType;
    console.log(" workSapanceType:", workSapanceType);
    const removeOrganizedBy = [
      "Lactation Room",
      "Restricted Conference Room",
      "Restricted Private Office",
      "Restricted Interview Room",
      "Restricted Huddle Room",
    ];
    if (removeOrganizedBy.includes(workSapanceType)) {
      meetingData = meetingData.map((item: any) => ({
        ...item,
        organizedBy: "",
        organizedEmail: "",
      }));
    }
    const { currentMeeting, upcomingMeeting } = meetingData.reduce(
      (acc: any, meeting: any) => {
        if (
          meeting.isCurrentMeeting &&
          Object.keys(acc.currentMeeting).length === 0
        ) {
          acc.currentMeeting = meeting;
        } else if (
          meeting.isUpcomingMeeting &&
          Object.keys(acc.upcomingMeeting).length === 0
        ) {
          acc.upcomingMeeting = meeting;
        }
        return acc;
      },
      { currentMeeting: {}, upcomingMeeting: {} }
    );
    logger.info(
      "response",
      { data: { currentMeeting, upcomingMeeting } },
      { function_name: "crsOutlook_getMettingData" }
    );
    responseData = responseWrapper(
      null,
      {
        success: true,
        data: { currentMeeting, upcomingMeeting },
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
      { function_name: "crsOutlook_getMettingData" }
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

const addMettingData = async (
  event: APIGatewayEvent
): Promise<APIGatewayProxyResult> => {
  let responseData: APIGatewayProxyResult;
  let { pool, secretValues }: any = await pgConnection();
  try {
    let body: {
      subject: string;
      meetingId: string;
      status: string;
      meetingTimeSlot: any;
      reminderMinutesBeforeStart: number;
      workspaceId: number;
      meetingStartDate: string;
      meetingEndDate: string;
      organizedBy: string;
      isAllDay: boolean;
      isDraft: boolean;
      organizedEmail: string;
    } = event.body;
    let {
      subject,
      meetingId,
      status,
      meetingTimeSlot,
      reminderMinutesBeforeStart,
      workspaceId,
      meetingStartDate,
      meetingEndDate,
      organizedBy,
      isAllDay,
      isDraft,
      organizedEmail,
    } = body;
    meetingTimeSlot = JSON.stringify(meetingTimeSlot);
    logger.info(
      "start",
      { data: body },
      { function_name: "crsOutlook_addMettingData" }
    );

    if (status == "deleted") {
      const query = `DELETE FROM "CRS"."meeting" WHERE "meetingId" = $1;`;
      const deleteMeetingData = await pool.query(query, [meetingId]);
      logger.info(
        "response",
        { data: "Meeting data Deleted" },
        { function_name: "crsOutlook_addMettingData" }
      );
      responseData = responseWrapper(
        null,
        {
          success: true,
          message: "Meeting data Deleted",
        },
        null,
        null
      );
    } else {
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

      let meetingData: any = await pool.query(meetingQuery, [
        subject,
        meetingId,
        status,
        meetingTimeSlot,
        reminderMinutesBeforeStart,
        workspaceId,
        meetingStartDate,
        meetingEndDate,
        organizedBy,
        isAllDay,
        isDraft,
        organizedEmail,
      ]);
      // let getMettingData: any = await pool.query(getMettingQuery, [meetingId]);

      // getMettingData = getMettingData.rows;
      // console.log(' getMettingData:', getMettingData);
      logger.info(
        "response",
        { data: "Meeting data added" },
        { function_name: "crsOutlook_addMettingData" }
      );
      responseData = responseWrapper(
        null,
        {
          success: true,
          message: "Meeting data added",
          // data: getMettingData,
        },
        null,
        null
      );
    }

    // const getMettingQuery = `select * from "CRS"."meeting" where "meetingId" = $1;`;
  } catch (error: any) {
    console.log("error:", error);
    logger.error(
      "error",
      {
        error: error,
      },
      { function_name: "crsOutlook_addMettingData" }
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
