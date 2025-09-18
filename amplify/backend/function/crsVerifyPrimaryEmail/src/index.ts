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
  return await managePrimaryEmail(event);
};

const managePrimaryEmail = async (
  event: APIGatewayEvent
): Promise<APIGatewayProxyResult> => {
  let responseData: APIGatewayProxyResult;
  const { pool, secretValues } = await pgConnection();
  try {
    const accessToken = await getAccessToken(secretValues);
    console.log(" accessToken:", JSON.stringify(accessToken));
    const query = `SELECT "officeEmail" FROM public.workspaces w where w."officeEmail" is not null`;
    const getOfficeEmails = await pool.query(query);
    const officeEmails = getOfficeEmails.rows.map(
      (row: { officeEmail: string }) => row.officeEmail
    );
    const promises = officeEmails.map(async (email: any) => {
      const url = `${secretValues.microsoftUrl}/users/${email}/calendar`;
      try {
        const response = await axios.get(url, {
          headers: {
            Authorization: `${accessToken}`,
            "Content-Type": "application/json",
          },
        });
        console.log("promises ~ response:", response);
        const newPrimaryEmail = response.data.owner.address;
        if (
          response &&
          response.data &&
          newPrimaryEmail.toLowerCase() !== email.toLowerCase()
        ) {
          const updateQuery = `
          UPDATE public.workspaces
          SET "primaryEmail" = $2 
          WHERE "officeEmail" = $1;`;
          await pool.query(updateQuery, [email, newPrimaryEmail]);

          logger.info(
            "response",
            {
              data: {
                message: "Primary email updated successfully",
                officeEmail: email,
                primaryEmail: newPrimaryEmail,
              },
            },
            { function_name: "crsVerifyPrimaryEmail" }
          );
        } else {
          logger.info(
            "response",
            {
              data: {
                message: "Primary email already exists",
                officeEmail: email,
                primaryEmail: newPrimaryEmail,
              },
            },
            { function_name: "crsVerifyPrimaryEmail" }
          );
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
    closeConnection(pool);
  } catch (error: any) {
    logger.error(
      "error",
      {
        error: error,
      },
      { function_name: "crsVerifyPrimaryEmail" }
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

  return tokenResponse.data.access_token;
};
