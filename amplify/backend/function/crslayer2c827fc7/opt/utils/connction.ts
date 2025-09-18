// @ts-ignore
import { SecretsManager } from "aws-sdk";
// @ts-ignore
import { Pool } from "pg";
// @ts-ignore
import NodeCache from "node-cache";

const secretsManager = new SecretsManager();
const SECRET_VALUE = "CRS";
const myCache = new NodeCache();

interface DBSecrets {
  username: string;
  host: string;
  dbname: string;
  password: string;
  port: number;
}

export const pgConnection = async () => {
  try {
    let credentials: {
      username: string;
      host: string;
      dbname: string;
      password: string;
      port: number;
    };
    credentials = myCache.get("secretValue");
    if (!credentials) {
      const sm = await secretsManager
        .getSecretValue({ SecretId: SECRET_VALUE })
        .promise();

      if (!sm.SecretString) {
        throw new Error("SecretString is undefined");
      }

      credentials = JSON.parse(sm.SecretString);
      myCache.set("secretValue", credentials, 600);
    }

    const pool = new Pool({
      user: credentials.username,
      host: credentials.host,
      database: credentials.dbname,
      password: credentials.password,
      port: credentials.port,
      max: 500,
      idleTimeoutMillis: 6000,
      allowExitOnIdle: true,
    });

    await pool.query("SELECT NOW()");
    console.log("Database connection successfully");

    return { pool, secretValues: credentials };
  } catch (error) {
    console.error("Error connecting to the database:", error);
    throw error;
  }
};

export const closeConnection = async (connection: any) => {
  console.log("closeConnection.....");
  connection
    .end()
    .then(() => {
      console.log("Database connection closed successfully.");
    })
    .catch((error: any) => {
      console.error("Error occurred while closing database connection:", error);
    });
};
