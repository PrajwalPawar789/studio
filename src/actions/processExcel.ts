'use server';

import { ApifyClient } from 'apify-client';
import ExcelJS from 'exceljs';
import { z } from 'zod';

// Define the expected structure for Apify profile data
interface ApifyExperience {
  companyLink1?: string;
  title?: string;
  subtitle?: string;
  caption?: string;
  metadata?: string;
  subComponents?: { title?: string; caption?: string }[];
}

interface ApifyProfile {
  firstName?: string;
  lastName?: string;
  fullName?: string;
  addressCountryOnly?: string;
  addressWithCountry?: string;
  experiences?: ApifyExperience[];
  publicIdentifier?: string;
}

// Define the structure for the processed result
interface ProcessedResult {
  link: string;
  firstName: string;
  lastName: string;
  fullName: string;
  addressCountryOnly: string;
  addressWithCountry: string;
  companyName: string;
  companyLink1: string;
  jobTitle: string;
  presentLine: string;
  address: string;
  timestamp: string;
  inputUrl: string;
  outputUrl: string;
}

// Initialize the ApifyClient with API token from environment variable
const client = new ApifyClient({
  token: process.env.APIFY_API_TOKEN,
});

if (!process.env.APIFY_API_TOKEN) {
  console.warn('APIFY_API_TOKEN environment variable is not set. Apify calls will likely fail.');
}

const InputSchema = z.instanceof(FormData);

const OutputSchema = z.object({
  success: z.boolean(),
  data: z.instanceof(Buffer).optional(),
  fileName: z.string().optional(),
  error: z.string().optional(),
});

type OutputType = z.infer<typeof OutputSchema>;

// Helper function to create an empty result object
function createEmptyResult(link: string): ProcessedResult {
  return {
    link,
    firstName: '-',
    lastName: '-',
    fullName: '-',
    addressCountryOnly: '-',
    addressWithCountry: '-',
    companyName: '-',
    companyLink1: '-',
    jobTitle: '-',
    presentLine: '-',
    address: '-',
    timestamp: '-',
    inputUrl: link,
    outputUrl: '-',
  };
}

// Function to fetch profile data from Apify
async function fetchProfile(link: string): Promise<ProcessedResult> {
  if (!client.token) {
     console.error(`Error processing link ${link}: Apify token is missing.`);
     return createEmptyResult(link);
  }
  try {
    const input = { link };
    // Replace 'SXiKnp1qLCbVTMNKd' with the correct Apify actor ID if needed
    const run = await client.actor('SXiKnp1qLCbVTMNKd').call(input, { memory: 256 });
    const { items } = await client.dataset(run.defaultDatasetId).listItems();

    if (!items || items.length === 0) return createEmptyResult(link);

    // Assuming the profile data is nested under a 'data' property
    const profile: ApifyProfile | undefined = (items[0] as any)?.data; // Use 'any' carefully or define a stricter type

    if (!profile) return createEmptyResult(link);

    const {
      firstName = '-',
      lastName = '-',
      fullName = '-',
      addressCountryOnly = '-',
      addressWithCountry = '-',
      experiences = [],
      publicIdentifier,
    } = profile;

    let companyName = '-';
    let companyLink1 = '-';
    let jobTitle = '-';
    let presentLine = '-';
    let address = '-';

    if (experiences.length > 0) {
      const experience = experiences[0];
      if (experience) {
        const {
          companyLink1: companyLink = '-',
          title = '-',
          subtitle = '-',
          caption = '-',
          metadata = '-',
          subComponents = [],
        } = experience;

        // Logic adapted from the original Express code to extract details
        if (subComponents.length > 0 && subComponents[0]) {
          jobTitle = subComponents[0].title || '-';
          presentLine = subComponents[0].caption || '-';
          companyName = title || '-';
          address = caption || '-';
        } else {
          companyName = subtitle || '-';
          jobTitle = title || '-';
          presentLine = caption || '-';
          address = metadata || '-';
        }
        companyLink1 = companyLink;
      }
    }

    // Clean up extracted data
    companyName = companyName.split(' ·')[0].trim();
    address = address.split(' ·')[0].trim();
    const timestamp = `${companyName} ${jobTitle} ${presentLine} ${address}`.trim();
    const outputUrl = publicIdentifier ? `https://www.linkedin.com/in/${publicIdentifier}` : '-';


    return {
      link,
      firstName,
      lastName,
      fullName,
      addressCountryOnly,
      addressWithCountry,
      companyName,
      companyLink1,
      jobTitle,
      presentLine,
      address,
      timestamp: timestamp === '' ? '-' : timestamp, // Ensure timestamp isn't just spaces
      inputUrl: link,
      outputUrl,
    };
  } catch (error: any) {
    console.error(`Error processing link ${link}:`, error.message || error);
    return createEmptyResult(link);
  }
}

export const processExcelFile = async (formData: FormData): Promise<OutputType> => {
  try {
    InputSchema.parse(formData); // Validate input using Zod

    const file = formData.get('excelFile') as File | null;

    if (!file) {
      return { success: false, error: 'No file uploaded.' };
    }

    const workbook = new ExcelJS.Workbook();
    const arrayBuffer = await file.arrayBuffer();
    await workbook.xlsx.load(arrayBuffer);

    const worksheet = workbook.getWorksheet(1); // Assuming data is on the first sheet
    if (!worksheet) {
         return { success: false, error: 'Could not find worksheet in the Excel file.' };
    }

    const links: string[] = [];
    worksheet.eachRow((row) => {
      const cell = row.getCell(1); // Assuming links are in the first column (A)
       // Check if cell value is an object with hyperlink property
      if (typeof cell.value === 'object' && cell.value !== null && 'hyperlink' in cell.value) {
        links.push((cell.value as { hyperlink: string }).hyperlink);
      } else if (typeof cell.value === 'string' && cell.value.startsWith('http')) {
        // Handle plain text URLs
        links.push(cell.value);
      } else if (cell.text && cell.text.startsWith('http')) {
         // Fallback to cell.text if it looks like a URL
         links.push(cell.text);
      }
    });

     if (links.length === 0) {
        return { success: false, error: 'No valid LinkedIn URLs found in the first column.' };
     }

    // Process links in batches
    const results: ProcessedResult[] = [];
    const batchSize = 5; // Process 5 links concurrently

    for (let i = 0; i < links.length; i += batchSize) {
      const batchLinks = links.slice(i, i + batchSize);
      const batchPromises = batchLinks.map(fetchProfile);
      const batchResults = await Promise.all(batchPromises);
      results.push(...batchResults);
      // Optional: Add a small delay between batches if hitting rate limits
      // await new Promise(resolve => setTimeout(resolve, 500));
    }

    // Create output workbook
    const outputWorkbook = new ExcelJS.Workbook();
    const outputWorksheet = outputWorkbook.addWorksheet('Processed Results');

    outputWorksheet.addRow([
      'Link', 'First Name', 'Last Name', 'Full Name', 'Address Country Only',
      'Address With Country', 'Company Name', 'Company Link', 'Job Title',
      'Present Line', 'Address', 'Timestamp', 'Input URL', 'Output URL'
    ]);

    results.forEach(result => {
      outputWorksheet.addRow([
        result.link, result.firstName, result.lastName, result.fullName,
        result.addressCountryOnly, result.addressWithCountry, result.companyName,
        result.companyLink1, result.jobTitle, result.presentLine, result.address,
        result.timestamp, result.inputUrl, result.outputUrl
      ]);
    });

    // Write workbook to buffer
    const buffer = await outputWorkbook.xlsx.writeBuffer();

    return {
      success: true,
      data: Buffer.from(buffer), // Convert ArrayBuffer to Node.js Buffer
      fileName: `processed_${file.name}`
    };

  } catch (error: any) {
    console.error('Error processing Excel file:', error);
     // Handle Zod validation errors specifically
    if (error instanceof z.ZodError) {
      return { success: false, error: `Invalid input: ${error.errors.map(e => e.message).join(', ')}` };
    }
    return { success: false, error: error.message || 'An unexpected error occurred during processing.' };
  }
};
