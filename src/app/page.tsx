'use client';

import { useState } from 'react';
import { Card, CardHeader, CardTitle, CardDescription, CardContent, CardFooter } from '@/components/ui/card';
import { Button } from '@/components/ui/button';
import { Input } from '@/components/ui/input';
import { Label } from '@/components/ui/label';
import { Loader2, Upload, Download } from 'lucide-react';
import { processExcelFile } from '@/actions/processExcel'; // Import server action
import { useToast } from '@/hooks/use-toast';

export default function Home() {
  const [file, setFile] = useState<File | null>(null);
  const [isLoading, setIsLoading] = useState(false);
  const [downloadUrl, setDownloadUrl] = useState<string | null>(null);
  const [processedFileName, setProcessedFileName] = useState<string | null>(null);
  const { toast } = useToast();

  const handleFileChange = (event: React.ChangeEvent<HTMLInputElement>) => {
    if (event.target.files && event.target.files[0]) {
      const selectedFile = event.target.files[0];
      // Basic validation for Excel files
      if (selectedFile.type === 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' || selectedFile.type === 'application/vnd.ms-excel') {
         setFile(selectedFile);
         setDownloadUrl(null); // Reset download link when a new file is selected
         setProcessedFileName(null);
      } else {
        toast({
          title: "Invalid File Type",
          description: "Please upload a valid Excel file (.xlsx, .xls).",
          variant: "destructive",
        });
        setFile(null);
        event.target.value = ''; // Clear the input field
      }
    }
  };

  const handleProcessFile = async () => {
    if (!file) {
      toast({
          title: "No File Selected",
          description: "Please select an Excel file to process.",
          variant: "destructive",
        });
      return;
    }

    setIsLoading(true);
    setDownloadUrl(null);
    setProcessedFileName(null);

    const formData = new FormData();
    formData.append('excelFile', file);

    try {
      const result = await processExcelFile(formData);

      if (result.success && result.data) {
        const blob = new Blob([result.data], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
        const url = URL.createObjectURL(blob);
        setDownloadUrl(url);
        setProcessedFileName(result.fileName || 'processed_results.xlsx');
        toast({
          title: "Processing Successful",
          description: "Your file has been processed. Click the download button.",
        });
      } else {
        toast({
          title: "Processing Failed",
          description: result.error || "An unknown error occurred.",
          variant: "destructive",
        });
      }
    } catch (error) {
       console.error('Error processing file:', error);
       toast({
        title: "Processing Error",
        description: "An error occurred while processing the file. Please check the console for details.",
        variant: "destructive",
      });
    } finally {
      setIsLoading(false);
    }
  };

  return (
    <Card className="w-full max-w-md shadow-lg">
      <CardHeader className="text-center">
        <CardTitle className="text-2xl font-bold">Profile Extractor</CardTitle>
        <CardDescription>Upload an Excel file with LinkedIn profile links to extract data.</CardDescription>
      </CardHeader>
      <CardContent className="space-y-4">
        <div className="grid w-full items-center gap-1.5">
          <Label htmlFor="excel-file">Upload Excel File</Label>
          <Input
            id="excel-file"
            type="file"
            accept=".xlsx, .xls"
            onChange={handleFileChange}
            disabled={isLoading}
            className="file:text-foreground"
          />
           <p className="text-sm text-muted-foreground">Upload an Excel file (.xlsx or .xls) with LinkedIn URLs in the first column.</p>
        </div>
      </CardContent>
      <CardFooter className="flex flex-col gap-4">
        <Button
          onClick={handleProcessFile}
          disabled={!file || isLoading}
          className="w-full"
        >
          {isLoading ? (
            <Loader2 className="mr-2 h-4 w-4 animate-spin" />
          ) : (
            <Upload className="mr-2 h-4 w-4" />
          )}
          {isLoading ? 'Processing...' : 'Process File'}
        </Button>
        {downloadUrl && processedFileName && (
          <a
            href={downloadUrl}
            download={processedFileName}
            className="w-full"
            onClick={() => {
                // Optional: Revoke object URL after download starts to free memory
                setTimeout(() => URL.revokeObjectURL(downloadUrl), 100);
            }}
          >
            <Button variant="outline" className="w-full">
              <Download className="mr-2 h-4 w-4" />
              Download Results
            </Button>
          </a>
        )}
      </CardFooter>
    </Card>
  );
}
