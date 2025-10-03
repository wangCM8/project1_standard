using System;
using System.Collections.Generic;
using System.Linq;
using System.Resources;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading.Tasks;
using static Focas1;
using TelerikWinFormsApp5.Functions;
using System.IO;

namespace TelerikWinFormsApp5.Functions
{
    internal class FileTransfer
    {
        internal enum ItemTypes
        {
            File,
            Folder
        }

        internal enum Operations
        {
            Add,
            Delete,
            Rename
        }

        internal static void DeleteNCItem(ushort libHndl, string filePath, ItemTypes type)
        {
            if (type == ItemTypes.File)
            {
                DeleteNCFile();
                return;
            }
            // 取得底下項目數量
            if (filePath.Last() != '/')
            {
                filePath += "/";
            }
            focas_ret ret;
            ODBPDFNFIL numbers = new ODBPDFNFIL();
            ret = (focas_ret)cnc_rdpdf_subdirn(libHndl, filePath, numbers);
            if (ret != EW_OK)
            {
                throw new Exception();
            }
            int total = numbers.dir_num + numbers.file_num;

            IDBPDFADIR input;
            ODBPDFADIR output;
            // 刪除資料夾底下的資料
            for (short i = 0; i < total; i++)
            {
                // 讀取一個項目的資料
                input = new IDBPDFADIR
                {
                    path = filePath,
                    req_num = 0,
                    size_kind = 0,
                    type = 0
                };
                output = new ODBPDFADIR();
                short num_prog = 1;
                ret = (focas_ret)cnc_rdpdf_alldir(libHndl, ref num_prog, input, output);
                if (ret != EW_OK)
                { throw new Exception(); }

                // 刪除讀取出的項目
                string item = output.d_f;
                if (output.data_kind == 0)
                {
                    DeleteNCItem(libHndl, filePath + item, type);
                }
                else
                {
                    DeleteNCFile(item);
                }
            }
            // 刪除資料夾
            DeleteNCFile();
            void DeleteNCFile(string item = "")
            {
                ret = (focas_ret)cnc_pdf_del(libHndl, (filePath + item).ToCharArray());
                if (ret != EW_OK)
                {
                    throw new Exception(GetFileOperationErrMessage(libHndl, ret, Operations.Delete));
                }
            }
        }

        internal static string GetFileOperationErrMessage(ushort libHndl, focas_ret returnValue, Operations operation)
        {
            ResourceManager rm = new ResourceManager(typeof(Resx.FocasReturnErrors));
            string result = "";
            switch (returnValue.ToString())
            {
                case "EW_DATA":
                    switch (FocasGeneral.GetErrCode(libHndl))
                    {
                        case 1: // 檔案/資料夾格式錯誤
                            result = rm.GetString("dataFormatError");
                            break;
                        case 2: // 找不到指定資料夾(或檔案)
                            if (operation == Operations.Rename)
                            {
                                result = rm.GetString("noFolderError");
                            }
                            else
                            {
                                result = rm.GetString("noFolderError");
                            }
                            break;
                        case 3:
                            result = rm.GetString("fileNumberOverflowError");
                            break;
                        case 4:
                            result = rm.GetString("fileExistedError");
                            break;
                        // is selected by nc (or if it's a folder with files in it
                        // , only apply on operation of deletion)
                        case 5:
                            if (operation == Operations.Delete)
                            {
                                result = rm.GetString("fileSelectedError_del");
                            }
                            else
                            {
                                result = rm.GetString("fileSelectedError");
                            }
                            break;
                        case 7:
                            result = rm.GetString("makingFolderForbiddenError");
                            break;
                        case 8:
                            result = rm.GetString("makingFileForbiddenError");
                            break;
                        case 9: // prohibited program name included
                            result = rm.GetString("specialProgramIncludedError");
                            break;
                    }
                    break;
                case "EW_PROT":
                    result = rm.GetString("protectedError");
                    break;
                case "EW_OVERFLOW":
                    result = rm.GetString("areaOverflowError");
                    break;
                case "EW_REJECT":
                    if (operation == Operations.Add)
                    { result = rm.GetString("rejectionError_add"); }
                    else
                    { result = rm.GetString("rejectionError"); }
                    break;
            }
            return result;
        }

        internal static string CreatePCFolder(string path)
        {
            ResourceManager rm = new ResourceManager(typeof(Resx.FileTransfer.Dialogs));
            string returnVal = null;
            if (!Directory.Exists(path))
            {
                try
                {
                    Directory.CreateDirectory(path);
                }
                catch(Exception ex)
                {
                    returnVal = rm.GetString(ex.GetType().Name);
                }
            }
            else
            {
                returnVal = rm.GetString("folderExists");
            }
            return returnVal;
        }
    }
}
