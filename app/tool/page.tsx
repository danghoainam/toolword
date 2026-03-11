"use client";

import React, { useState } from "react";
import PizZip from "pizzip";
import Docxtemplater from "docxtemplater";
import { saveAs } from "file-saver";

export default function ContractGenerator() {
    const [templateFile, setTemplateFile] = useState<File | null>(null);
    const [extractedTags, setExtractedTags] = useState<string[]>([]);
    const [formData, setFormData] = useState<Record<string, string>>({});

    // Xử lý khi người dùng tải file Word lên
    const handleFileChange = (e: React.ChangeEvent<HTMLInputElement>) => {
        const file = e.target.files?.[0];
        if (!file) return;

        setTemplateFile(file);

        // Đọc file ngay lập tức để trích xuất các thẻ {Biến}
        const reader = new FileReader();
        reader.onload = (event) => {
            try {
                const content = event.target?.result;
                const zip = new PizZip(content as string);

                // Lấy nội dung text thô của file Word
                const docText = zip.file("word/document.xml")?.asText() || "";

                // Dùng Regex để tìm tất cả các chuỗi nằm trong ngoặc nhọn, ví dụ: {SpeakerName}
                // Giả sử tên biến chỉ chứa chữ cái, số và dấu gạch dưới
                const regex = /\{([a-zA-Z0-9_]+)\}/g;
                let match;
                const tags = new Set<string>(); // Dùng Set để loại bỏ các thẻ trùng lặp

                while ((match = regex.exec(docText)) !== null) {
                    tags.add(match[1]);
                }

                const tagsArray = Array.from(tags);
                setExtractedTags(tagsArray);

                // Khởi tạo state formData với các biến vừa tìm được (giá trị ban đầu rỗng)
                const initialData: Record<string, string> = {};
                tagsArray.forEach((tag) => {
                    initialData[tag] = "";
                });
                setFormData(initialData);

            } catch (error) {
                console.error("Lỗi khi đọc file template:", error);
                alert("Không thể đọc cấu trúc file Word này. Hãy đảm bảo đó là file .docx hợp lệ.");
            }
        };
        reader.readAsBinaryString(file);
    };

    // Cập nhật giá trị khi người dùng gõ vào các ô input
    const handleInputChange = (tag: string, value: string) => {
        setFormData((prev) => ({ ...prev, [tag]: value }));
    };

    // Chèn dữ liệu vào file Word và tải xuống
    const generateDocument = () => {
        if (!templateFile) {
            alert("Vui lòng tải lên file template (.docx) trước!");
            return;
        }

        const reader = new FileReader();
        reader.onload = (e) => {
            try {
                const content = e.target?.result;
                const zip = new PizZip(content as string);

                const doc = new Docxtemplater(zip, {
                    paragraphLoop: true,
                    linebreaks: true,
                });

                // Đổ dữ liệu từ form vào file Word
                doc.render(formData);

                // Tạo file mới
                const out = doc.getZip().generate({
                    type: "blob",
                    mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                });

                // Lấy tên để đặt cho file tải về (nếu có trường SpeakerName, nếu không dùng tên mặc định)
                const fileNamePrefix = formData["SpeakerName"] ? formData["SpeakerName"].replace(/\s+/g, "_") : "Moi";
                saveAs(out, `Hop_Dong_${fileNamePrefix}.docx`);
            } catch (error) {
                console.error("Lỗi khi tạo file Word:", error);
                alert("Có lỗi xảy ra khi xử lý và xuất file.");
            }
        };

        reader.readAsBinaryString(templateFile);
    };

    return (
        <div className="max-w-3xl mx-auto p-8 font-sans">
            <h1 className="text-3xl font-bold mb-8 text-gray-800">Tool Điền Hợp Đồng Linh Hoạt</h1>

            <div className="bg-white shadow-lg rounded-lg px-8 pt-6 pb-8 mb-4 border border-gray-200">
                {/* Bước 1: Upload File */}
                <div className="mb-8">
                    <label className="block text-gray-800 text-lg font-semibold mb-3">
                        1. Tải lên file Mẫu (.docx)
                    </label>
                    <input
                        type="file"
                        accept=".docx"
                        onChange={handleFileChange}
                        className="block w-full text-sm text-gray-500 file:mr-4 file:py-2 file:px-4 file:rounded file:border-0 file:text-sm file:font-semibold file:bg-blue-50 file:text-blue-700 hover:file:bg-blue-100 cursor-pointer"
                    />
                    <p className="text-sm text-gray-500 mt-2 italic">
                        Tool sẽ tự động quét và tạo form dựa trên các thẻ {"{Tên_Biến}"} có trong file.
                    </p>
                </div>

                {/* Bước 2: Điền form (Chỉ hiện khi đã quét được tag) */}
                {extractedTags.length > 0 && (
                    <div className="mb-8 animate-fade-in">
                        <label className="block text-gray-800 text-lg font-semibold mb-3">
                            2. Nhập thông tin
                        </label>
                        <div className="grid grid-cols-1 md:grid-cols-2 gap-5">
                            {extractedTags.map((tag) => (
                                <div key={tag}>
                                    <label className="block text-gray-700 text-sm font-medium mb-1">
                                        {tag}
                                    </label>
                                    <input
                                        type="text"
                                        value={formData[tag]}
                                        onChange={(e) => handleInputChange(tag, e.target.value)}
                                        placeholder={`Nhập ${tag}...`}
                                        className="appearance-none border border-gray-300 rounded-md w-full py-2 px-3 text-gray-700 leading-tight focus:outline-none focus:ring-2 focus:ring-blue-500 focus:border-transparent transition"
                                    />
                                </div>
                            ))}
                        </div>
                    </div>
                )}

                {/* Bước 3: Nút tải xuống */}
                <button
                    onClick={generateDocument}
                    disabled={extractedTags.length === 0}
                    className={`w-full font-bold py-3 px-4 rounded-md transition duration-200 ${extractedTags.length > 0
                        ? "bg-blue-600 hover:bg-blue-700 text-white shadow-md"
                        : "bg-gray-300 text-gray-500 cursor-not-allowed"
                        }`}
                >
                    {extractedTags.length > 0 ? "Tạo & Tải Hợp Đồng" : "Vui lòng tải file mẫu lên trước"}
                </button>
            </div>
        </div>
    );
}