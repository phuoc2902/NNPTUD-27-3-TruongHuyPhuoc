

let userModel = require('../schemas/users');
const exceljs = require('exceljs');
const bcrypt = require('bcrypt');
const nodemailer = require('nodemailer');
const crypto = require('crypto');

module.exports = {
    importUsers: async (filePath) => {
        const workbook = new exceljs.Workbook();
        await workbook.xlsx.readFile(filePath);
        const worksheet = workbook.getWorksheet(1);

        const transporter = nodemailer.createTransport({
            host: process.env.MAILTRAP_HOST,
            port: process.env.MAILTRAP_PORT,
            auth: {
                user: process.env.MAILTRAP_USER,
                pass: process.env.MAILTRAP_PASS,
                from: 'your-email@gmail.com', // Thay bằng email của bạn
            }
        });

        const roleModel = require('../schemas/roles');
        const userRole = await roleModel.findOne({ name: 'user' });
        if (!userRole) {
            throw new Error('Role \'user\' not found. Please create it first.');
        }

        const rows = worksheet.getRows(2, worksheet.rowCount);
        const results = {
            total: rows.length,
            success: 0,
            failed: 0,
            errors: []
        };

        const CHUNK_SIZE = 10; // Chia nhỏ 10 user mỗi đợt (như IDM)

        for (let i = 0; i < rows.length; i += CHUNK_SIZE) {
            const chunk = rows.slice(i, i + CHUNK_SIZE);

            // Xử lý song song các user trong cùng 1 chunk
            const chunkPromises = chunk.map(async (row) => {
                try {
                    const usernameCell = row.getCell(1).value;
                    const emailCell = row.getCell(2).value;

                    // Hàm phụ để lấy giá trị thực tế từ ô Excel (xử lý cả text, số, formula)
                    const getVal = (cell) => {
                        if (cell === null || cell === undefined) return "";
                        if (typeof cell === 'object' && cell.result !== undefined) return cell.result;
                        if (typeof cell === 'object' && cell.text !== undefined) return cell.text;
                        return cell;
                    };

                    const username = getVal(usernameCell);
                    const email = getVal(emailCell);

                    if (!username || !email) {
                        throw new Error(`Row ${row.number}: Missing username or email`);
                    }

                    const existingUser = await userModel.findOne({ $or: [{ username: username }, { email: email }] });
                    if (existingUser) {
                        throw new Error(`Row ${row.number}: User ${username} or email ${email} already exists`);
                    }

                    const password = crypto.randomBytes(8).toString('hex');
                    const newUser = new userModel({
                        username,
                        email,
                        password,
                        role: userRole._id
                    });

                    await newUser.save();

                    const mailOptions = {
                        from: 'your-email@gmail.com',
                        to: email,
                        subject: 'Your new account password',
                        text: `Hello ${username},\n\nYour password is: ${password}`
                    };

                    await transporter.sendMail(mailOptions);
                    results.success++;
                } catch (error) {
                    results.failed++;
                    results.errors.push(error.message);
                }
            });

            await Promise.all(chunkPromises);
            // Khoảng nghỉ ngắn giữa các đợt để tránh nghẽn server mail
            if (i + CHUNK_SIZE < rows.length) {
                await new Promise(resolve => setTimeout(resolve, 500));
            }
        }
        return results;
    },

    CreateAnUser: function (username, password,
        email, role, fullname, avatar, status, logincount) {
        return new userModel(
            {
                username: username,
                password: password,
                email: email,
                fullName: fullname,
                avatarUrl: avatar,
                status: status,
                role: role,
                loginCount: logincount
            }
        )
    },
    FindByUsername: async function (username) {
        return await userModel.findOne({
            username: username,
            isDeleted: false
        })
    }, 
    FindByEmail: async function (email) {
        return await userModel.findOne({
            email: email,
            isDeleted: false
        })
    },
    FindByToken: async function (token) {
        return await userModel.findOne({
            resetPasswordToken: token,
            isDeleted: false
        })
    },
    FailLogin: async function (user) {
        user.loginCount++;
        if (user.loginCount == 3) {
            user.loginCount = 0;
            user.lockTime = new Date(Date.now() + 60 * 60 * 1000)
        }
        await user.save()
    },
    SuccessLogin: async function (user) {
        user.loginCount = 0;
        await user.save()
    },
    GetAllUser: async function () {
        return await userModel
            .find({ isDeleted: false }).populate({
                path: 'role',
                select: 'name'
            })
    },
    FindById: async function (id) {
        try {
            let getUser = await userModel
                .findOne({ isDeleted: false, _id: id }).populate({
                    path: 'role',
                    select: 'name'
                })
            return getUser;
        } catch (error) {
            return false
        }
    }
}