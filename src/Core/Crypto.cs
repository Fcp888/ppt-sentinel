using System.IO;
using System.Linq;
using System.Text;
using System.Threading;
using System.Xml.Linq;
using System.Security.Cryptography;
using System;
namespace Sentinel {
    public sealed class PasswordRequiredException:Exception {
        public bool Legacy;
        public PasswordRequiredException(bool wrong=false,bool legacy=false):base(legacy?"旧版 RC4 加密文稿请先在 Office 中解密另存":wrong?"密码错误，请重试":"需要输入文稿打开密码"){Legacy=legacy;}
    }
    internal static class Crypto {
        static HMAC Mac(string name) {
            switch(name) {
                case "SHA1": return new HMACSHA1();
                case "SHA256": return new HMACSHA256();
                case "SHA384": return new HMACSHA384();
                case "SHA512": return new HMACSHA512();
                default: throw new InvalidDataException("不支持的散列算法");
            }
        }
        static byte[] Fit(byte[] b,int n){return b.Concat(Enumerable.Repeat((byte)0x36,n)).Take(n).ToArray();}
        static byte[] AES(byte[] data,byte[] key,byte[] iv=null){
            if(data==null||data.Length==0||(data.Length&15)!=0)throw new InvalidDataException("加密数据块长度异常");
            try{
                using(var aes=Aes.Create()) {
                    aes.Padding=PaddingMode.None;
                    aes.Mode=iv==null?CipherMode.ECB:CipherMode.CBC;
                    using(var dec=aes.CreateDecryptor(key,iv??new byte[16]))return dec.TransformFinalBlock(data,0,data.Length);
                }
            }catch(CryptographicException){throw new InvalidDataException("加密容器参数或数据异常");}
        }
        static byte[] Derive(HashAlgorithm h,string password,byte[] salt,int count,CancellationToken ct){
            if(count<0||count>5000000)throw new InvalidDataException("密码参数超限");
            byte[] v=h.ComputeHash(salt.Concat(Encoding.Unicode.GetBytes(password)).ToArray());
            byte[] buf=new byte[4+v.Length];
            for(int i=0;i<count;i++){
                if((i&1023)==0)ct.ThrowIfCancellationRequested();
                BitConverter.GetBytes(i).CopyTo(buf,0);v.CopyTo(buf,4);v=h.ComputeHash(buf);
            }
            return v;
        }
        static HashAlgorithm Hash(string name){
            switch(name){
                case "SHA512":return SHA512.Create();
                case "SHA384":return SHA384.Create();
                case "SHA256":return SHA256.Create();
                case "SHA1":return SHA1.Create();
                default:throw new InvalidDataException("不支持的散列算法");
            }
        }
        static byte[] B(XElement x,string a){return Convert.FromBase64String((string)x.Attribute(a));}
        static void Agile(byte[] info,byte[] data,string password,Stream output,CancellationToken ct){
            XElement root;
            using(var input=new MemoryStream(info,8,info.Length-8))root=XElement.Load(input);
            var enc=root.Descendants().First(x=>x.Name.LocalName=="encryptedKey"&&x.Attribute("spinCount")!=null);
            var kd=root.Elements().First(x=>x.Name.LocalName=="keyData");
            foreach(var x in new[]{enc,kd})if((string)x.Attribute("cipherAlgorithm")!="AES"||(string)x.Attribute("cipherChaining")!="ChainingModeCBC")throw new InvalidDataException("仅支持 AES CBC");
            byte[] salt=B(enc,"saltValue"),key;
            using(var h=Hash((string)enc.Attribute("hashAlgorithm"))){
                byte[] v=Derive(h,password,salt,(int)enc.Attribute("spinCount"),ct);
                Func<string,ulong,byte[]> open=(attr,block)=>AES(B(enc,attr),Fit(h.ComputeHash(v.Concat(BitConverter.GetBytes(block)).ToArray()),(int)enc.Attribute("keyBits")/8),Fit(salt,16));
                var verifier=open("encryptedVerifierHashInput",0x799e4b3b76d2a7feUL);
                if(!h.ComputeHash(verifier).SequenceEqual(open("encryptedVerifierHashValue",0x4e3461306d0faad7UL).Take(h.HashSize/8)))throw new PasswordRequiredException(true);
                key=open("encryptedKeyValue",0xd6d0acabe70b6e14UL).Take((int)kd.Attribute("keyBits")/8).ToArray();
            }
            using(var h=Hash((string)kd.Attribute("hashAlgorithm"))){
                byte[] seed=B(kd,"saltValue");
                Func<byte[],byte[]> iv=b=>Fit(h.ComputeHash(seed.Concat(b).ToArray()),16);
                var integrity=root.Elements().First(x=>x.Name.LocalName=="dataIntegrity");
                byte[] mk=AES(B(integrity,"encryptedHmacKey"),key,iv(BitConverter.GetBytes(0xf6e1b90c01adb25fUL))).Take(h.HashSize/8).ToArray();
                using(var mac=Mac((string)kd.Attribute("hashAlgorithm"))){
                    mac.Key=mk;
                    if(!mac.ComputeHash(data).SequenceEqual(AES(B(integrity,"encryptedHmacValue"),key,iv(BitConverter.GetBytes(0x33842cb2027f67a0UL))).Take(h.HashSize/8)))throw new InvalidDataException("加密文稿完整性校验失败");
                }
                for(int p=8,i=0;p<data.Length;p+=4096,i++){
                    ct.ThrowIfCancellationRequested();
                    byte[] chunk=new byte[Math.Min(4096,data.Length-p)];
                    Array.Copy(data,p,chunk,0,chunk.Length);
                    var plain=AES(chunk,key,iv(BitConverter.GetBytes(i)));output.Write(plain,0,plain.Length);
                }
            }
        }
        internal static void Open(Ole2 ole,string password,string path,CancellationToken ct){
            var info=ole.Get("EncryptionInfo");var data=ole.Get("EncryptedPackage");
            if(info==null||data==null||info.Length<12||data.Length<24)throw new InvalidDataException("加密容器损坏");
            if(password==null)throw new PasswordRequiredException();
            using(var output=File.Create(path)){
                if(info[2]==4&&info[0]==4)Agile(info,data,password,output,ct);
                else if(info[2]==2&&info[0]>=2&&info[0]<=4){
                    int pos=16+BitConverter.ToInt32(info,8),n=BitConverter.ToInt32(info,28)/8;
                    if(BitConverter.ToInt32(info,20)!=0x660e+(n-16)/8||BitConverter.ToInt32(info,24)!=0x8004)throw new InvalidDataException("标准加密算法不支持");
                    if(pos<16||pos>info.Length-68||!new[]{16,24,32}.Contains(n))throw new InvalidDataException("不支持的标准加密参数");
                    using(var h=SHA1.Create()){
                        byte[] v=Derive(h,password,info.Skip(pos).Take(16).ToArray(),50000,ct);
                        v=h.ComputeHash(v.Concat(new byte[4]).ToArray());
                        Func<int,byte[]> pad=x=>h.ComputeHash(Enumerable.Range(0,64).Select(i=>(byte)(x^(i<20?v[i]:0))).ToArray());
                        var key=pad(54).Concat(pad(92)).Take(n).ToArray();
                        if(!h.ComputeHash(AES(info.Skip(pos+16).Take(16).ToArray(),key)).SequenceEqual(AES(info.Skip(pos+36).Take(32).ToArray(),key).Take(20)))throw new PasswordRequiredException(true);
                        var plain=AES(data.Skip(8).ToArray(),key);output.Write(plain,0,plain.Length);
                    }
                } else throw new InvalidDataException("不支持的 Office 加密版本");
                long len=BitConverter.ToInt64(data,0);
                if(len<4||len>output.Length||output.Length-len>=16)throw new InvalidDataException("文稿长度异常");
                output.SetLength(len);
            }
        }
    }
}
