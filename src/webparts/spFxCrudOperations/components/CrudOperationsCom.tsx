/* eslint-disable @typescript-eslint/no-use-before-define */
/* eslint-disable @typescript-eslint/explicit-function-return-type */
/* eslint-disable @typescript-eslint/no-floating-promises */
import * as React from 'react';
import { ISpFxCrudOperationsProps } from './ISpFxCrudOperationsProps';
import { SPFI } from "@pnp/sp";
import { getSP } from '../../../pnpConfig'; // adjust path as needed




interface ICrudOperationsComProps {
    props: ISpFxCrudOperationsProps;
}

interface IEmployee {
    Id: number;
    Title: string;
    age: number;
    Gender: string;
    Class: {
        Id: number;
        Title: string;
    };
    // Location: string;
}

interface IClassItem {
    Id: number;
    Title: string;
}

interface IEmployeeFormData {
    Title: string;
    age: number;
    Gender: string;
    ClassId: number;
}


const CrudOperationsCom: React.FC<ICrudOperationsComProps> = ({ props }) => {
    const [sp, setSp] = React.useState<SPFI | null>(null);
    const [items, setItems] = React.useState<IEmployee[]>([]);
    //const [formData, setFormData] = React.useState<Omit<IEmployee, "Id">>({ Title: '', age: 0, Gender: '', ClassId: 0 });
    const [formData, setFormData] = React.useState<IEmployeeFormData>({
        Title: '',
        age: 0,
        Gender: '',
        ClassId: 0
    });

    const [editingId, setEditingId] = React.useState<number | null>(null);
    const [classOptions, setClassOptions] = React.useState<IClassItem[]>([]);


    React.useEffect(() => {
        const spInstance = getSP(props.context);
        setSp(spInstance);
        loadItems(spInstance);
        loadClassOptions(spInstance);
    }, []);

    const loadClassOptions = async (sp: SPFI) => {
        const data = await sp.web.lists.getByTitle("ClassList").items.select("Id", "Title")();
        setClassOptions(data);
    };

    const loadItems = async (sp: SPFI) => {
        const data = await sp.web.lists.getByTitle("ListForCrudOperations").items.select("Id", "Title", 'age', 'Gender', 'Class/Id', 'Class/Title').expand('Class')();
        setItems(data);
    };

    const handleChange = (e: React.ChangeEvent<HTMLInputElement | HTMLSelectElement>) => {
        const { name, value } = e.target;
        //setFormData(prev => ({ ...prev, [name]: value }));
        setFormData(prev => ({ ...prev, [name]: name === "age" || name === "ClassId" ? Number(value) : value }));
    };

    const handleSubmit = async () => {
        if (!sp) return;
        if (editingId !== null) {
            await sp.web.lists.getByTitle("ListForCrudOperations").items.getById(editingId).update({
                Title: formData.Title,
                age: formData.age,
                Gender: formData.Gender,
                ClassId: formData.ClassId
            });
        } else {
            //await sp.web.lists.getByTitle("ListForCrudOperations").items.add(formData);
            await sp.web.lists.getByTitle("ListForCrudOperations").items.add({
                Title: formData.Title,
                age: formData.age,
                Gender: formData.Gender,
                ClassId: formData.ClassId
            });
        }
        setFormData({ Title: '', age: 0, Gender: '', ClassId: 0 });
        setEditingId(null);
        loadItems(sp);
    };

    const handleEdit = (item: IEmployee) => {
        setFormData({ Title: item.Title, age: item.age, Gender: item.Gender, ClassId: item.Class.Id });
        setEditingId(item.Id);
    };

    const handleDelete = async (id: number) => {
        if (!sp) return;
        await sp.web.lists.getByTitle("ListForCrudOperations").items.getById(id).delete();
        loadItems(sp);
    };

    return (
        <>
            <h3>{props.context.pageContext.user.displayName}</h3>
            <div style={{ padding: 20 }}>
                <h2>Employee Records jhghj</h2>

                <div style={{ marginBottom: 15 }}>
                    <input type="text" name="Title" placeholder="Name" value={formData.Title} onChange={handleChange} />
                    <input type="text" name="age" placeholder="age" value={formData.age} onChange={handleChange} />

                    <select name="Gender" value={formData.Gender} onChange={handleChange}>
                        <option value="">-- Select Gender --</option>
                        <option value="Male">Male</option>
                        <option value="Female">Female</option>
                        <option value="Others">Others</option>
                    </select>
                    <select name="ClassId" value={formData.ClassId} onChange={handleChange}>
                        <option value="">-- Select Class --</option>
                        {classOptions.map(option => (
                            <option key={option.Id} value={option.Id}>{option.Title}</option>
                        ))}
                    </select>
                    {/* <input type="text" name="Location" placeholder="Location" value={formData.Location} onChange={handleChange} /> */}
                    <button onClick={handleSubmit}>{editingId !== null ? "Update" : "Create"}</button>
                </div>

                <table cellPadding={5} style={{ border: '1px solid', width: '100%', borderCollapse: 'collapse' }}>
                    <thead>
                        <tr>
                            <th style={{ border: '1px solid' }}>ID</th>
                            <th style={{ border: '1px solid' }}>Name (Title)</th>
                            <th style={{ border: '1px solid' }}>age</th>
                            <th style={{ border: '1px solid' }}>Gender</th>
                            <th style={{ border: '1px solid' }}>Class</th>
                            <th style={{ border: '1px solid' }}>Buttons</th >
                        </tr>
                    </thead>
                    <tbody>
                        {items.map(item => (
                            <tr key={item.Id}>
                                <td style={{ border: '1px solid' }}>{item.Id}</td>
                                <td style={{ border: '1px solid' }}>{item.Title}</td>
                                <td style={{ border: '1px solid' }}>{item.age}</td>
                                <td style={{ border: '1px solid' }}>{item.Gender}</td>
                                <td style={{ border: '1px solid' }}>{item.Class?.Title}</td>

                                {/* <td>{item.Location}</td> */}
                                <td style={{ border: '1px solid' }}>
                                    <button onClick={() => handleEdit(item)}>Edit</button>{" "} &nbsp;&nbsp;&nbsp;&nbsp;
                                    <button onClick={() => handleDelete(item.Id)}>Delete</button>
                                </td>
                            </tr>
                        ))}
                    </tbody>
                </table>
            </div>
        </>
    );
};

export default CrudOperationsCom;
